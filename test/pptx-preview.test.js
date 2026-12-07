// The PowerPoint panel controller (src/preview/pptx.ts) with a stubbed `vscode` and a fake
// PowerShell: webview reloads replay instead of re-exporting, a failed "Edit in PowerPoint"
// is a notice, cache hits don't read the deck, and shutdown deletes the session folder.
const { test, before, after } = require("node:test");
const assert = require("node:assert/strict");
const fs = require("fs");
const os = require("os");
const path = require("path");
const Module = require("module");
const { writeFakes, withEnv, lines, sleep, PLAIN_DECK } = require("./pptx-fakes");

const posixOnly = process.platform === "win32" ? { skip: "uses a POSIX shell as the PowerShell stand-in" } : {};
const repo = path.join(__dirname, "..");
const tmpRoot = fs.mkdtempSync(path.join(os.tmpdir(), "sve-preview-test-"));
process.env.TMPDIR = tmpRoot;
const fakes = process.platform === "win32" ? {} : writeFakes(tmpRoot);

class Uri {
  constructor(p) {
    this.scheme = "file";
    this.fsPath = p;
    this.path = p;
  }
  static file(p) {
    return new Uri(p);
  }
  static joinPath(base, ...parts) {
    return new Uri(path.join(base.fsPath, ...parts));
  }
  toString() {
    return `file://${this.fsPath}`;
  }
}
const vscodeStub = {
  Uri,
  workspace: {
    fs: {
      stat: async (u) => {
        const st = fs.statSync(u.fsPath);
        return { mtime: st.mtimeMs, size: st.size, type: 1 };
      },
    },
  },
  env: { openExternal: async () => true },
};

let lib;
let restoreLoad;
before(async () => {
  // Bundle the controller and powerpoint.ts together, so the test can swap in a fake host.
  const out = path.join(tmpRoot, "pptx-under-test.js");
  await require("esbuild").build({
    stdin: {
      contents:
        'export * from "./src/preview/pptx"; export { setHostForTesting, currentOwner } from "./src/preview/powerpoint";' +
        ' export { sweepPptxAtStartup } from "./src/preview/pptxHost";',
      resolveDir: repo,
      loader: "ts",
    },
    bundle: true,
    platform: "node",
    format: "cjs",
    target: "node18",
    external: ["vscode"],
    outfile: out,
    logLevel: "error",
  });
  const original = Module._load;
  Module._load = function (request, ...rest) {
    return request === "vscode" ? vscodeStub : original.call(this, request, ...rest);
  };
  restoreLoad = () => (Module._load = original);
  lib = require(out);
});
after(() => {
  restoreLoad?.();
  fs.rmSync(tmpRoot, { recursive: true, force: true });
});

/** A deck written by a test here, after checking it has a zip layout the PowerPoint check accepts (fix round 1, item 1). */
function layoutChecked(bytes) {
  assert.equal(require(path.join(__dirname, "..", "dist", "powerpoint.js")).zipLayoutProblem(bytes), undefined);
  return bytes;
}

function setup(name) {
  const dir = fs.mkdtempSync(path.join(tmpRoot, `${name}-`));
  fs.mkdirSync(path.join(dir, "ext", "dist"), { recursive: true });
  fs.copyFileSync(path.join(repo, "scripts", "export-slides.ps1"), path.join(dir, "ext", "dist", "export-slides.ps1"));
  const context = { globalStorageUri: Uri.file(path.join(dir, "gs")), extensionUri: Uri.file(path.join(dir, "ext")) };
  const deck = path.join(dir, "deck.pptx");
  fs.writeFileSync(deck, layoutChecked(PLAIN_DECK));
  return { dir, context, deck };
}

function panel() {
  const posted = [];
  const p = {
    posted,
    /** How many of the next posts reject, as VS Code's postMessage does for a message it cannot send. */
    rejects: 0,
    webview: {
      postMessage: async (m) => {
        if (p.rejects > 0) {
          p.rejects--;
          throw new RangeError("Invalid string length");
        }
        posted.push(m);
        return true;
      },
      asWebviewUri: (u) => ({ toString: () => `vscode-resource:${u.fsPath}` }),
    },
    types: () => posted.map((m) => m.type),
  };
  return p;
}

function preview(ctx, p, reads) {
  return new lib.PptxPreview(ctx.context, p, Uri.file(ctx.deck), async (u) => {
    reads.n++;
    return fs.readFileSync(u.fsPath);
  });
}

const until = async (cond, ms = 5000) => {
  const end = Date.now() + ms;
  while (!cond()) {
    if (Date.now() > end) throw new Error("timed out");
    await sleep(20);
  }
};

test("a webview reload during an export replays the slides so far and keeps the export running (review finding)", posixOnly, async () => {
  lib.setHostForTesting({ kind: "win32", powershell: fakes.ok });
  const log = path.join(tmpRoot, "reload.log");
  const ctx = setup("reload");
  await withEnv({ FAKE_LOG: log, FAKE_SLIDES: "6", FAKE_DELAY: "0.15" }, async () => {
    const p = panel();
    const reads = { n: 0 };
    const pv = preview(ctx, p, reads);
    await pv.onMessage({ type: "ready" });
    await until(() => p.posted.filter((m) => m.type === "slide").length >= 2);
    const before = p.posted.length;
    await pv.onMessage({ type: "ready" }); // tab hidden and shown again: the webview was rebuilt
    const replay = p.posted.slice(before);
    assert.equal(replay[0].type, "slidesStart", "the rebuilt webview starts over from slidesStart");
    assert.ok(replay.filter((m) => m.type === "slide").length >= 2);
    await until(() => p.types().includes("slidesDone"));
    const last = p.posted.slice(p.posted.findLastIndex((m) => m.type === "slidesStart"));
    assert.deepEqual(last.filter((m) => m.type === "slide").map((m) => m.index), [1, 2, 3, 4, 5, 6]);
    assert.equal(reads.n, 1);
    pv.dispose();
  });
  assert.equal(lines(log).length, 1, "one export, not a restart");
});

test("a second panel on a cached deck never reads the deck, and its slide URLs carry no cache-busting stamp", posixOnly, async () => {
  lib.setHostForTesting({ kind: "win32", powershell: fakes.ok });
  const ctx = setup("hit");
  const p1 = panel();
  const pv1 = preview(ctx, p1, { n: 0 });
  await pv1.onMessage({ type: "ready" });
  await until(() => p1.types().includes("slidesDone"));
  const reads = { n: 0 };
  const p2 = panel();
  const pv2 = preview(ctx, p2, reads);
  await pv2.onMessage({ type: "ready" });
  assert.equal(reads.n, 0);
  assert.deepEqual(p2.posted.at(-1), { type: "slidesDone", fromCache: true, ms: 0 });
  const src = p2.posted.find((m) => m.type === "slide").src;
  assert.doesNotMatch(src, /\?v=/);
  assert.equal(src, p1.posted.find((m) => m.type === "slide").src);
  pv1.dispose();
  pv2.dispose();
});

test("a changed file starts a new export and cancels the old one cooperatively", posixOnly, async () => {
  lib.setHostForTesting({ kind: "win32", powershell: fakes.ok });
  const cleanupLog = path.join(tmpRoot, "change.cleanup");
  const ctx = setup("change");
  await withEnv({ FAKE_SLIDES: "8", FAKE_DELAY: "0.1", FAKE_CLEANUP_LOG: cleanupLog }, async () => {
    const p = panel();
    const pv = preview(ctx, p, { n: 0 });
    await pv.onMessage({ type: "ready" });
    await until(() => p.types().includes("slide"));
    // Another deck, of another size: a new cache key.
    const { zipSync, strToU8 } = require("fflate");
    fs.writeFileSync(ctx.deck, layoutChecked(zipSync({ "ppt/presentation.xml": strToU8('<p:presentation xmlns:p="p"><p:sldIdLst/></p:presentation>'), "docProps/app.xml": strToU8("<Properties/>") })));
    await pv.load();
    await until(() => p.types().includes("slidesDone"));
    const last = p.posted.slice(p.posted.findLastIndex((m) => m.type === "slidesStart"));
    assert.equal(last.filter((m) => m.type === "slide").length, 8);
    pv.dispose();
  });
  assert.deepEqual(lines(cleanupLog), [], "the old export was not killed");
});

test("a failed 'Edit in PowerPoint' posts a notice and leaves the slides alone (review finding)", posixOnly, async () => {
  const ctx = setup("notice");
  lib.setHostForTesting({ kind: "win32", powershell: fakes.ok });
  const p = panel();
  const pv = preview(ctx, p, { n: 0 });
  await pv.onMessage({ type: "ready" });
  await until(() => p.types().includes("slidesDone"));
  lib.setHostForTesting({ kind: "win32", powershell: fakes.fail });
  await pv.onMessage({ type: "openInPowerPoint" });
  assert.deepEqual(p.posted.at(-1), { type: "notice", message: "Couldn't open the file in PowerPoint." });
  assert.ok(!p.types().includes("error"));
  // The notice is not part of the replayed log.
  lib.setHostForTesting({ kind: "win32", powershell: fakes.ok });
  const before = p.posted.length;
  await pv.onMessage({ type: "ready" });
  assert.ok(!p.posted.slice(before).some((m) => m.type === "notice"));
  pv.dispose();
});

test("without PowerPoint the outline is shown, and a webview reload replays it without reading the deck again", async () => {
  lib.setHostForTesting({ kind: "unavailable", reason: "PowerPoint isn't available here (Linux)" });
  const ctx = setup("outline");
  const { zipSync, strToU8 } = require("fflate");
  fs.writeFileSync(
    ctx.deck,
    layoutChecked(zipSync({ "ppt/presentation.xml": strToU8('<p:presentation xmlns:p="p"><p:sldIdLst/></p:presentation>') })),
  );
  const reads = { n: 0 };
  const p = panel();
  const pv = preview(ctx, p, reads);
  await pv.onMessage({ type: "ready" });
  assert.equal(p.posted.at(-1).type, "outline");
  assert.match(p.posted.at(-1).reason, /Linux/);
  assert.equal(p.posted.at(-1).notice, undefined, "only a deck kept from PowerPoint for its links has its own notice");
  await pv.onMessage({ type: "ready" });
  assert.equal(p.posted.at(-1).type, "outline");
  assert.equal(reads.n, 1);
  pv.dispose();
});

test("a post that VS Code rejects is replaced by a notice that says so, once", async () => {
  lib.setHostForTesting({ kind: "unavailable", reason: "PowerPoint isn't available here (Linux)" });
  const ctx = setup("rejected");
  const { zipSync, strToU8 } = require("fflate");
  fs.writeFileSync(ctx.deck, layoutChecked(zipSync({ "ppt/presentation.xml": strToU8('<p:presentation xmlns:p="p"><p:sldIdLst/></p:presentation>') })));
  const p = panel();
  const pv = preview(ctx, p, { n: 0 });
  p.rejects = 1;
  await pv.onMessage({ type: "ready" });
  await sleep(50);
  const notices = p.posted.filter((m) => m.type === "notice");
  assert.deepEqual(notices.map((m) => m.message), ["This part of the deck could not be shown: sending it to the preview failed (Invalid string length)."]);
  pv.dispose();
});

test("a deck that links to outside files shows the outline with its one notice, and PowerShell never runs", posixOnly, async () => {
  lib.setHostForTesting({ kind: "win32", powershell: fakes.ok });
  const log = path.join(tmpRoot, "external.log");
  const ctx = setup("external");
  const { zipSync, strToU8 } = require("fflate");
  const rels =
    '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
    '<Relationship Id="rId9" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="https://files.example/logo.png" TargetMode="External"/></Relationships>';
  fs.writeFileSync(
    ctx.deck,
    zipSync({ "ppt/presentation.xml": strToU8('<p:presentation xmlns:p="p"><p:sldIdLst/></p:presentation>'), "ppt/_rels/presentation.xml.rels": strToU8(rels) }),
  );
  await withEnv({ FAKE_LOG: log }, async () => {
    const p = panel();
    const pv = preview(ctx, p, { n: 0 });
    await pv.onMessage({ type: "ready" });
    await until(() => p.types().includes("outline"));
    const msg = p.posted.find((m) => m.type === "outline");
    assert.equal(msg.notice, "This presentation links to outside files, so it is shown as text only.");
    assert.equal(msg.reason, "This presentation links to outside files");
    pv.dispose();
  });
  assert.deepEqual(lines(log), [], "PowerShell never ran");
});

test("shutdownPptx deletes this host's session folder and nothing else", posixOnly, async () => {
  lib.setHostForTesting({ kind: "win32", powershell: fakes.ok });
  const ctx = setup("shutdown");
  const other = path.join(ctx.dir, "gs", "pptx-cache", "s-999999");
  fs.mkdirSync(other, { recursive: true });
  const p = panel();
  const pv = preview(ctx, p, { n: 0 });
  await pv.onMessage({ type: "ready" });
  await until(() => p.types().includes("slidesDone"));
  const mine = lib.pptxSessionDir(ctx.context);
  assert.equal(mine, path.join(ctx.dir, "gs", "pptx-cache", `s-${process.pid}`));
  assert.ok(fs.existsSync(mine));
  pv.dispose();
  await lib.shutdownPptx(ctx.context);
  assert.equal(fs.existsSync(mine), false);
  assert.ok(fs.existsSync(other), "another window's folder is untouched");
});

test("a failed Re-render keeps the cached slides on screen and posts a notice (review finding: it showed the outline)", posixOnly, async () => {
  lib.setHostForTesting({ kind: "win32", powershell: fakes.ok });
  const ctx = setup("rerender-fail");
  const p = panel();
  const pv = preview(ctx, p, { n: 0 });
  await pv.onMessage({ type: "ready" });
  await until(() => p.types().includes("slidesDone"));
  const good = p.posted.filter((m) => m.type === "slide").map((m) => m.src);
  const before = p.posted.length;
  await withEnv({ FAKE_FAIL_AT: "2" }, async () => {
    await pv.onMessage({ type: "rerender" });
    await until(() => p.posted.slice(before).some((m) => m.type === "notice"));
  });
  const after = p.posted.slice(before);
  assert.ok(!after.some((m) => m.type === "outline" || m.type === "error"), after.map((m) => m.type).join(","));
  assert.match(after.find((m) => m.type === "notice").message, /^Re-render failed: /);
  const lastStart = after.map((m) => m.type).lastIndexOf("slidesStart");
  assert.deepEqual(after.slice(lastStart).filter((m) => m.type === "slide").map((m) => m.src), good, "the cached slides again");
  for (const src of good) assert.ok(fs.existsSync(src.replace(/^vscode-resource:/, "")));
  pv.dispose();
});

test("an export remembers the Windows work folder, so the next start can sweep it without asking PowerShell", posixOnly, async () => {
  lib.setHostForTesting({ kind: "win32", powershell: fakes.ok });
  const ctx = setup("work-hint");
  const p = panel();
  const pv = preview(ctx, p, { n: 0 });
  await pv.onMessage({ type: "ready" });
  await until(() => p.types().includes("slidesDone"));
  const hint = path.join(ctx.dir, "gs", "pptx-cache", "work.json");
  await until(() => fs.existsSync(hint));
  assert.deepEqual(JSON.parse(fs.readFileSync(hint, "utf8")), { local: path.join(tmpRoot, "sve-pptx"), win: path.join(tmpRoot, "sve-pptx") });
  pv.dispose();
});

test("the startup sweep removes a dead WSL host's deck copy and out folder from the remembered work folder (Review Focus 2)", posixOnly, async () => {
  const ctx = setup("wsl-sweep");
  const work = path.join(ctx.dir, "win-temp", "sve-pptx");
  const parent = path.join(ctx.dir, "gs", "pptx-cache");
  fs.mkdirSync(work, { recursive: true });
  fs.mkdirSync(parent, { recursive: true });
  const log = path.join(ctx.dir, "sweep.log");
  lib.setHostForTesting({ kind: "wsl", powershell: fakes.ok });
  // The startup sweep loads the exporter (dist/pptx.js) only when there are out folders to judge.
  let loads = 0;
  const sweep = () => lib.sweepPptxAtStartup(ctx.context, () => (loads++, lib));
  // No remembered work folder yet: nothing is read and PowerShell never runs.
  await withEnv({ FAKE_CLEANUP_LOG: log }, sweep);
  assert.equal(fs.existsSync(log), false);
  fs.writeFileSync(path.join(parent, "work.json"), JSON.stringify({ local: work, win: work }));
  fs.writeFileSync(path.join(work, "export-slides.ps1"), "");
  await withEnv({ FAKE_CLEANUP_LOG: log }, sweep);
  assert.equal(loads, 0, "a work folder without out folders does not load the exporter");
  assert.equal(fs.existsSync(log), false);

  // The fake PowerShell reads the "Windows" path as a local one.
  fs.writeFileSync(path.join(parent, "work.json"), JSON.stringify({ local: work, win: work }));
  const me = lib.currentOwner("wsl");
  const dead = { ...me, pid: 999_999_9, start: "1" };
  const id = "0123456789ab";
  fs.mkdirSync(path.join(work, `out-${id}`));
  fs.writeFileSync(path.join(work, `out-${id}`, "owner.txt"), JSON.stringify(dead));
  fs.writeFileSync(path.join(work, `out-${id}`, "state.txt"), "pid=4\nstarted=0\nalerts=2\nsecurity=1\n");
  fs.writeFileSync(path.join(work, `deck-${id}.pptx`), "copy of the user's deck");
  // A live window's export (this process) is left alone.
  const live = "ba9876543210";
  fs.mkdirSync(path.join(work, `out-${live}`));
  fs.writeFileSync(path.join(work, `out-${live}`, "owner.txt"), JSON.stringify(me));
  fs.writeFileSync(path.join(work, `deck-${live}.pptx`), "x");
  fs.mkdirSync(path.join(parent, "s-999999"), { recursive: true });

  await withEnv({ FAKE_CLEANUP_LOG: log, FAKE_SWEEP_MARK: "1" }, sweep);
  assert.equal(loads, 1);
  assert.deepEqual(lines(log), [`sweep work=${work}`], "the script's -Sweep ran once, in the Windows work folder");
  assert.deepEqual(fs.readdirSync(work).sort(), [`deck-${live}.pptx`, "export-slides.ps1", `out-${live}`]);
  assert.equal(fs.existsSync(path.join(parent, "s-999999")), false, "the dead host's session folder too");
});
