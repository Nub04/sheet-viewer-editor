// The PowerPoint panel controller (src/preview/pptx.ts) with a stubbed `vscode` and a fake
// PowerShell: webview reloads replay instead of re-exporting, a failed "Edit in PowerPoint"
// is a notice, cache hits don't read the deck, and shutdown deletes the session folder.
const { test, before, after } = require("node:test");
const assert = require("node:assert/strict");
const fs = require("fs");
const os = require("os");
const path = require("path");
const Module = require("module");
const { writeFakes, withEnv, lines, sleep } = require("./pptx-fakes");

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
      contents: 'export * from "./src/preview/pptx"; export { setHostForTesting } from "./src/preview/powerpoint";',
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

function setup(name) {
  const dir = fs.mkdtempSync(path.join(tmpRoot, `${name}-`));
  fs.mkdirSync(path.join(dir, "ext", "dist"), { recursive: true });
  fs.copyFileSync(path.join(repo, "scripts", "export-slides.ps1"), path.join(dir, "ext", "dist", "export-slides.ps1"));
  const context = { globalStorageUri: Uri.file(path.join(dir, "gs")), extensionUri: Uri.file(path.join(dir, "ext")) };
  const deck = path.join(dir, "deck.pptx");
  fs.writeFileSync(deck, Buffer.from([0x50, 0x4b, 3, 4, 0, 0, 0, 0, 1, 2, 3]));
  return { dir, context, deck };
}

function panel() {
  const posted = [];
  return {
    posted,
    webview: {
      postMessage: async (m) => (posted.push(m), true),
      asWebviewUri: (u) => ({ toString: () => `vscode-resource:${u.fsPath}` }),
    },
    types: () => posted.map((m) => m.type),
  };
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
    fs.writeFileSync(ctx.deck, Buffer.from([0x50, 0x4b, 3, 4, 0, 0, 0, 0, 9, 9, 9, 9]));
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
    zipSync({ "ppt/presentation.xml": strToU8('<p:presentation xmlns:p="p"><p:sldIdLst/></p:presentation>') }),
  );
  const reads = { n: 0 };
  const p = panel();
  const pv = preview(ctx, p, reads);
  await pv.onMessage({ type: "ready" });
  assert.equal(p.posted.at(-1).type, "outline");
  assert.match(p.posted.at(-1).reason, /Linux/);
  await pv.onMessage({ type: "ready" });
  assert.equal(p.posted.at(-1).type, "outline");
  assert.equal(reads.n, 1);
  pv.dispose();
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
