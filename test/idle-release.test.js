// Code loaded on first use is given back when idle (src/idleRelease.ts): workbook.js (SheetJS),
// docxedit.js (the Word editor) and pptx.js (the PowerPoint controller). The release checks run on
// fake timers; real timers still drive the reads and everything else.
const { test, after } = require("node:test");
const assert = require("node:assert/strict");
const crypto = require("crypto");
const fs = require("fs");
const path = require("path");
const v8 = require("v8");
const vm = require("vm");
const sp = require("./helpers/sheet-provider");
const fx = require("./xlsx-fixtures");
const { buildDocx, documentOf, para, run } = require("./docx-fixtures");
const { unzipSync } = require("fflate");
const { writeFakes, PLAIN_DECK } = require("./pptx-fakes");

v8.setFlagsFromString("--expose-gc");
const gc = vm.runInNewContext("gc");
after(() => sp.cleanup());

/** Timers that run only when told to. */
function fakeTimers() {
  const pending = new Map();
  let next = 0;
  return {
    pending,
    setTimeout: (f, ms) => {
      pending.set(++next, { f, ms });
      return next;
    },
    clearTimeout: (t) => pending.delete(t),
    /** Runs the release checks due now, `times` rounds (each check may arm the next). */
    run(times = 1) {
      for (let i = 0; i < times; i++) {
        const due = [...pending.values()];
        pending.clear();
        for (const t of due) t.f();
      }
    },
  };
}

const sheetModule = () => require(path.join(sp.tmp, "provider.js"));
const sheetIdle = () => sheetModule().sheetIdleForTesting;
const previewIdle = () => sp.preview().previewIdleForTesting;
const formulaFile = path.join(sp.tmp, "formula.js");
const docxFile = path.join(sp.tmp, "docxedit.js");
const pptxFile = path.join(sp.tmp, "pptx.js");

function useFakeTimers() {
  const timers = fakeTimers();
  sheetIdle().timers(timers);
  previewIdle().timers(timers);
  // A check an earlier test left pending was armed on its timers: armed again on these.
  for (const release of [sheetIdle().release, previewIdle().docx, previewIdle().pptx]) {
    if (!release.pending) continue;
    release.stop();
    release.resume();
    release.touch();
  }
  return timers;
}

/** True once nothing holds `ref`'s target (a released module's exports). */
async function collected(ref) {
  // deref() keeps its target alive until the current job ends, so each check waits a turn before
  // the collection that follows it. Timers too: what a close lets go of can be held for a few
  // milliseconds after it (up to 200 ms are waited, with the real timers).
  for (let i = 0; i < 20; i++) {
    await new Promise((r) => setImmediate(r));
    gc();
    await new Promise((r) => setTimeout(r, 10));
    if (ref.deref() === undefined) return true;
  }
  return false;
}

/** Waits until no read runs or waits (a reader child still ending counts as running). */
async function readsDone() {
  const state = () => require.cache[sp.workbookFile]?.exports.readState() ?? { running: false, waiting: 0 };
  for (let i = 0; i < 500 && (state().running || state().waiting > 0); i++) await new Promise((r) => setTimeout(r, 10));
}

/**
 * A function or class `file` defines (`name` among its exports): collected once nothing holds the
 * module. Not the exports object itself, which esbuild builds as a fresh object that nothing
 * else need hold.
 */
const definedRef = (file, name) => new WeakRef(require.cache[file].exports[name]);
const sha = (b) => crypto.createHash("sha256").update(b).digest("hex");

/** Open a sheet, let the grid ask for it, and close it as VS Code does (panel, then document). */
async function openAndClose(bytes, name) {
  const s = await sp.open(bytes, name);
  await s.send({ type: "ready" });
  s.close();
  s.doc.dispose();
}

test("workbook.js: given back after the idle delay once every sheet is closed, and collected", async () => {
  const timers = useFakeTimers();
  await openAndClose(Buffer.from("a,b\n1,2\n"), "idle.csv");
  assert.equal(sheetIdle().loaded(), true);
  assert.equal(timers.pending.size, 1, "one release check is pending");
  assert.equal([...timers.pending.values()][0].ms, 5 * 60 * 1000);
  const ref = definedRef(sp.workbookFile, "parseModel");
  // The first check finds uses since it was armed and waits once more; the second releases.
  timers.run(2);
  assert.equal(sheetIdle().loaded(), false);
  assert.equal(require.cache[sp.workbookFile], undefined, "workbook.js left the module cache");
  assert.equal(require.cache[formulaFile], undefined, "and formula.js, which only it loads");
  assert.equal(timers.pending.size, 0, "no timer is left armed after a release");
  assert.ok(await collected(ref), "nothing else holds the released module");
});

test("workbook.js: kept while a sheet is open, released once it is closed", async () => {
  const timers = useFakeTimers();
  const s = await sp.open(Buffer.from("a,b\n1,2\n"), "open.csv");
  await s.send({ type: "ready" });
  timers.run(4);
  assert.equal(sheetIdle().loaded(), true);
  assert.equal(timers.pending.size, 1, "the check waits again while the sheet is open");
  s.close();
  s.doc.dispose();
  timers.run(2);
  assert.equal(sheetIdle().loaded(), false);
});

test("workbook.js: kept while a save is in flight after its document was disposed", async () => {
  const timers = useFakeTimers();
  const s = await sp.open(Buffer.from("a,b\n1,2\n"), "saving.csv");
  await s.send({ type: "ready" });
  await s.edit(0, 0, 0, "x");
  let letWrite;
  sp.fake.writeGate = new Promise((r) => (letWrite = r));
  const saving = s.save();
  await new Promise((r) => setImmediate(r));
  s.close();
  s.doc.dispose();
  timers.run(4);
  assert.equal(sheetIdle().loaded(), true, "not released under a save");
  assert.equal(sheetIdle().holds(), 1);
  letWrite();
  const saved = await saving;
  assert.equal(Buffer.from(saved).toString(), "x,b\n1,2\n");
  sp.fake.writeGate = undefined;
  timers.run(2);
  assert.equal(sheetIdle().loaded(), false);
});

test("workbook.js: kept while a file is being read for an open", async () => {
  const timers = useFakeTimers();
  await openAndClose(Buffer.from("a\n"), "first.csv");
  sp.fake.readDelay = 300;
  const opening = sp.open(fx.buildWorkbook(), "slow.xlsx");
  await new Promise((r) => setTimeout(r, 50));
  timers.run(4);
  assert.equal(sheetIdle().loaded(), true, "not released while the open reads");
  assert.ok(require.cache[sp.workbookFile], "still in the module cache");
  const s = await opening;
  sp.fake.readDelay = 0;
  s.close();
  s.doc.dispose();
  await readsDone();
  timers.run(2);
  assert.equal(sheetIdle().loaded(), false);
});

test("workbook.js: kept while a read runs in the reader's child with no sheet open, released once it has ended", async () => {
  const timers = useFakeTimers();
  await openAndClose(Buffer.from("a\n"), "before.csv");
  await readsDone();
  // A read that no document holds (as one whose document went before it ended): only the
  // reader's state can keep the module.
  const { workbook } = sp;
  const reading = workbook.parseModel(fx.buildWorkbook(), "xlsx", { name: "reading.xlsx" });
  for (let i = 0; i < 2000 && !workbook.readState().running; i++) await new Promise((r) => setImmediate(r));
  assert.equal(workbook.readState().running, true, "the reader's child runs");
  timers.run(4);
  assert.equal(sheetIdle().loaded(), true, "not released while the reader runs");
  assert.equal(sheetIdle().holds(), 0, "no document or save holds it");
  await reading;
  await readsDone();
  timers.run(2);
  assert.equal(sheetIdle().loaded(), false);
});

test("workbook.js: an .xlsx edited and saved after a release saves the same parts as without one", async () => {
  const timers = useFakeTimers();
  const editAndSave = async (name) => {
    const s = await sp.open(fx.buildWorkbook(), name);
    await s.send({ type: "ready" });
    await s.edit(0, 1, 1, "changed");
    const bytes = await s.save();
    s.close();
    s.doc.dispose();
    await readsDone();
    return bytes;
  };
  const before = await editAndSave("before.xlsx");
  const ref = definedRef(sp.workbookFile, "parseModel");
  timers.run(2);
  assert.equal(sheetIdle().loaded(), false);
  assert.ok(await collected(ref));
  const afterRelease = await editAndSave("after.xlsx");
  assert.equal(sheetIdle().loaded(), true, "loaded again by the next file");
  assert.equal(afterRelease.length, before.length);
  // The zip's entry times come from the clock (a save across a two-second step differs there): the saved parts are compared.
  const parts = (bytes) => Object.entries(unzipSync(new Uint8Array(bytes))).map(([n, b]) => `${n}:${sha(b)}`).join("\n");
  assert.equal(parts(afterRelease), parts(before));
});

test("idle release: stop() clears the timer and arms no new one", async () => {
  const timers = useFakeTimers();
  const { release } = sheetIdle();
  release.touch();
  assert.equal(release.pending, true);
  sheetModule().stopSheetIdleRelease();
  assert.equal(release.pending, false);
  assert.equal(timers.pending.size, 0);
  release.touch();
  assert.equal(timers.pending.size, 0, "a use after stop arms nothing");
  release.resume();
});

test("deactivate and disposing the extension's subscriptions clear every release timer", async () => {
  const vscode = require.cache.vscode.exports;
  vscode.window.registerCustomEditorProvider ??= () => ({ dispose() {} });
  vscode.commands.registerCommand ??= () => ({ dispose() {} });
  vscode.extensions.onDidChange ??= () => ({ dispose() {} });
  const out = path.join(sp.tmp, "extension-under-test.js");
  await require("esbuild").build({
    stdin: {
      contents:
        'export * from "./src/extension"; export { sheetIdleForTesting } from "./src/sheet/provider"; export { previewIdleForTesting } from "./src/preview/provider";',
      resolveDir: path.join(__dirname, ".."),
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
  const ext = require(out);
  const timers = fakeTimers();
  ext.sheetIdleForTesting.timers(timers);
  const all = [ext.sheetIdleForTesting.release, ext.previewIdleForTesting.docx, ext.previewIdleForTesting.pptx];
  const context = { subscriptions: [], extensionUri: sp.Uri.file(path.join(__dirname, "..")), globalStorageUri: sp.Uri.file(path.join(sp.tmp, "ext-gs")) };
  ext.activate(context);
  for (const r of all) r.touch();
  assert.equal(timers.pending.size, 3);
  for (const d of context.subscriptions) d.dispose();
  assert.equal(timers.pending.size, 0, "disposing the subscriptions clears them");
  for (const r of all) {
    r.resume();
    r.touch();
  }
  assert.equal(timers.pending.size, 3);
  await ext.deactivate();
  assert.equal(timers.pending.size, 0, "deactivate clears them");
  for (const r of all) r.touch();
  assert.equal(timers.pending.size, 0);
});

// ---------------------------------------------------------------- the Word editor

function docxCopy(name) {
  const file = path.join(sp.tmp, name);
  fs.writeFileSync(file, buildDocx(para(run("One")) + para(run("Two"))));
  return file;
}

async function listParagraphs(p) {
  await p.send({ type: "ready" });
  await p.send({ type: "docxParas" });
  return p.posted.find((m) => m.type === "docxParas");
}

test("docxedit.js: kept while a Word preview is open, given back after it closes, and collected", async () => {
  const timers = useFakeTimers();
  let p = await sp.openPreview(docxCopy("idle.docx"));
  const list = await listParagraphs(p);
  assert.equal(list.paras.length, 2);
  assert.equal(previewIdle().docxLoaded(), true);
  timers.run(4);
  assert.equal(previewIdle().docxLoaded(), true, "kept while the preview is open");
  const ref = definedRef(docxFile, "EditSession");
  p.close();
  // Its handle holds the panel's disposers, which reach the module: let go of it, as VS Code does.
  p = undefined;
  timers.run(2);
  assert.equal(previewIdle().docxLoaded(), false);
  assert.equal(require.cache[docxFile], undefined);
  assert.ok(await collected(ref));
});

test("docxedit.js: kept while a save is in flight after its preview closed; the save is as without a release", async () => {
  const timers = useFakeTimers();
  const file = docxCopy("saving.docx");
  const p = await sp.openPreview(file);
  const list = await listParagraphs(p);
  let letWrite;
  sp.fake.writeGate = new Promise((r) => (letWrite = r));
  const saving = p.send({ type: "docxSave", edits: { 0: "Edited" }, digest: list.digest });
  await new Promise((r) => setTimeout(r, 20));
  p.close();
  timers.run(4);
  assert.equal(previewIdle().docxLoaded(), true, "not released under a save");
  letWrite();
  await saving;
  sp.fake.writeGate = undefined;
  const savedOnce = fs.readFileSync(file);
  timers.run(2);
  assert.equal(previewIdle().docxLoaded(), false);
  // The same edit on a fresh copy, with the editor loaded again.
  const file2 = docxCopy("saving2.docx");
  const p2 = await sp.openPreview(file2);
  const list2 = await listParagraphs(p2);
  await p2.send({ type: "docxSave", edits: { 0: "Edited" }, digest: list2.digest });
  p2.close();
  // The zip's entry times come from the clock: the saved parts are compared.
  const parts = (bytes) => Object.entries(unzipSync(new Uint8Array(bytes))).map(([n, b]) => `${n}:${sha(b)}`).join("\n");
  assert.equal(parts(fs.readFileSync(file2)), parts(savedOnce));
  assert.ok(documentOf(savedOnce).includes("Edited"));
});

test("docxedit.js: an \"Undo save\" offer still up holds no copy of the Word editor after a release; answered, it says the preview was closed", async (t) => {
  const timers = useFakeTimers();
  sp.resetFake();
  t.after(() => sp.resetFake());
  // Notifications stay up, their replies pending, as in VS Code.
  sp.fake.replies = [];
  const classes = [];
  for (let cycle = 0; cycle < 3; cycle++) {
    let p = await sp.openPreview(docxCopy(`undo${cycle}.docx`));
    const list = await listParagraphs(p);
    await p.send({ type: "docxSave", edits: { 0: `Edit ${cycle}` }, digest: list.digest });
    classes.push(definedRef(docxFile, "EditSession"));
    p.close();
    p = undefined;
    timers.run(2);
    assert.equal(previewIdle().docxLoaded(), false, `released after cycle ${cycle}`);
  }
  assert.deepEqual(
    sp.fake.replies.map((r) => r.items),
    [["Undo save"], ["Undo save"], ["Undo save"]],
  );
  for (const [i, ref] of classes.entries()) assert.ok(await collected(ref), `the Word editor of cycle ${i} is collected while its offer is up`);
  // Undo after the preview closed: said so, without loading the Word editor again.
  sp.fake.infos.length = 0;
  sp.fake.replies[0].answer("Undo save");
  for (let i = 0; i < 20 && sp.fake.infos.length === 0; i++) await new Promise((r) => setImmediate(r));
  assert.deepEqual(sp.fake.infos, ["The preview of undo0.docx was closed, so its save can no longer be undone here."]);
  assert.equal(previewIdle().docxLoaded(), false, "not loaded again");
  sp.resetFake();
});

test("an \"Undo save\" offer still up holds nothing of its closed preview: not its panel, and not its editing session (which keeps the file's previous bytes) while the closed panel is still referenced", async (t) => {
  const timers = useFakeTimers();
  sp.resetFake();
  t.after(() => sp.resetFake());
  sp.fake.replies = [];
  const panels = [];
  for (let cycle = 0; cycle < 3; cycle++) {
    let p = await sp.openPreview(docxCopy(`held${cycle}.docx`));
    const list = await listParagraphs(p);
    await p.send({ type: "docxSave", edits: { 0: `Edit ${cycle}` }, digest: list.digest });
    panels.push(new WeakRef(p.panel));
    p.close();
    p = undefined;
    timers.run(2);
  }
  assert.equal(sp.fake.replies.length, 3, "three offers up");
  for (const [i, ref] of panels.entries()) assert.ok(await collected(ref), `the panel of cycle ${i} is collected while its offer is up`);
  // Answered late, the offer still says the preview was closed.
  sp.fake.infos.length = 0;
  sp.fake.replies[2].answer("Undo save");
  for (let i = 0; i < 20 && sp.fake.infos.length === 0; i++) await new Promise((r) => setImmediate(r));
  assert.deepEqual(sp.fake.infos, ["The preview of held2.docx was closed, so its save can no longer be undone here."]);
  // A closed panel still referenced (VS Code may hold one a while): its session goes at close, so
  // the Word editor it was made by, released, is collected while the offer is up.
  const kept = await sp.openPreview(docxCopy("held-kept.docx"));
  const list = await listParagraphs(kept);
  await kept.send({ type: "docxSave", edits: { 0: "Edit kept" }, digest: list.digest });
  const editor = definedRef(docxFile, "EditSession");
  kept.close();
  timers.run(2);
  assert.equal(previewIdle().docxLoaded(), false, "released");
  assert.ok(await collected(editor), "the session and the Word editor are collected while the closed panel is referenced");
  assert.ok(kept.panel, "the panel is still referenced here");
  sp.resetFake();
});

test("docxedit.js: kept while the offer to restore a failed save is up, after its preview closed; released once it is answered", async (t) => {
  const timers = useFakeTimers();
  sp.resetFake();
  t.after(() => sp.resetFake());
  sp.fake.replies = [];
  const file = docxCopy("failing.docx");
  const before = fs.readFileSync(file);
  const p = await sp.openPreview(file);
  const list = await listParagraphs(p);
  // The save writes part of the file and fails; putting the previous bytes back fails too.
  sp.fake.onWrite = (u, b) => {
    fs.writeFileSync(u.fsPath, b.subarray(0, 10));
    throw new Error("disk full");
  };
  await p.send({ type: "docxSave", edits: { 0: "Edited" }, digest: list.digest });
  sp.fake.onWrite = undefined;
  const offer = sp.fake.replies.find((r) => r.items[0] === "Restore previous version");
  assert.ok(offer, `offered: ${sp.fake.errors.join(" | ")}`);
  p.close();
  timers.run(4);
  assert.equal(previewIdle().docxLoaded(), true, "kept while the offer is up");
  assert.equal(previewIdle().docxHolds(), 1, "the offer holds it");
  offer.answer("Restore previous version");
  for (let i = 0; i < 100 && !sp.fake.infos.some((m) => m.startsWith("Restored")); i++) await new Promise((r) => setTimeout(r, 5));
  assert.deepEqual(sp.fake.infos, ["Restored the previous version of failing.docx."]);
  assert.equal(sha(fs.readFileSync(file)), sha(before), "the previous bytes are back");
  assert.equal(previewIdle().docxHolds(), 0);
  timers.run(2);
  assert.equal(previewIdle().docxLoaded(), false);
  sp.resetFake();
});

test("docxedit.js: a Word preview closed without its text being edited counts no release of the editor it never loaded", async () => {
  const timers = useFakeTimers();
  timers.run(2);
  assert.equal(previewIdle().docxLoaded(), false, "no earlier test holds the Word editor");
  const releases = previewIdle().docx.releases;
  let p = await sp.openPreview(docxCopy("viewed.docx"));
  await p.send({ type: "ready" });
  p.close();
  p = undefined;
  timers.run(2);
  assert.equal(previewIdle().docxLoaded(), false);
  assert.equal(previewIdle().docx.releases, releases, "nothing was released");
  assert.equal(timers.pending.size, 0);
});

// ---------------------------------------------------------------- the PowerPoint controller

test("pptx.js: kept while the startup sweep runs, given back after it", { skip: process.platform === "win32" ? "uses a POSIX shell as the PowerShell stand-in" : false }, async () => {
  const timers = useFakeTimers();
  timers.run(2);
  assert.equal(previewIdle().pptxLoaded(), false, "no earlier test holds the controller");
  const dir = fs.mkdtempSync(path.join(sp.tmp, "sweep-"));
  // A remembered work folder with the out folder of an export whose window is gone (another
  // boot), not marked ended: the sweep loads the controller and runs PowerShell, which is slow.
  const work = path.join(dir, "sve-pptx");
  const parent = path.join(dir, "gs", "pptx-cache");
  const out = path.join(work, "out-0123456789ab");
  fs.mkdirSync(out, { recursive: true });
  fs.mkdirSync(parent, { recursive: true });
  fs.writeFileSync(path.join(parent, "work.json"), JSON.stringify({ local: work, win: work }));
  fs.writeFileSync(path.join(work, "export-slides.ps1"), "");
  fs.writeFileSync(path.join(out, "owner.txt"), JSON.stringify({ kind: "wsl", distro: process.env.WSL_DISTRO_NAME ?? "", boot: "another boot", pid: 9_999_999 }));
  fs.writeFileSync(path.join(out, "state.txt"), "pid=4\n");
  const slow = path.join(dir, "slow-powershell");
  fs.writeFileSync(slow, "#!/bin/bash\nsleep 1\n", { mode: 0o755 });
  sp.setPptxHost({ kind: "wsl", powershell: slow });
  const context = { globalStorageUri: sp.Uri.file(path.join(dir, "gs")), extensionUri: sp.Uri.file(path.join(__dirname, "..")) };
  const sweeping = sp.preview().PreviewProvider.sweep(context);
  for (let i = 0; i < 500 && !previewIdle().pptxLoaded(); i++) await new Promise((r) => setTimeout(r, 2));
  assert.equal(previewIdle().pptxLoaded(), true, "the sweep loaded the controller");
  timers.run(4);
  assert.equal(previewIdle().pptxLoaded(), true, "not released while the sweep runs");
  await sweeping;
  timers.run(2);
  assert.equal(previewIdle().pptxLoaded(), false);
  sp.setPptxHost();
});

test("pptx.js: a deck whose controller cannot start does not keep it loaded", async (t) => {
  const timers = useFakeTimers();
  timers.run(2);
  assert.equal(previewIdle().pptxLoaded(), false, "no earlier test holds the controller");
  const deck = path.join(sp.tmp, "broken.pptx");
  fs.writeFileSync(deck, PLAIN_DECK);
  // A controller whose preview throws as it starts (the bundle is put in the module cache in its place).
  sp.preview();
  const stub = {
    id: pptxFile,
    filename: pptxFile,
    loaded: true,
    children: [],
    exports: {
      PptxPreview: class {
        constructor() {
          throw new Error("cannot start");
        }
      },
      slideCachesAlive: () => 0,
    },
  };
  require.cache[pptxFile] = stub;
  // Taken out even when the test fails, so later tests load the real controller: from the module
  // cache, and from pptxHost.ts, which keeps the module it loaded and the holds taken on it.
  t.after(() => {
    if (require.cache[pptxFile] === stub) delete require.cache[pptxFile];
    previewIdle().resetPptx();
  });
  const context = { globalStorageUri: sp.Uri.file(path.join(sp.tmp, "gs-broken")), extensionUri: sp.Uri.file(path.join(__dirname, "..")) };
  await assert.rejects(sp.openPreview(deck, context), /cannot start/);
  assert.equal(previewIdle().pptxLoaded(), true);
  timers.run(2);
  assert.equal(previewIdle().pptxLoaded(), false, "given back with no panel left to close");
  assert.equal(require.cache[pptxFile], undefined);
});

test("pptx.js: given back after a deck shown as slide text is closed; the session folder is still deleted at shutdown", async () => {
  const timers = useFakeTimers();
  const deck = path.join(sp.tmp, "idle.pptx");
  fs.writeFileSync(deck, PLAIN_DECK);
  sp.setPptxHost();
  const context = { globalStorageUri: sp.Uri.file(path.join(sp.tmp, "gs-idle")), extensionUri: sp.Uri.file(path.join(__dirname, "..")) };
  let p = await sp.openPreview(deck, context);
  await p.send({ type: "ready" });
  assert.ok(p.posted.some((m) => m.type === "outline"), `the slide text is shown: ${p.posted.map((m) => m.type)}`);
  timers.run(4);
  assert.equal(previewIdle().pptxLoaded(), true, "kept while the deck is open");
  const ref = definedRef(pptxFile, "PptxPreview");
  const { provider } = p;
  p.close();
  // The closed panel goes, as in VS Code (its dispose callbacks refer to the deck's controller).
  p = undefined;
  timers.run(2);
  assert.equal(previewIdle().pptxLoaded(), false);
  assert.equal(require.cache[pptxFile], undefined);
  assert.ok(await collected(ref));
  // Shutdown after a release deletes this session's folder without loading the controller.
  const sessionDir = path.join(sp.tmp, "gs-idle", "pptx-cache", `s-${process.pid}`);
  fs.mkdirSync(sessionDir, { recursive: true });
  fs.writeFileSync(path.join(sessionDir, "slide1.png"), "x");
  await provider.shutdown();
  assert.equal(fs.existsSync(sessionDir), false, "the session folder is deleted");
  assert.equal(previewIdle().pptxLoaded(), false, "shutdown did not load it again");
});

test("pptx.js: kept while a slide cache exists (PowerPoint exported a deck this session)", { skip: process.platform === "win32" ? "uses a POSIX shell as the PowerShell stand-in" : false }, async () => {
  const timers = useFakeTimers();
  const fakesDir = fs.mkdtempSync(path.join(sp.tmp, "fakes-"));
  const fakes = writeFakes(fakesDir);
  const deck = path.join(sp.tmp, "exported.pptx");
  fs.writeFileSync(deck, PLAIN_DECK);
  const context = { globalStorageUri: sp.Uri.file(path.join(sp.tmp, "gs-export")), extensionUri: sp.Uri.file(path.join(__dirname, "..")) };
  sp.setPptxHost({ kind: "win32", powershell: fakes.ok });
  const p = await sp.openPreview(deck, context);
  await p.send({ type: "ready" });
  for (let i = 0; i < 500 && !p.posted.some((m) => m.type === "slidesDone" || m.type === "error"); i++) await new Promise((r) => setTimeout(r, 20));
  assert.ok(p.posted.some((m) => m.type === "slide"), `slides were exported: ${[...new Set(p.posted.map((m) => m.type))]}`);
  p.close();
  timers.run(4);
  assert.equal(previewIdle().pptxLoaded(), true, "the slide cache keeps the controller");
  await p.provider.shutdown();
  sp.setPptxHost();
});

test("pptx.js: given back after a deck shown as slide text because PowerPoint is not installed is closed", { skip: process.platform === "win32" ? "uses a POSIX shell as the PowerShell stand-in" : false }, async () => {
  // Windows without PowerPoint: the export is tried, fails, and the deck is shown as slide text.
  // The slide cache made for that export holds no slides, so it must not keep the controller.
  const timers = useFakeTimers();
  timers.run(2);
  assert.equal(previewIdle().pptxLoaded(), false, "no earlier test holds the controller");
  const fakesDir = fs.mkdtempSync(path.join(sp.tmp, "fakes-"));
  const fakes = writeFakes(fakesDir);
  const deck = path.join(sp.tmp, "no-powerpoint.pptx");
  fs.writeFileSync(deck, PLAIN_DECK);
  const context = { globalStorageUri: sp.Uri.file(path.join(sp.tmp, "gs-no-powerpoint")), extensionUri: sp.Uri.file(path.join(__dirname, "..")) };
  sp.setPptxHost({ kind: "win32", powershell: fakes.notInstalled });
  let p = await sp.openPreview(deck, context);
  await p.send({ type: "ready" });
  for (let i = 0; i < 500 && !p.posted.some((m) => m.type === "outline"); i++) await new Promise((r) => setTimeout(r, 20));
  assert.ok(p.posted.some((m) => m.type === "outline"), `the slide text is shown: ${[...new Set(p.posted.map((m) => m.type))]}`);
  timers.run(4);
  assert.equal(previewIdle().pptxLoaded(), true, "kept while the deck is open");
  const { provider } = p;
  p.close();
  p = undefined;
  timers.run(2);
  assert.equal(previewIdle().pptxLoaded(), false, "given back once the deck is closed");
  assert.equal(require.cache[pptxFile], undefined);
  await provider.shutdown();
  sp.setPptxHost();
});

test("the stand-in VS Code: a warning left up takes no queued answer; the next warning answered at once does", async (t) => {
  sp.resetFake();
  t.after(() => sp.resetFake());
  const vscode = require.cache.vscode.exports;
  sp.fake.toastAnswers.push("Reload");
  sp.fake.replies = [];
  const pending = vscode.window.showWarningMessage("left up", "Reload", "Keep");
  await new Promise((r) => setImmediate(r));
  assert.equal(sp.fake.replies.length, 1, "the warning is up, its reply pending");
  assert.deepEqual(sp.fake.toastAnswers, ["Reload"], "the queued answer is still there");
  sp.fake.replies[0].answer("Keep");
  assert.equal(await pending, "Keep");
  sp.fake.replies = undefined;
  assert.equal(await vscode.window.showWarningMessage("answered", "Reload", "Keep"), "Reload");
  assert.deepEqual(sp.fake.toastAnswers, []);
});
