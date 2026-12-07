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
  return timers;
}

/** True once nothing holds `ref`'s target (a released module's exports). */
async function collected(ref) {
  // deref() keeps its target alive until the current job ends, so each check waits a turn before
  // the collection that follows it.
  for (let i = 0; i < 10; i++) {
    await new Promise((r) => setImmediate(r));
    gc();
    await new Promise((r) => setImmediate(r));
    if (ref.deref() === undefined) return true;
  }
  return false;
}

/** Waits until no read runs or waits (a reader child still ending counts as running). */
async function readsDone() {
  const state = () => require.cache[sp.workbookFile]?.exports.readState() ?? { running: false, waiting: 0 };
  for (let i = 0; i < 500 && (state().running || state().waiting > 0); i++) await new Promise((r) => setTimeout(r, 10));
}

const exportsRef = (file) => new WeakRef(require.cache[file].exports);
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
  const ref = exportsRef(sp.workbookFile);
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
  const ref = exportsRef(sp.workbookFile);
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
  const ref = exportsRef(docxFile);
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

// ---------------------------------------------------------------- the PowerPoint controller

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
  const ref = exportsRef(pptxFile);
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
