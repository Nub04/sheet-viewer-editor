"use strict";
// A sheet open in the editor follows its file on disk: when another program (Data Wrangler,
// Excel, a script) rewrites it, a sheet with no unsaved edits reloads, and a sheet with unsaved
// edits asks once what to keep. Its own saves do not count as changes. Also the handoff to Data
// Wrangler, which saves unsaved edits first or leaves them out, as the user chooses.
const test = require("node:test");
const assert = require("node:assert/strict");
const fs = require("fs");
const path = require("path");
const fx = require("./xlsx-fixtures.js");
const { open, cleanup, fake, resetFake, tmp, Uri } = require("./helpers/sheet-provider.js");

test.after(cleanup);

const CSV = "name,qty\napple,1\npear,2\n";
const SETTLE = 300;
const wait = (ms) => new Promise((r) => setTimeout(r, ms));
/** Waits until `ok()` holds, at most `ms`: a slow runner gets more time, a fast one moves on. The assertion after it says what was missing. */
async function waitFor(ok, ms = 8000) {
  for (const t = Date.now(); !ok() && Date.now() - t < ms; ) await wait(20);
}

/** The watcher the sheet set up on its folder. */
function watcherOf(file) {
  const w = fake.watchers.find((x) => x.folder === path.dirname(file) && !x.disposed);
  assert.ok(w, "the sheet watches its folder");
  return w;
}

/** Another program rewrites `file`: new bytes, a later modification time, then a change event. */
async function rewrite(file, text, event = "change") {
  fs.writeFileSync(file, text);
  const later = new Date(Date.now() + 5000);
  fs.utimesSync(file, later, later);
  watcherOf(file)[event].fire(Uri.file(file));
  await wait(SETTLE + 150);
}

const inits = (posts) => posts.filter((m) => m.type === "init").length;

test("a sheet with no unsaved edits reloads when the file changes on disk", async () => {
  resetFake();
  const s = await open(Buffer.from(CSV), "fruit.csv");
  await s.send({ type: "ready" });
  assert.equal(watcherOf(s.file).glob, "*");
  const before = inits(s.posts);
  await rewrite(s.file, "name,qty\napple,7\npear,2\nplum,3\n");
  await waitFor(() => inits(s.posts) > before);
  assert.equal(s.doc.model.sheets[0].cells[1][1], "7");
  assert.equal(s.doc.model.sheets[0].cells[3][0], "plum");
  assert.equal(inits(s.posts), before + 1, "the grid gets the new model");
  assert.equal(fake.warnings.length, 0, "nothing to ask");
  assert.match(fake.status.at(-1), /Reloaded "[^"]*fruit\.csv": it changed on disk/);
  assert.equal(s.doc.isDirty, false);
});

test("a save-by-rename (a create event) reloads too", async () => {
  resetFake();
  const s = await open(Buffer.from(CSV), "renamed.csv");
  await s.send({ type: "ready" });
  await rewrite(s.file, "name,qty\nfig,4\n", "create");
  await waitFor(() => s.doc.model.sheets[0].cells[1][0] === "fig");
  assert.equal(s.doc.model.sheets[0].cells[1][0], "fig");
});

test("the sheet's own save is not a change on disk", async () => {
  resetFake();
  const s = await open(Buffer.from(CSV), "own.csv");
  await s.send({ type: "ready" });
  await s.edit(0, 1, 1, "5");
  assert.equal(s.doc.isDirty, true);
  await s.save();
  assert.equal(s.doc.isDirty, false);
  const before = inits(s.posts);
  watcherOf(s.file).change.fire(Uri.file(s.file));
  await wait(SETTLE + 150);
  assert.equal(inits(s.posts), before, "no reload");
  assert.equal(fake.warnings.length, 0);
  assert.equal(fake.status.length, 0);
});

test("unsaved edits are kept and the user is asked once per change", async () => {
  resetFake();
  const s = await open(Buffer.from(CSV), "conflict.csv");
  await s.send({ type: "ready" });
  await s.edit(0, 1, 1, "42");
  fake.toastAnswers.push("Keep My Edits");
  await rewrite(s.file, "name,qty\napple,100\n");
  await waitFor(() => fake.warnings.length > 0);
  assert.equal(fake.warnings.length, 1);
  assert.match(fake.warnings[0].message, /changed on disk by another program, and you have unsaved edits/);
  assert.deepEqual(fake.warnings[0].items, ["Load from Disk", "Keep My Edits"]);
  assert.equal(s.doc.model.sheets[0].cells[1][1], "42", "the edit stays");
  assert.equal(s.doc.isDirty, true);
  // The same change reported again does not ask again.
  watcherOf(s.file).change.fire(Uri.file(s.file));
  await wait(SETTLE + 150);
  assert.equal(fake.warnings.length, 1);
  // A newer change asks again.
  fake.toastAnswers.push(undefined);
  await rewrite(s.file, "name,qty\napple,200\npear,3\n");
  await waitFor(() => fake.warnings.length > 1);
  assert.equal(fake.warnings.length, 2);
  assert.equal(s.doc.model.sheets[0].cells[1][1], "42");
});

test("Load from Disk runs File: Revert on the sheet, which then matches the file", async () => {
  resetFake();
  const s = await open(Buffer.from(CSV), "load.csv");
  await s.send({ type: "ready" });
  await s.edit(0, 1, 1, "42");
  // VS Code's File: Revert calls the provider's revert for the active editor.
  fake.handlers["workbench.action.files.revert"] = () => s.provider.revertCustomDocument(s.doc);
  s.panel.active = false;
  fake.toastAnswers.push("Load from Disk");
  await rewrite(s.file, "name,qty\napple,100\n");
  await waitFor(() => s.doc.model.sheets[0].cells[1][1] === "100");
  assert.equal(s.panel.active, true, "the sheet is brought to the front first");
  assert.ok(fake.commands.some(([id]) => id === "workbench.action.files.revert"));
  assert.equal(s.doc.model.sheets[0].cells[1][1], "100");
  assert.equal(s.doc.isDirty, false);
});

test("undoing back to the saved state makes the sheet clean, so it reloads", async () => {
  resetFake();
  const s = await open(Buffer.from(CSV), "undo.csv");
  await s.send({ type: "ready" });
  await s.edit(0, 1, 1, "9");
  assert.equal(s.doc.isDirty, true);
  s.undo();
  assert.equal(s.doc.isDirty, false);
  s.redo();
  assert.equal(s.doc.isDirty, true);
  s.undo();
  await rewrite(s.file, "name,qty\nkiwi,8\n");
  await waitFor(() => s.doc.model.sheets[0].cells[1][0] === "kiwi");
  assert.equal(fake.warnings.length, 0);
  assert.equal(s.doc.model.sheets[0].cells[1][0], "kiwi");
});

test("a new edit after an undo past the save point stays unsaved", async () => {
  resetFake();
  const s = await open(Buffer.from(CSV), "branch.csv");
  await s.edit(0, 1, 1, "3");
  await s.save();
  s.undo();
  assert.equal(s.doc.isDirty, true, "undone below the save");
  await s.edit(0, 1, 1, "4");
  assert.equal(s.doc.isDirty, true, "a different edit at the same depth is not the saved one");
});

test("an event for another file in the folder does not reload this one", async () => {
  resetFake();
  const s = await open(Buffer.from(CSV), "mine.csv");
  await s.send({ type: "ready" });
  // This sheet's file changed too, but the event names the other file: only the filter stops a reload.
  fs.writeFileSync(s.file, "name,qty\nchanged,1\n");
  const other = path.join(path.dirname(s.file), "someone-else.csv");
  fs.writeFileSync(other, "x\n1\n");
  const before = inits(s.posts);
  watcherOf(s.file).change.fire(Uri.file(other));
  await wait(SETTLE + 150);
  assert.equal(inits(s.posts), before);
  assert.equal(fake.status.length, 0);
  assert.equal(s.doc.model.sheets[0].cells[1][0], "apple");
});

test("a burst of writes reloads once", async () => {
  resetFake();
  const s = await open(Buffer.from(CSV), "burst.csv");
  await s.send({ type: "ready" });
  const before = inits(s.posts);
  for (let i = 0; i < 5; i++) {
    fs.writeFileSync(s.file, `name,qty\napple,${i}\n`);
    watcherOf(s.file).change.fire(Uri.file(s.file));
    await wait(20);
  }
  const later = new Date(Date.now() + 5000);
  fs.utimesSync(s.file, later, later);
  await wait(SETTLE + 150);
  await waitFor(() => s.doc.model.sheets[0].cells[1][1] === "4" && inits(s.posts) > before);
  assert.equal(inits(s.posts), before + 1);
  assert.equal(s.doc.model.sheets[0].cells[1][1], "4");
});

test("a workbook caught mid-write is read again a second later", async () => {
  resetFake();
  const good = fx.buildWorkbook();
  const s = await open(good, "book.xlsx");
  await s.send({ type: "ready" });
  const first = s.doc.model;
  // Half a zip does not parse; the sheet keeps what it has.
  await rewrite(s.file, good.subarray(0, Math.floor(good.length / 2)));
  assert.equal(s.doc.model, first);
  // The writer finishes with a different workbook (one with a table); the retry picks it up.
  fs.writeFileSync(s.file, fx.buildWorkbook({ table: true }));
  const later = new Date(Date.now() + 9000);
  fs.utimesSync(s.file, later, later);
  // A second later, and the time of a read (in a child process, slower on some machines).
  for (let t = Date.now(); s.doc.model === first && Date.now() - t < 5000; ) await wait(20);
  assert.notEqual(s.doc.model, first, "reloaded");
  assert.equal(fake.warnings.length, 0);
});

test("closing the sheet stops watching", async () => {
  resetFake();
  const s = await open(Buffer.from(CSV), "closed.csv");
  const w = watcherOf(s.file);
  s.close();
  assert.equal(w.disposed, true);
});

test("a sheet restored from a backup counts as unsaved", async () => {
  resetFake();
  const file = path.join(tmp, "restored.csv");
  const backup = path.join(tmp, "restored.backup");
  fs.writeFileSync(file, CSV);
  fs.writeFileSync(backup, "name,qty\napple,55\n");
  const { SheetEditorProvider } = require(path.join(tmp, "provider.js"));
  const provider = new SheetEditorProvider({ extensionUri: Uri.file(path.join(__dirname, "..")) });
  const doc = await provider.openCustomDocument(Uri.file(file), { backupId: "file://" + backup });
  assert.equal(doc.model.sheets[0].cells[1][1], "55");
  assert.equal(doc.isDirty, true);
  // A backup that cannot be read falls back to the file, which has nothing unsaved.
  const doc2 = await provider.openCustomDocument(Uri.file(file), { backupId: "file://" + path.join(tmp, "missing.backup") });
  assert.equal(doc2.isDirty, false);
});

test("an edit made while the changed file is being read is kept, and the user is asked", async () => {
  resetFake();
  const s = await open(Buffer.from(CSV), "race.csv");
  await s.send({ type: "ready" });
  fake.readDelay = 250;
  fs.writeFileSync(s.file, "name,qty\nother,9\n");
  watcherOf(s.file).change.fire(Uri.file(s.file));
  // The read starts when the burst settles; the edit lands while it is in flight.
  await wait(SETTLE + 80);
  await s.edit(0, 1, 0, "mine");
  // After the read, the disk is looked at again (slowly too) before the question.
  for (let t = Date.now(); fake.warnings.length === 0 && Date.now() - t < 3000; ) await wait(20);
  await wait(300);
  fake.readDelay = 0;
  assert.equal(s.doc.model.sheets[0].cells[1][0], "mine", "the edit is not wiped");
  assert.equal(s.doc.isDirty, true, "and still counts as unsaved");
  assert.equal(fake.warnings.length, 1, "the user is asked instead");
  assert.match(fake.warnings[0].message, /you have unsaved edits/);
});

/** An .xlsx of one sheet whose A1 holds `text`: another program's version. */
function otherVersion(text = "other") {
  const XLSX = require("xlsx");
  const book = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(book, XLSX.utils.aoa_to_sheet([[text]]), "Sheet1");
  return new Uint8Array(XLSX.write(book, { type: "buffer", bookType: "xlsx" }));
}

/**
 * Holds the reader with another read (workbooks are read one at a time, in a child process)
 * until the test lets it go, so the test can act while a reload's read waits. The other read
 * would run for more than 20 s on its own; it has a 120 s limit and is cancelled by the
 * returned function, which resolves once no read runs or waits.
 */
async function holdReader() {
  const { workbook } = require("./helpers/sheet-provider.js");
  const far = require("./helpers/hostile-books.js").sharedForm("farCell");
  // The open's child may still be exiting: the other read must be the one that runs.
  await readsDone();
  const stop = new AbortController();
  const other = workbook.parseModel(far, "xlsx", { timeoutMs: 120_000, signal: stop.signal }).catch(() => {});
  for (let t = Date.now(); !workbook.readState().running && Date.now() - t < 3000; ) await wait(10);
  assert.equal(workbook.readState().running, true, "the other read runs");
  return async () => {
    stop.abort();
    await other;
    await readsDone();
  };
}

/**
 * Another program writes `bytes` to `s.file`, with a change event; resolves once the sheet's
 * look has read those bytes and then queued its read or stopped (polled, not a fixed wait).
 */
async function writeAndRead(s, bytes) {
  const want = sha1(bytes);
  let seen = false;
  const before = fake.onRead;
  fake.onRead = (read) => {
    before?.(read);
    if (sha1(read) === want) seen = true;
  };
  try {
    fs.writeFileSync(s.file, bytes);
    watcherOf(s.file).change.fire(Uri.file(s.file));
    for (let t = Date.now(); !seen && Date.now() - t < 3000; ) await wait(5);
    assert.ok(seen, "the change was read");
    // Until the look has queued its read (reload.read is set as it does) or stopped.
    const reload = s.doc.reload;
    for (let t = Date.now(); !reload.read && reload.running && !reload.again && Date.now() - t < 3000; ) await wait(2);
  } finally {
    fake.onRead = before;
  }
}

/** Waits until `n` reads wait behind the running one (or 3 s), then a little longer. */
async function untilWaiting(n) {
  const { workbook } = require("./helpers/sheet-provider.js");
  for (let t = Date.now(); workbook.readState().waiting < n && Date.now() - t < 3000; ) await wait(10);
  await wait(50);
}

/** A reload of `s` whose read waits behind another read until the returned function lets it go. */
async function slowReload(s, otherVersion) {
  const { workbook } = require("./helpers/sheet-provider.js");
  const release = await holdReader();
  fs.writeFileSync(s.file, otherVersion);
  watcherOf(s.file).change.fire(Uri.file(s.file));
  // Polled, not a fixed wait: the reload's read starts once the burst settles and the file is read.
  await untilWaiting(1);
  assert.equal(workbook.readState().waiting, 1, "the reload waits behind the other read");
  return release;
}

test("a save and an undo while a changed file is read: the reload neither loads the version the save replaced nor calls the sheet clean", async () => {
  resetFake();
  const s = await open(fx.buildWorkbook(), "save-undo.xlsx");
  await s.send({ type: "ready" });
  const before = s.doc.model.sheets[0].cells[0][0];
  const done = await slowReload(s, otherVersion());
  // While the reload waits: an edit, a save (over the other program's version, asked first), an undo.
  await s.edit(0, 0, 0, "mine");
  await s.save();
  s.undo();
  await done();
  assert.notEqual(before, "other");
  assert.equal(s.doc.model.sheets[0].cells[0][0], before, "the sheet shows what the undo left, not the version the save replaced");
  assert.equal(s.doc.isDirty, true, "the file holds the saved edit, so the sheet is unsaved");
  assert.ok(fs.readFileSync(s.file).length > 0);
  const { workbook } = require("./helpers/sheet-provider.js");
  const onDisk = await workbook.parseModel(new Uint8Array(fs.readFileSync(s.file)), "xlsx");
  assert.equal(onDisk.sheets[0].cells[0][0], "mine", "the file on disk is the save");
  assert.ok(!fake.warnings.some((w) => /you have unsaved edits/.test(w.message)), "its own save is not asked about as another program's change");
});

test("a save while a changed file is read: the reload stops quietly, the sheet stays as saved", async () => {
  resetFake();
  const s = await open(fx.buildWorkbook(), "save-during.xlsx");
  await s.send({ type: "ready" });
  const reads = countReads();
  const done = await slowReload(s, otherVersion());
  await s.edit(0, 0, 0, "mine");
  await s.save();
  await done();
  await readsDone();
  assert.equal(reads(), 2, "the other read and the reload's, and no more: the file holds the save");
  assert.equal(s.doc.model.sheets[0].cells[0][0], "mine");
  assert.equal(s.doc.isDirty, false);
  assert.ok(!fake.warnings.some((w) => /you have unsaved edits/.test(w.message)), JSON.stringify(fake.warnings.map((w) => w.message)));
});

/**
 * Counts the workbook reads that start from now on (each in a child process of its own), the
 * other read in these tests included; returns a function that gives the count and stops counting.
 */
function countReads() {
  const cp = require("child_process");
  const fork = cp.fork;
  let n = 0;
  cp.fork = (...args) => {
    n++;
    return fork(...args);
  };
  const stop = () => {
    cp.fork = fork;
    return n;
  };
  stop.peek = () => n;
  return stop;
}

/** Waits until no read runs or waits, and then a little longer, so a look at the disk that follows has ended too. */
async function readsDone() {
  const { workbook } = require("./helpers/sheet-provider.js");
  for (let quiet = 0, t = Date.now(); quiet < 30 && Date.now() - t < 20000; ) {
    await wait(10);
    quiet = workbook.readState().running || workbook.readState().waiting ? 0 : quiet + 1;
  }
  await wait(100);
}

/**
 * Another program writes each of `versions` to `s.file`, more than the settle time apart, while
 * another read holds the reader. `between` runs after the last version is written, while the
 * reload still waits. Returns the most reads seen waiting at once.
 */
async function changesDuringRead(s, versions, between = async () => {}) {
  const { workbook } = require("./helpers/sheet-provider.js");
  const release = await holdReader();
  let most = 0;
  for (const bytes of versions) {
    await writeAndRead(s, bytes);
    most = Math.max(most, workbook.readState().waiting);
  }
  await between();
  await release();
  return most;
}

const sha1 = (bytes) => require("crypto").createHash("sha1").update(bytes).digest("hex");

test("two changes while a clean sheet's reload waits: the second replaces the first, and the sheet ends on it", async (t) => {
  resetFake();
  const s = await open(fx.buildWorkbook(), "two-changes.xlsx");
  await s.send({ type: "ready" });
  const reads = countReads();
  const most = await changesDuringRead(s, [otherVersion("A"), otherVersion("B")]);
  const n = reads();
  t.diagnostic(`${n} reads, at most ${most} waiting`);
  assert.equal(s.doc.model.sheets[0].cells[0][0], "B", "the sheet shows the version on disk");
  assert.equal(s.doc.isDirty, false);
  assert.equal(s.doc.diskHash, sha1(fs.readFileSync(s.file)));
  assert.deepEqual(fake.warnings.map((w) => w.message), []);
  assert.equal(most, 1, "one reload waits for the document, not one for each change");
  assert.equal(n, 2, "the other read and B's: A's waiting read was replaced before it ran");
});

test("two changes while a sheet's reload waits, and an edit before they are read: the user is asked once, about the second", async () => {
  resetFake();
  const s = await open(fx.buildWorkbook(), "two-dirty.xlsx");
  await s.send({ type: "ready" });
  const before = s.doc.model.sheets[0].cells[0][0];
  const b = otherVersion("B");
  fake.toastAnswers.push("Keep My Edits");
  await changesDuringRead(s, [otherVersion("A"), b], () => s.edit(0, 0, 0, "mine"));
  for (let t = Date.now(); fake.warnings.length === 0 && Date.now() - t < 3000; ) await wait(10);
  await wait(200);
  const asked = fake.warnings.filter((w) => /you have unsaved edits/.test(w.message));
  assert.equal(asked.length, 1, JSON.stringify(fake.warnings.map((w) => w.message)));
  assert.equal(s.doc.keptHash, sha1(b), "the answer is about the version on disk, B");
  assert.equal(s.doc.model.sheets[0].cells[0][0], "mine", "the edit is kept");
  assert.notEqual(before, "mine");
  assert.equal(s.doc.isDirty, true);
});

test("three changes while a clean sheet's reload waits: the sheet ends on the third, read once", async (t) => {
  resetFake();
  const s = await open(fx.buildWorkbook(), "three-changes.xlsx");
  await s.send({ type: "ready" });
  const reads = countReads();
  const most = await changesDuringRead(s, [otherVersion("A"), otherVersion("B"), otherVersion("C")]);
  const n = reads();
  t.diagnostic(`${n} reads, at most ${most} waiting`);
  assert.equal(s.doc.model.sheets[0].cells[0][0], "C");
  assert.equal(s.doc.isDirty, false);
  assert.deepEqual(fake.warnings.map((w) => w.message), []);
  assert.equal(most, 1);
  assert.equal(n, 2);
});

test("a change, then the original back, while the reload waits: the clean sheet keeps showing the file on disk", async (t) => {
  resetFake();
  const s = await open(fx.buildWorkbook(), "flipback.xlsx");
  await s.send({ type: "ready" });
  const shown = s.doc.model.sheets[0].cells[0][0];
  const original = fs.readFileSync(s.file);
  const reads = countReads();
  await changesDuringRead(s, [otherVersion("A"), original]);
  const n = reads();
  t.diagnostic(`${n} reads`);
  assert.equal(sha1(fs.readFileSync(s.file)), sha1(original));
  assert.equal(s.doc.model.sheets[0].cells[0][0], shown, "the sheet shows the file on disk, not A");
  assert.equal(s.doc.diskHash, sha1(original));
  assert.equal(s.doc.isDirty, false);
  assert.deepEqual(fake.warnings.map((w) => w.message), []);
  assert.equal(n, 1, "only the other read: A's read was replaced, and the original needs none");
});

test("a change that loads is followed by a look at the disk: a later version is not left unread", async () => {
  resetFake();
  const s = await open(fx.buildWorkbook(), "after-load.xlsx");
  await s.send({ type: "ready" });
  const { workbook } = require("./helpers/sheet-provider.js");
  await readsDone();
  const reads = countReads();
  // A is read now; B is written while A's read runs, with no event of its own (a lost or
  // merged watcher event): the look after A's load finds it.
  fs.writeFileSync(s.file, otherVersion("A"));
  watcherOf(s.file).change.fire(Uri.file(s.file));
  for (let t = Date.now(); reads.peek() < 1 && Date.now() - t < 3000; ) await wait(5);
  fs.writeFileSync(s.file, otherVersion("B"));
  await readsDone();
  reads();
  assert.equal(s.doc.model.sheets[0].cells[0][0], "B");
  assert.equal(s.doc.diskHash, sha1(fs.readFileSync(s.file)));
});

test("a program that keeps writing the file: one reload waits for the document, keeps one file, and the sheet ends on the last version", async (t) => {
  resetFake();
  const s = await open(fx.buildWorkbook(), "writer.xlsx");
  await s.send({ type: "ready" });
  const { workbook } = require("./helpers/sheet-provider.js");
  const v8 = require("v8");
  v8.setFlagsFromString("--expose-gc");
  const gc = require("vm").runInNewContext("gc");
  const kept = [];
  fake.onRead = (bytes) => kept.push(new WeakRef(bytes));
  const reads = countReads();
  const release = await holdReader();
  const versions = 8;
  let most = 0;
  // Every 400 ms, past the settle time: each write is a change event of its own.
  for (let i = 1; i <= versions; i++) {
    await writeAndRead(s, otherVersion(`v${i}`));
    most = Math.max(most, workbook.readState().waiting);
  }
  await wait(10);
  gc();
  await wait(10);
  gc();
  const alive = kept.filter((r) => r.deref() !== undefined).length;
  fake.onRead = undefined;
  await release();
  const n = reads();
  t.diagnostic(`${n} reads for ${versions} changes; at most ${most} waiting; ${alive} of ${kept.length} files read still held`);
  assert.equal(s.doc.model.sheets[0].cells[0][0], `v${versions}`);
  assert.deepEqual(fake.warnings.map((w) => w.message), []);
  assert.equal(most, 1, "one reload waits for the document");
  assert.ok(kept.length >= versions, `${kept.length} reads of the file`);
  assert.ok(alive <= 1, `${alive} of the files read are still held: only the waiting one may be`);
  // The other read and the last version's: the replaced ones never ran.
  assert.equal(n, 2, `${n} reads`);
  // And then it stops: no read starts on its own.
  const more = countReads();
  await wait(1000);
  assert.equal(workbook.readState().running || workbook.readState().waiting > 0, false);
  assert.equal(more(), 0);
});

test("a look started by the one-second retry that finds another half-written version tries once more", async () => {
  resetFake();
  const good = fx.buildWorkbook();
  const s = await open(good, "retry-again.xlsx");
  await s.send({ type: "ready" });
  const first = s.doc.model;
  await readsDone();
  const reads = countReads();
  const until = async (n) => {
    for (let t = Date.now(); reads.peek() < n && Date.now() - t < 6000; ) await wait(5);
  };
  // Half of one version; once its read starts, half of another (no event: the writer is
  // still at it). Each is read once it has settled and fails.
  fs.writeFileSync(s.file, good.subarray(0, Math.floor(good.length / 2)));
  watcherOf(s.file).change.fire(Uri.file(s.file));
  await until(1);
  fs.writeFileSync(s.file, fx.buildWorkbook({ table: true }).subarray(0, 300));
  // The retry a second later reads the second half-version; once that read starts, the writer finishes.
  await until(2);
  const done = otherVersion("done");
  fs.writeFileSync(s.file, done);
  for (let t = Date.now(); s.doc.model === first && fake.warnings.length === 0 && Date.now() - t < 8000; ) await wait(20);
  await readsDone();
  reads();
  assert.deepEqual(fake.warnings.map((w) => w.message), [], "a new half-written version gets its own second look");
  assert.equal(s.doc.model.sheets[0].cells[0][0], "done");
});

test("a file that could not be read once, then could, gets a second try the next time it cannot be read", async () => {
  resetFake();
  const s = await open(fx.buildWorkbook(), "locked-twice.xlsx");
  await s.send({ type: "ready" });
  await readsDone();
  // The next read of the file fails, as a locked file's does; the retry a second later reads it.
  const lockOnce = () => {
    let left = 1;
    fake.onRead = () => {
      if (left-- > 0) throw Object.assign(new Error("locked"), { code: "EBUSY" });
    };
  };
  for (const text of ["first", "second"]) {
    lockOnce();
    fs.writeFileSync(s.file, otherVersion(text));
    watcherOf(s.file).change.fire(Uri.file(s.file));
    for (let t = Date.now(); s.doc.model.sheets[0].cells[0][0] !== text && fake.warnings.length === 0 && Date.now() - t < 8000; ) await wait(20);
    assert.deepEqual(fake.warnings.map((w) => w.message), [], `${text}: retried, not reported`);
    assert.equal(s.doc.model.sheets[0].cells[0][0], text);
  }
  fake.onRead = undefined;
});

test("undo after a reload from another program leaves the new content alone", async () => {
  resetFake();
  const s = await open(Buffer.from(CSV), "undo-stale.csv");
  await s.send({ type: "ready" });
  // An edit that grows the sheet to 6 rows, saved.
  await s.edit(0, 5, 0, "grown");
  await s.save();
  const rows = ["name,qty"];
  for (let i = 0; i < 50; i++) rows.push(`item${i},${i}`);
  await rewrite(s.file, rows.join("\n") + "\n");
  await waitFor(() => s.doc.model.sheets[0].cells.length === 51);
  assert.equal(s.doc.model.sheets[0].cells.length, 51);
  s.undo();
  assert.equal(s.doc.model.sheets[0].cells.length, 51, "the old step does not cut the new rows");
  assert.equal(s.doc.model.sheets[0].cells[5][0], "item4");
  s.redo();
  assert.equal(s.doc.model.sheets[0].cells[5][0], "item4");
  // Edits made after the reload undo normally.
  await s.edit(0, 1, 1, "x");
  s.undo();
  assert.equal(s.doc.model.sheets[0].cells[1][1], "0");
});

test("File: Revert of an unchanged file keeps its undo steps working", async () => {
  resetFake();
  const s = await open(Buffer.from(CSV), "revert-same.csv");
  await s.edit(0, 1, 1, "5");
  await s.provider.revertCustomDocument(s.doc);
  assert.equal(s.doc.model.sheets[0].cells[1][1], "1");
  // The same content came back, so the edit step still applies to it.
  s.undo();
  assert.equal(s.doc.model.sheets[0].cells[1][1], "1");
  s.redo();
  assert.equal(s.doc.model.sheets[0].cells[1][1], "5");
});

test("a same-size rewrite with the same modification time still counts", async () => {
  resetFake();
  const s = await open(Buffer.from(CSV), "coarse.csv");
  await s.send({ type: "ready" });
  const st = fs.statSync(s.file);
  fs.writeFileSync(s.file, CSV.replace("apple,1", "apple,2"));
  fs.utimesSync(s.file, st.atime, st.mtime);
  assert.equal(fs.statSync(s.file).size, st.size);
  watcherOf(s.file).change.fire(Uri.file(s.file));
  await wait(SETTLE + 150);
  await waitFor(() => s.doc.model.sheets[0].cells[1][1] === "2");
  assert.equal(s.doc.model.sheets[0].cells[1][1], "2");
});

test("saving over a change the sheet never saw asks first", async () => {
  resetFake();
  const s = await open(Buffer.from(CSV), "unseen.csv");
  await s.edit(0, 1, 1, "5");
  // Another program writes; no event arrives (a missed or dismissed change).
  fs.writeFileSync(s.file, "name,qty\ntheirs,1\n");
  fake.answers.push(undefined);
  await assert.rejects(s.save(), /Save cancelled: the file on disk was left unchanged/);
  assert.match(fs.readFileSync(s.file, "utf8"), /theirs/);
  assert.match(fake.warnings.find((w) => w.modal).message, /changed on disk by another program since it was opened or last saved here/);
  assert.equal(fake.warnings.find((w) => w.modal).modal, true);
  // A newer version on disk asks again, and Save Anyway writes.
  fs.writeFileSync(s.file, "name,qty\ntheirs,2\n");
  fake.answers.push("Save Anyway");
  await s.save();
  assert.match(fs.readFileSync(s.file, "utf8"), /apple,5/);
  // The next save does not ask again: the file is the version this sheet wrote.
  const asked = fake.warnings.length;
  await s.edit(0, 1, 1, "6");
  await s.save();
  assert.equal(fake.warnings.length, asked);
});

test("after Keep My Edits, saving replaces that version without asking again", async () => {
  resetFake();
  const s = await open(Buffer.from(CSV), "kept.csv");
  await s.send({ type: "ready" });
  await s.edit(0, 1, 1, "5");
  fake.toastAnswers.push("Keep My Edits");
  await rewrite(s.file, "name,qty\ntheirs,1\n");
  await waitFor(() => fake.warnings.length > 0);
  assert.equal(fake.warnings.length, 1);
  await s.save();
  assert.equal(fake.warnings.length, 1, "no overwrite question");
  assert.match(fs.readFileSync(s.file, "utf8"), /apple,5/);
});

test("a dismissed question still guards the next save", async () => {
  resetFake();
  const s = await open(Buffer.from(CSV), "dismissed.csv");
  await s.send({ type: "ready" });
  await s.edit(0, 1, 1, "5");
  fake.toastAnswers.push(undefined);
  await rewrite(s.file, "name,qty\ntheirs,1\n");
  fake.answers.push(undefined);
  await assert.rejects(s.save(), /Save cancelled/);
  assert.match(fs.readFileSync(s.file, "utf8"), /theirs/);
});

test("Load from Disk reloads even when File: Revert does nothing", async () => {
  resetFake();
  const s = await open(Buffer.from(CSV), "skipped-revert.csv");
  await s.send({ type: "ready" });
  await s.edit(0, 1, 1, "42");
  // VS Code may skip its revert (it thinks the document is clean) or not wait for it.
  fake.handlers["workbench.action.files.revert"] = async () => {};
  fake.toastAnswers.push("Load from Disk");
  await rewrite(s.file, "name,qty\napple,100\n");
  await waitFor(() => s.doc.model.sheets[0].cells[1][1] === "100");
  assert.equal(s.doc.model.sheets[0].cells[1][1], "100");
  assert.equal(s.doc.isDirty, false);
});

test("a file that still cannot be read after the retry is reported", async () => {
  resetFake();
  const good = fx.buildWorkbook();
  const s = await open(good, "locked.xlsx");
  await s.send({ type: "ready" });
  const first = s.doc.model;
  await rewrite(s.file, good.subarray(0, 100));
  // Two reads in a child process, the retry between them: up to 5 s on a slow runner.
  for (let t = Date.now(); fake.warnings.length === 0 && Date.now() - t < 5000; ) await wait(20);
  await wait(300);
  assert.equal(s.doc.model, first);
  assert.equal(fake.warnings.length, 1);
  assert.match(fake.warnings[0].message, /changed on disk but could not be read/);
});

test("file paths compare case-insensitively except on Linux", () => {
  const esbuild = require("esbuild");
  const out = path.join(tmp, "diskWatch.js");
  esbuild.buildSync({
    entryPoints: [path.join(__dirname, "../src/sheet/diskWatch.ts")],
    bundle: true,
    platform: "node",
    format: "cjs",
    outfile: out,
    external: ["vscode"],
    logLevel: "error",
  });
  const { sameFile } = require(out);
  const a = Uri.file("/data/Book.csv");
  const b = Uri.file("/data/book.csv");
  assert.equal(sameFile(a, b, "linux"), false);
  assert.equal(sameFile(a, b, "darwin"), true);
  assert.equal(sameFile(a, b, "win32"), true);
  assert.equal(sameFile(a, Uri.file("/data/Book.csv"), "linux"), true);
});

test("an edit typed while File: Revert reads the file keeps the sheet unsaved", async () => {
  resetFake();
  const s = await open(Buffer.from(CSV), "revert-race.csv");
  fake.readDelay = 200;
  const reverting = s.provider.revertCustomDocument(s.doc);
  await wait(50);
  await s.edit(0, 1, 0, "typed");
  await reverting;
  fake.readDelay = 0;
  assert.equal(s.doc.isDirty, true, "not called clean while VS Code holds the edit");
});

test("Load from Disk says so when the tab cannot be brought forward", async () => {
  resetFake();
  const s = await open(Buffer.from(CSV), "no-front.csv");
  await s.send({ type: "ready" });
  await s.edit(0, 1, 1, "42");
  s.panel.active = false;
  s.panel.reveal = () => {}; // stays in the background
  fake.toastAnswers.push("Load from Disk");
  await rewrite(s.file, "name,qty\napple,100\n");
  await waitFor(() => s.doc.model.sheets[0].cells[1][1] === "100" && fake.infos.some((m) => /no-front\.csv" from disk/.test(m)));
  assert.equal(s.doc.model.sheets[0].cells[1][1], "100");
  assert.ok(!fake.commands.some(([id]) => id === "workbench.action.files.revert"));
  assert.match(fake.infos.at(-1), /Loaded "[^"]*no-front\.csv" from disk\. Its tab may still show unsaved changes/);
});

test("declining to save over a change asks once; later saves stop quietly until Replace on Disk", async () => {
  resetFake();
  const s = await open(Buffer.from(CSV), "autosave.csv");
  await s.edit(0, 1, 1, "5");
  fs.writeFileSync(s.file, "name,qty\ntheirs,1\n");
  fake.answers.push(undefined); // the modal: no
  await assert.rejects(s.save(), /Save cancelled/);
  const modals = () => fake.warnings.filter((w) => w.modal).length;
  assert.equal(modals(), 1);
  const offer = fake.warnings.find((w) => !w.modal && /was not saved: another program changed it on disk/.test(w.message));
  assert.ok(offer, "a message offers the way out");
  assert.deepEqual(offer.items, ["Replace on Disk"]);
  // Auto-save tries again: no second question, still not written.
  await assert.rejects(s.save(), /so it was not saved\. Choose Replace on Disk/);
  assert.equal(modals(), 1);
  assert.match(fs.readFileSync(s.file, "utf8"), /theirs/);
});

test("Replace on Disk lets the next save write over that version", async () => {
  resetFake();
  const s = await open(Buffer.from(CSV), "replace.csv");
  await s.edit(0, 1, 1, "5");
  fs.writeFileSync(s.file, "name,qty\ntheirs,1\n");
  fake.answers.push(undefined);
  fake.toastAnswers.push("Replace on Disk");
  await assert.rejects(s.save(), /Save cancelled/);
  await waitFor(() => fake.status.some((m) => /replace\.csv" replaces the version on disk/.test(m)));
  assert.match(fake.status.at(-1), /next save of "[^"]*replace\.csv" replaces the version on disk/);
  await s.save();
  assert.match(fs.readFileSync(s.file, "utf8"), /apple,5/);
});

test("a change made while VS Code was closed still asks before a restored sheet saves over it", async () => {
  resetFake();
  const s = await open(Buffer.from(CSV), "hotexit.csv");
  await s.edit(0, 1, 1, "5");
  const dest = Uri.file(path.join(tmp, "hotexit.backup"));
  const backup = await s.provider.backupCustomDocument(s.doc, { destination: dest });
  assert.ok(fs.existsSync(dest.fsPath + ".base"), "the backup records its base version");
  // VS Code closes; another program edits the file; VS Code restores the sheet.
  fs.writeFileSync(s.file, "name,qty\ntheirs,1\n");
  const { SheetEditorProvider } = require(path.join(tmp, "provider.js"));
  const provider = new SheetEditorProvider({ extensionUri: Uri.file(path.join(__dirname, "..")) });
  const doc = await provider.openCustomDocument(Uri.file(s.file), { backupId: backup.id });
  assert.equal(doc.isDirty, true);
  assert.equal(doc.model.sheets[0].cells[1][1], "5");
  fake.answers.push(undefined);
  await assert.rejects(provider.saveCustomDocument(doc), /Save cancelled/);
  assert.match(fs.readFileSync(s.file, "utf8"), /theirs/);
  await backup.delete();
  assert.ok(!fs.existsSync(dest.fsPath) && !fs.existsSync(dest.fsPath + ".base"), "both files are removed");
});

test("a restored sheet whose file changed while VS Code was closed asks at open, and says its edits are the ones restored from the last session", async () => {
  resetFake();
  const s = await open(Buffer.from(CSV), "restored-ask.csv");
  await s.edit(0, 1, 1, "5");
  const dest = Uri.file(path.join(tmp, "restored-ask.backup"));
  const backup = await s.provider.backupCustomDocument(s.doc, { destination: dest });
  s.close();
  fs.writeFileSync(s.file, "name,qty\ntheirs,1\n");
  resetFake();
  const again = await open(undefined, "restored-ask.csv", { file: s.file, backupId: backup.id });
  for (let t = Date.now(); fake.warnings.length === 0 && Date.now() - t < 5000; ) await new Promise((r) => setTimeout(r, 10));
  assert.equal(fake.warnings.length, 1);
  const { message, items } = fake.warnings[0];
  assert.match(message, /^"[a-z0-9]+-restored-ask\.csv" was changed on disk by another program since your last session\. The unsaved edits here are the ones restored from that session\. /);
  assert.match(message, /Load the version on disk \(the restored edits are then dropped for good\), or keep your edits/);
  assert.deepEqual(items, ["Load from Disk", "Keep My Edits"]);
  again.close();
  await backup.delete();
});

test("after the open-time question about restored edits is answered and new edits are made, a later change on disk is asked about as this session's edits", async () => {
  resetFake();
  const s = await open(Buffer.from(CSV), "restored-later.csv");
  await s.edit(0, 1, 1, "5");
  const dest = Uri.file(path.join(tmp, "restored-later.backup"));
  const backup = await s.provider.backupCustomDocument(s.doc, { destination: dest });
  s.close();
  fs.writeFileSync(s.file, "name,qty\ntheirs,1\n");
  resetFake();
  fake.toastAnswers.push("Keep My Edits");
  const again = await open(undefined, "restored-later.csv", { file: s.file, backupId: backup.id });
  for (let t = Date.now(); fake.warnings.length === 0 && Date.now() - t < 5000; ) await wait(10);
  assert.match(fake.warnings[0].message, /since your last session/);
  await wait(20);
  // New edits in this session, then another program rewrites the file.
  await again.edit(0, 2, 1, "7");
  await rewrite(again.file, "name,qty\nlater,2\n");
  for (let t = Date.now(); fake.warnings.length < 2 && Date.now() - t < 5000; ) await wait(10);
  assert.equal(fake.warnings.length, 2);
  const later = fake.warnings[1].message;
  assert.doesNotMatch(later, /last session|ones restored/, later);
  assert.match(later, /was changed on disk by another program, and you have unsaved edits here\./);
  again.close();
  await backup.delete();
});

// ------------------------------------------------------------ Data Wrangler

const openWith = () => fake.commands.filter(([id]) => id === "vscode.openWith");

test("Open in Data Wrangler opens the file in Data Wrangler's editor", async () => {
  resetFake();
  fake.installed.add("ms-toolsai.datawrangler");
  const s = await open(Buffer.from(CSV), "dw.csv");
  await s.provider.openInDataWrangler(Uri.file(s.file));
  assert.equal(openWith().length, 1);
  assert.equal(openWith()[0][1].fsPath, s.file);
  assert.equal(openWith()[0][2], "jupyter-data-wrangler");
  assert.equal(fake.warnings.length, 0);
});

test("without a file argument it uses the active sheet", async () => {
  resetFake();
  fake.installed.add("ms-toolsai.datawrangler");
  const s = await open(Buffer.from(CSV), "active.csv");
  await s.provider.openInDataWrangler();
  assert.equal(openWith()[0][1].fsPath, s.file);
});

test("Data Wrangler not installed: says so and opens nothing", async () => {
  resetFake();
  const s = await open(Buffer.from(CSV), "nodw.csv");
  await s.provider.openInDataWrangler(Uri.file(s.file));
  assert.equal(openWith().length, 0);
  assert.match(fake.warnings[0].message, /Data Wrangler is not installed/);
});

test("unsaved edits: Save and Open saves first", async () => {
  resetFake();
  fake.installed.add("ms-toolsai.datawrangler");
  const s = await open(Buffer.from(CSV), "save-open.csv");
  await s.edit(0, 1, 1, "77");
  fake.handlers["workbench.action.files.save"] = () => s.provider.saveCustomDocument(s.doc);
  fake.answers.push("Save and Open");
  await s.provider.openInDataWrangler(Uri.file(s.file));
  assert.equal(fake.warnings[0].modal, true);
  assert.match(fake.warnings[0].message, /has unsaved edits\. Data Wrangler reads the file on disk/);
  assert.match(fs.readFileSync(s.file, "utf8"), /apple,77/);
  assert.equal(openWith().length, 1);
});

test("unsaved edits: a save that is cancelled opens nothing", async () => {
  resetFake();
  fake.installed.add("ms-toolsai.datawrangler");
  const s = await open(Buffer.from(CSV), "cancel.csv");
  await s.edit(0, 1, 1, "77");
  // The save asks a question and the user says no: the document stays unsaved.
  fake.handlers["workbench.action.files.save"] = async () => {};
  fake.answers.push("Save and Open");
  await s.provider.openInDataWrangler(Uri.file(s.file));
  assert.equal(openWith().length, 0);
});

test("unsaved edits: Open Saved Version leaves the edits and the file alone", async () => {
  resetFake();
  fake.installed.add("ms-toolsai.datawrangler");
  const s = await open(Buffer.from(CSV), "saved-version.csv");
  await s.edit(0, 1, 1, "77");
  fake.answers.push("Open Saved Version");
  await s.provider.openInDataWrangler(Uri.file(s.file));
  assert.equal(fs.readFileSync(s.file, "utf8"), CSV);
  assert.equal(s.doc.isDirty, true);
  assert.equal(openWith().length, 1);
  assert.ok(!fake.commands.some(([id]) => id === "workbench.action.files.save"));
});

test("unsaved edits: dismissing the question opens nothing", async () => {
  resetFake();
  fake.installed.add("ms-toolsai.datawrangler");
  const s = await open(Buffer.from(CSV), "dismiss.csv");
  await s.edit(0, 1, 1, "77");
  fake.answers.push(undefined);
  await s.provider.openInDataWrangler(Uri.file(s.file));
  assert.equal(openWith().length, 0);
});

test("package.json shows the button only for Data Wrangler's types, when it is installed and the setting is on", () => {
  const pkg = require("../package.json");
  const item = pkg.contributes.menus["editor/title"].find((m) => m.command === "sheetEditor.openInDataWrangler");
  assert.ok(item);
  for (const part of [
    "activeCustomEditorId == sheetEditor.grid",
    "sheetEditor.dataWranglerInstalled",
    "config.sheetEditor.dataWrangler.showButton",
  ]) {
    assert.ok(item.when.includes(part), part);
  }
  const re = new RegExp(item.when.match(/resourceExtname =~ \/(.+)\/i/)[1], "i");
  for (const ext of [".csv", ".tsv", ".xlsx", ".xls", ".XLSX"]) assert.ok(re.test(ext), ext);
  for (const ext of [".xlsm", ".ods", ".mat", ".xlsb"]) assert.ok(!re.test(ext), ext);
  const setting = pkg.contributes.configuration.properties["sheetEditor.dataWrangler.showButton"];
  assert.equal(setting.type, "boolean");
  assert.equal(setting.default, true);
});

test("an open looks at the disk once the sheet watches it: a version written between the open's read and the watch is loaded", async () => {
  resetFake();
  let first = true;
  fake.onRead = (bytes, u) => {
    if (!first) return;
    first = false;
    // Another program writes just after the open read the file, before the watcher is set.
    fs.writeFileSync(u.fsPath, "name,qty\nlater,9\n");
  };
  let s;
  try {
    s = await open(Buffer.from(CSV), "window.csv");
  } finally {
    fake.onRead = undefined;
  }
  await s.send({ type: "ready" });
  for (let t = Date.now(); s.doc.model.sheets[0].cells[1][0] !== "later" && Date.now() - t < 3000; ) await wait(20);
  assert.equal(s.doc.model.sheets[0].cells[1][0], "later", "no event came, and the sheet shows what is on disk");
  s.close();
});
