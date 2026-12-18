// A file the sheet editor does not read (refused at a limit, unreadable, or its read cancelled
// with Cancel in its notification) opens as an editor that says why in place of the grid,
// once, with a button that reads it again. VS Code shows its own error page for an open that
// fails, with the reason only in its log; so the open does not fail. Nothing in that editor
// can be edited or saved over the file, and nothing reads the file again by itself.
const { test } = require("node:test");
const assert = require("node:assert/strict");
const fs = require("fs");
const path = require("path");
const fx = require("./xlsx-fixtures.js");
const sp = require("./helpers/sheet-provider.js");

test.after(sp.cleanup);
const wait = (ms) => new Promise((r) => setTimeout(r, ms));
const MB = 1024 * 1024;

/** Runs `fn` with the editor's reader replaced by a script whose job handler is `body`. */
async function withReader(body, fn) {
  const reader = path.join(sp.tmp, "workbookReader.js");
  const real = fs.readFileSync(reader);
  fs.writeFileSync(
    reader,
    `const { serialize } = require("v8");\nconst send = (o) => { const reply = serialize(o); process.send({ replyBytes: reply.length }); process.send({ part: reply }); };\nprocess.once("message", () => { ${body} });`,
  );
  try {
    return await fn();
  } finally {
    fs.writeFileSync(reader, real);
  }
}

/** Waits until no read runs or waits. */
async function readsDone() {
  for (let t = Date.now(); (sp.workbook.readState().running || sp.workbook.readState().waiting) && Date.now() - t < 10000; ) await wait(10);
}

/** Counts the reads that start from now on; the returned function stops counting and gives the count. */
function countReads() {
  const cp = require("child_process");
  const fork = cp.fork;
  let n = 0;
  cp.fork = (...args) => (n++, fork(...args));
  return () => ((cp.fork = fork), n);
}

/**
 * Checks the document `s` that was not read: the editor area says `reason` once and offers to
 * read again; no notification; edits are ignored; a save writes nothing; Save As, a backup and
 * a change on disk read or write nothing.
 */
async function assertUnread(s, reason) {
  const before = fs.readFileSync(s.file);
  await s.send({ type: "ready" });
  assert.deepEqual(s.posts, [{ type: "unshown", message: s.doc.unread.message, readAgain: true }]);
  assert.match(s.doc.unread.message, reason);
  assert.deepEqual([...sp.fake.warnings.map((w) => w.message), ...sp.fake.infos], [], "said once, in the editor area");
  await s.edit(0, 0, 0, "x");
  await s.send({ type: "structural", sheet: 0, op: "addRow" });
  assert.equal(s.edits.length, 0, "nothing to edit");
  assert.equal(s.doc.isDirty, false);
  await s.provider.saveCustomDocument(s.doc);
  assert.deepEqual(fs.readFileSync(s.file), before, "a save writes nothing");
  const other = path.join(path.dirname(s.file), `copy-${path.basename(s.file)}`);
  await assert.rejects(s.provider.saveCustomDocumentAs(s.doc, sp.Uri.file(other)), /was not read, so there is nothing to save/);
  assert.equal(fs.existsSync(other), false);
  await assert.rejects(s.provider.backupCustomDocument(s.doc, { destination: sp.Uri.file(other + ".bak") }), /nothing to back up/);
  // A change on disk reads nothing: only Read Again does.
  await readsDone();
  const reads = countReads();
  fs.writeFileSync(s.file, fx.buildWorkbook());
  const w = sp.fake.watchers.find((x) => x.folder === path.dirname(s.file) && !x.disposed);
  w.change.fire(sp.Uri.file(s.file));
  await wait(1000);
  assert.equal(reads(), 0, "no read starts by itself");
  assert.equal(s.posts.length, 1);
}

test("a file refused at a limit, or that cannot be read, opens as an editor that says why, once, and reads it again only on Read Again", async (t) => {
  const machine = (availableMb) => ({ memory: () => ({ totalMb: 16384, availableMb }) });
  const defaults = {
    heapMb: undefined,
    timeoutMs: 120_000,
    replyMb: 256,
    memory: () => ({ totalMb: sp.workbook.totalMb(), availableMb: sp.workbook.availableMb() }),
  };
  const cases = [
    ["heap", 'process.send({ limit: "heap" });', machine(16000), /^Sheet Editor cannot open "[^"]*heap\.xlsx": it is too large or too complex to read here \(reading it needed more than [0-9,]+ MB of memory\)\. The file is unchanged\.$/],
    ["heap, little memory free", 'process.send({ limit: "heap" });', machine(1800), /^Sheet Editor cannot open "[^"]*heap, little memory free\.xlsx": reading it needs more memory than is free right now\./],
    ["time", "setInterval(() => {}, 1000);", { timeoutMs: 1000 }, /^Sheet Editor cannot open "[^"]*time\.xlsx": it is too large or too complex to read here \(reading it took longer than 1 second\)\. The file is unchanged\.$/],
    ["reply", "send({ replyOver: true });", {}, /^Sheet Editor cannot open "[^"]*reply\.xlsx": it is too large or too complex to read here \(its cells and formulas come to more than 256 MB\)\. The file is unchanged\.$/],
    ["unreadable", 'send({ error: "Unsupported file" });', {}, /^Sheet Editor could not read "[^"]*unreadable\.xlsx": Unsupported file$/],
  ];
  for (const [what, body, limits, reason] of cases) {
    await t.test(what, async () => {
      sp.resetFake();
      await readsDone();
      const s = await withReader(body, async () => {
        sp.workbook.setReadLimits(limits);
        try {
          return await sp.open(fx.buildWorkbook(), `${what}.xlsx`, { unread: true });
        } finally {
          sp.workbook.setReadLimits(defaults);
        }
      });
      assert.ok(s.doc.unread, "the open does not fail");
      assert.equal(s.doc.unread.cancelled, false);
      await assertUnread(s, reason);
      // Read Again, with the reader as it is: the file opens, and the grid replaces the reason.
      await s.send({ type: "readAgain" });
      for (let t0 = Date.now(); s.doc.unread && Date.now() - t0 < 10000; ) await wait(20);
      assert.equal(s.doc.unread, undefined);
      assert.equal(s.posts.at(-1).type, "init");
      await s.edit(0, 0, 0, "now");
      assert.equal(s.doc.model.sheets[0].cells[0][0], "now");
      s.close();
      await readsDone();
    });
  }
});

test("a reader's refusal names the file as it is, even when the name holds $& or another replacement pattern", async () => {
  sp.resetFake();
  await readsDone();
  const name = "a$&b$`c$'d$1.xlsx";
  const s = await withReader('send({ error: "Sheet Editor cannot open this workbook: a test refusal." });', () => sp.open(fx.buildWorkbook(), name, { unread: true }));
  const shown = s.doc.unread.message;
  assert.ok(shown.startsWith('Sheet Editor cannot open "') && shown.endsWith(`${name}": a test refusal.`), shown);
  s.close();
  await readsDone();
});

test("a workbook of more than 65,535 sheets opens as an editor that says so", async () => {
  sp.resetFake();
  const XLSX = require("xlsx");
  const { zipSync, unzipSync, strToU8, strFromU8 } = require("fflate");
  const book = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(book, XLSX.utils.aoa_to_sheet([["a"]]), "S");
  const files = unzipSync(new Uint8Array(XLSX.write(book, { type: "array", bookType: "ods" })));
  const content = strFromU8(files["content.xml"]);
  const table = content.match(/<table:table [\s\S]*?<\/table:table>/)[0];
  files["content.xml"] = strToU8(content.replace(table, Array.from({ length: 65_536 }, (_, i) => table.replace(/table:name="[^"]*"/, `table:name="S${i}"`)).join("")));
  const s = await sp.open(zipSync(files), "sheets.ods", { unread: true });
  await assertUnread(s, /^Sheet Editor cannot open "(?:[a-z0-9]+-)?sheets\.ods": it has 65,536 sheets, more than the 65,535 it opens\. The file is unchanged\.$/);
  s.close();
});

test("Cancel in the reading notification opens a calm editor that says the read was cancelled, and reads again on Read Again", async () => {
  sp.resetFake();
  await readsDone();
  const file = path.join(sp.tmp, "cancelled.xlsx");
  fs.writeFileSync(file, fx.buildWorkbook());
  const provider = new (require(path.join(sp.tmp, "provider.js")).SheetEditorProvider)({ extensionUri: sp.Uri.file(path.join(__dirname, "..")) });
  const doc = await withReader("setInterval(() => {}, 1000);", async () => {
    const opening = provider.openCustomDocument(sp.Uri.file(file), {});
    for (let t = Date.now(); sp.fake.progress.length === 0 && Date.now() - t < 5000; ) await wait(20);
    assert.equal(sp.fake.progress.length, 1, "the notification after 2 s");
    sp.fake.progress[0].cancel();
    return opening;
  });
  assert.deepEqual(doc.unread, { message: 'Reading "cancelled.xlsx" was cancelled. The file is unchanged.', cancelled: true });
  await readsDone();
  // As the editor shows it: the same checks as a refused file.
  const posts = [];
  const onMessage = new (require("events").EventEmitter)();
  const panel = {
    webview: { options: {}, html: "", cspSource: "", asWebviewUri: (u) => u, postMessage: (m) => (posts.push(m), Promise.resolve(true)), onDidReceiveMessage: (f) => (onMessage.on("m", f), { dispose() {} }) },
    active: true,
    reveal() {},
    onDidChangeViewState: () => ({ dispose() {} }),
    onDidDispose: () => ({ dispose() {} }),
  };
  await provider.resolveCustomEditor(doc, panel);
  onMessage.emit("m", { type: "ready" });
  assert.deepEqual(posts, [{ type: "unshown", message: 'Reading "cancelled.xlsx" was cancelled. The file is unchanged.', readAgain: true }]);
  assert.deepEqual(sp.fake.warnings, [], "a cancelled read is not an error");
  onMessage.emit("m", { type: "editCell", sheet: 0, row: 0, col: 0, value: "x" });
  assert.equal(doc.isDirty, false);
  onMessage.emit("m", { type: "readAgain" });
  for (let t = Date.now(); doc.unread && Date.now() - t < 10000; ) await wait(20);
  assert.equal(doc.unread, undefined);
  assert.equal(posts.at(-1).type, "init");
  doc.dispose();
  await readsDone();
});

test("a file that is there but cannot be read opens as an editor that says why, and Read Again reads it", async () => {
  sp.resetFake();
  await readsDone();
  sp.fake.onRead = () => {
    throw Object.assign(new Error("EACCES: permission denied"), { code: "NoPermissions" });
  };
  let s;
  try {
    s = await sp.open(fx.buildWorkbook(), "denied.xlsx", { unread: true });
  } finally {
    sp.fake.onRead = undefined;
  }
  assert.deepEqual(s.doc.unread, { message: `Sheet Editor could not read "${path.basename(s.file)}": EACCES: permission denied`, cancelled: false });
  await assertUnread(s, /could not read/);
  await s.send({ type: "readAgain" });
  for (let t = Date.now(); s.doc.unread && Date.now() - t < 10000; ) await wait(20);
  assert.equal(s.posts.at(-1).type, "init");
  s.close();
  await readsDone();
});

test("a backup that is not read still fails its open, so VS Code keeps the backup", async () => {
  sp.resetFake();
  await readsDone();
  const file = path.join(sp.tmp, "restored-refused.xlsx");
  const backup = path.join(sp.tmp, "restored-refused.backup");
  fs.writeFileSync(file, fx.buildWorkbook());
  fs.writeFileSync(backup, fx.buildWorkbook());
  const provider = new (require(path.join(sp.tmp, "provider.js")).SheetEditorProvider)({ extensionUri: sp.Uri.file(path.join(__dirname, "..")) });
  await withReader('process.send({ limit: "heap" });', () =>
    assert.rejects(provider.openCustomDocument(sp.Uri.file(file), { backupId: "file://" + backup }), { name: "ReadRefused" }),
  );
  await readsDone();
});

test("a restored backup whose read is cancelled in its notification is a cancelled open, as before, not an error", async () => {
  sp.resetFake();
  await readsDone();
  const file = path.join(sp.tmp, "restored-cancelled.xlsx");
  const backup = path.join(sp.tmp, "restored-cancelled.backup");
  fs.writeFileSync(file, fx.buildWorkbook());
  fs.writeFileSync(backup, fx.buildWorkbook());
  const provider = new (require(path.join(sp.tmp, "provider.js")).SheetEditorProvider)({ extensionUri: sp.Uri.file(path.join(__dirname, "..")) });
  await withReader("setInterval(() => {}, 1000);", async () => {
    const opening = provider.openCustomDocument(sp.Uri.file(file), { backupId: "file://" + backup });
    for (let t = Date.now(); sp.fake.progress.length === 0 && Date.now() - t < 5000; ) await wait(20);
    sp.fake.progress[0].cancel();
    await assert.rejects(opening, sp.CancellationError);
  });
  await readsDone();
});

test("Read Again looks at the disk once it has read the file: a version written meanwhile is loaded", async () => {
  sp.resetFake();
  await readsDone();
  const { setPostLimit } = require(path.join(sp.tmp, "provider.js"));
  // Not read: its grid is past a bound of 10 characters.
  setPostLimit(10);
  let s;
  try {
    s = await sp.open(Buffer.from("v0\n"), "again.csv", { unread: true });
  } finally {
    setPostLimit();
  }
  await s.send({ type: "ready" });
  assert.ok(s.doc.unread);
  // Another program writes v1 just after Read Again has read v0, with its change event, which
  // the sheet takes (after the watcher's settling time) while Read Again still reads.
  sp.fake.readDelay = 1000;
  let first = true;
  sp.fake.onRead = (bytes, u) => {
    if (!first || u.fsPath !== s.file) return;
    first = false;
    fs.writeFileSync(s.file, "v1\n");
    sp.fake.watchers.find((x) => x.folder === path.dirname(s.file) && !x.disposed).change.fire(sp.Uri.file(s.file));
  };
  try {
    await s.send({ type: "readAgain" });
    for (let t = Date.now(); s.doc.model.sheets[0].cells[0][0] !== "v1" && Date.now() - t < 5000; ) await wait(20);
  } finally {
    sp.fake.onRead = undefined;
    sp.fake.readDelay = 0;
  }
  assert.equal(s.doc.unread, undefined);
  assert.equal(s.doc.model.sheets[0].cells[0][0], "v1", "the sheet shows what is on disk");
  assert.equal(s.posts.at(-1).type, "init");
  s.close();
});

// A file name that holds a direction override and a Markdown link (and, where the file system
// allows it, a line break): every notification shows it cleaned (src/shown.ts).
const HOSTILE = process.platform === "win32" ? "bidi‮txt.[click](https example).xlsx" : "bidi‮txt\nline.[click](command:workbench.action.quit).xlsx";

/** Checks that `message` shows outside text cleaned: no control, format or lone surrogate character, nothing that forms a link. */
function assertClean(message) {
  assert.doesNotMatch(message, /[\p{Cc}\p{Cf}\p{Cs}\u2028\u2029]/u, "no control, direction or broken characters");
  assert.doesNotMatch(message, /\[|\]/, "nothing that forms a link");
  assert.match(message, /bidi\?txt/);
}

test("a restored sheet whose read is refused fails its open with the file's name cleaned", async () => {
  sp.resetFake();
  await readsDone();
  const dir = fs.mkdtempSync(path.join(sp.tmp, "hostile-open-"));
  const file = path.join(dir, HOSTILE);
  fs.writeFileSync(file, fx.buildWorkbook());
  const backup = path.join(dir, "restored.backup");
  fs.writeFileSync(backup, fx.buildWorkbook());
  let error;
  await withReader('send({ error: "Sheet Editor cannot open this workbook: a test refusal." });', () =>
    sp.open(undefined, HOSTILE, { file, backupId: "file://" + backup }).then(
      (s) => s.close(),
      (err) => (error = err),
    ),
  );
  assert.ok(error, "the open fails");
  assertClean(error.message);
  assert.match(error.message, /^Sheet Editor cannot open "bidi\?txt.*\.xlsx": a test refusal\.$/);
  await readsDone();
});

test("a reload refused at a limit shows the file's name cleaned in its message", async () => {
  sp.resetFake();
  await readsDone();
  const dir = fs.mkdtempSync(path.join(sp.tmp, "hostile-reload-"));
  const file = path.join(dir, HOSTILE);
  fs.writeFileSync(file, fx.buildWorkbook());
  const s = await sp.open(undefined, HOSTILE, { file });
  const watcher = sp.fake.watchers.find((w) => w.folder === dir && !w.disposed);
  // Memory pinned, so the heap limit is the full one and the refusal is not the "little memory free" one.
  sp.workbook.setReadLimits({ memory: () => ({ totalMb: 16384 }) });
  try {
    await withReader('process.send({ limit: "heap" });', async () => {
      fs.writeFileSync(file, fx.buildWorkbook({ table: true }));
      watcher.change.fire(sp.Uri.file(file));
      for (let t = Date.now(); !sp.fake.warnings.some((w) => !w.modal) && Date.now() - t < 10000; ) await wait(20);
    });
  } finally {
    sp.workbook.setReadLimits({ memory: () => ({ totalMb: sp.workbook.totalMb(), availableMb: sp.workbook.availableMb() }) });
  }
  const told = sp.fake.warnings.filter((w) => !w.modal).map((w) => w.message);
  assert.equal(told.length, 1, JSON.stringify(told));
  assertClean(told[0]);
  assert.match(told[0], /^"bidi\?txt.*\.xlsx" changed on disk, and Sheet Editor did not load the new version: it is too large or too complex to read here/);
  s.close();
  await readsDone();
});
