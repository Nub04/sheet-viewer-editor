"use strict";
// .ods, .xls and .xlsb files are written with SheetJS in a child process (src/sheet/writeProcess.ts,
// workbookWriter.ts): the same bytes as the writer in the host; a write that fails, for any reason,
// ends with one note, the file unchanged and the sheet still unsaved; the child's folder is removed
// in every case; a write that clearly would not fit is refused before a child starts.
const test = require("node:test");
const assert = require("node:assert/strict");
const fs = require("fs");
const path = require("path");
const XLSX = require("xlsx");
const h = require("./helpers/sheet-provider.js");

const wb = () => h.workbook;
const reader = require(
  path.join(__dirname, "..", "dist", "workbookReadThread.js"),
);

/** An .xlsx of `rows` rows: A, B, C numbers, D = A+B*C (stored), E a text. */
function bookBytes(rows) {
  const ws = {};
  for (let r = 1; r <= rows; r++) {
    ws[`A${r}`] = { t: "n", v: r };
    ws[`B${r}`] = { t: "n", v: (r * 7) % 101 };
    ws[`C${r}`] = { t: "n", v: r / 8 };
    ws[`D${r}`] = {
      t: "n",
      v: r + ((r * 7) % 101) * (r / 8),
      f: `A${r}+B${r}*C${r}`,
    };
    ws[`E${r}`] = { t: "s", v: `t${r % 13}` };
  }
  ws["!ref"] = `A1:E${rows}`;
  const book = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(book, ws, "S");
  XLSX.utils.book_append_sheet(
    book,
    XLSX.utils.aoa_to_sheet([["x", 1, true]]),
    "Second",
  );
  return new Uint8Array(XLSX.write(book, { type: "array", bookType: "xlsx" }));
}

/** The model of `rows` rows as a save to `type` sees it. */
function modelFor(rows, type) {
  const W = wb();
  const bytes = bookBytes(rows);
  return W.retarget(
    W.receivedModel(W.sentModel(reader.readWorkbook(bytes, "xlsx")), bytes),
    type,
  );
}

/** The folders a writer made in `dir`, once the writes have ended (their children exited, their folders removed). */
async function writerDirs(dir) {
  for (let i = 0; i < 1000 && wb().writeState().running; i++)
    await new Promise((r) => setTimeout(r, 10));
  assert.equal(wb().writeState().running, false);
  return fs
    .readdirSync(dir)
    .filter((n) => n.startsWith("sheet-editor-writer-"));
}

const tmpRoot = fs.mkdtempSync(path.join(h.tmp, "writes-"));
test.before(async () => {
  // A provider-free open makes the helper load the workbook module.
  const s = await h.open(bookBytes(3), "boot.xlsx");
  s.close();
  wb().setWriteHooks({ tmpdir: () => tmpRoot });
});
test.after(() => h.cleanup());

test("the child writes the same bytes as the host, for .ods, .xls and .xlsb, each time", async () => {
  for (const type of ["ods", "xls", "xlsb"]) {
    const model = modelFor(200, type);
    const inHost = wb().serializeModel(model);
    const job = wb().serializeModel(model, { writer: "child" });
    assert.equal(inHost.pending, undefined);
    assert.equal(job.bytes.length, 0);
    assert.equal(job.pending.bookType, type);
    const once = await wb().writeInChild(job.pending);
    const twice = await wb().writeInChild(
      wb().serializeModel(model, { writer: "child" }).pending,
    );
    assert.ok(
      Buffer.from(once).equals(Buffer.from(inHost.bytes)),
      `${type}: child and host differ`,
    );
    assert.ok(
      Buffer.from(twice).equals(Buffer.from(once)),
      `${type}: two runs differ`,
    );
    // The notes are the same too.
    assert.equal(job.warning, inHost.warning);
  }
  // Dates in a 1904 workbook, booleans, errors, empty rows and columns, text past the BMP, three sheets.
  const ws = XLSX.utils.aoa_to_sheet(
    [
      ["när", true, { t: "e", v: 7 }],
      [],
      [new Date(Date.UTC(2020, 1, 29)), "😀 x", -0.5, null, "=1"],
      [null, null, 1e300],
    ],
    { cellDates: true },
  );
  const mixed = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(mixed, ws, "Ä");
  XLSX.utils.book_append_sheet(mixed, XLSX.utils.aoa_to_sheet([]), "Empty");
  XLSX.utils.book_append_sheet(
    mixed,
    XLSX.utils.aoa_to_sheet([
      [1, 2],
      [3, "=A1+B2"],
    ]),
    "F",
  );
  mixed.Workbook = { WBProps: { date1904: true } };
  const mb = new Uint8Array(
    XLSX.write(mixed, { type: "array", bookType: "xlsx" }),
  );
  for (const type of ["ods", "xls", "xlsb"]) {
    const W = wb();
    const model = W.retarget(
      W.receivedModel(W.sentModel(reader.readWorkbook(mb, "xlsx")), mb),
      type,
    );
    const inHost = W.serializeModel(model).bytes;
    const pending = W.serializeModel(model, { writer: "child" }).pending;
    assert.equal(pending.date1904, true);
    const child = await W.writeInChild(pending);
    assert.ok(
      Buffer.from(child).equals(Buffer.from(inHost)),
      `mixed ${type}: child and host differ`,
    );
  }
  // .xlsx, .csv and .tsv stay in the host.
  for (const type of ["xlsx", "csv"])
    assert.equal(
      wb().serializeModel(modelFor(5, type), { writer: "child" }).pending,
      undefined,
    );
  assert.deepEqual(await writerDirs(tmpRoot), []);
});

test("a write that runs out of its heap, takes too long, is killed or answers garbage ends with the note, and leaves no folder", async () => {
  const job = () =>
    wb().serializeModel(modelFor(3000, "xls"), { writer: "child" }).pending;
  const note =
    /^Sheet Editor could not write this file: \.xls needs more memory than this save may use at this size \(.+\)\. The file was not changed\. Save as \.xlsx or \.csv instead\.$/;
  // Memory far too little for it: the child ends itself past its limit, which counts buffers
  // outside the heap, where the .xls writer keeps most of what it builds.
  await assert.rejects(
    wb().writeInChild(job(), { memoryMb: 120, noEstimate: true }),
    (e) =>
      e.reason === "heap" &&
      note.test(e.message) &&
      /it needed more than 120 MB/.test(e.message),
  );
  assert.deepEqual(await writerDirs(tmpRoot), []);
  // A heap far too small for the thread that writes (an .ods writer keeps its text in the heap).
  const ods = wb().serializeModel(modelFor(12000, "ods"), {
    writer: "child",
  }).pending;
  await assert.rejects(
    wb().writeInChild(ods, { heapMb: 8, noEstimate: true }),
    (e) => e.reason === "heap" && /\.ods needs more memory/.test(e.message),
  );
  assert.deepEqual(await writerDirs(tmpRoot), []);
  // A time limit it cannot meet.
  await assert.rejects(
    wb().writeInChild(job(), { timeoutMs: 1 }),
    (e) => e.reason === "time" && note.test(e.message),
  );
  assert.deepEqual(await writerDirs(tmpRoot), []);
  // Killed from outside while it writes.
  const killed = wb().writeInChild(job());
  for (let i = 0; i < 200 && !wb().writeState().pid; i++)
    await new Promise((r) => setTimeout(r, 5));
  process.kill(wb().writeState().pid, "SIGKILL");
  await assert.rejects(
    killed,
    (e) => e.reason === "stopped" && note.test(e.message),
  );
  assert.deepEqual(await writerDirs(tmpRoot), []);
  // A writer that answers with bytes that are not such a file, and one that answers too much.
  const fake = path.join(tmpRoot, "fake-writer.js");
  fs.writeFileSync(
    fake,
    'process.once("message", () => { process.send({ replyBytes: 4 }); process.send({ part: new Uint8Array([1, 2, 3, 4]) }); }); process.on("disconnect", () => process.exit(0));',
  );
  await assert.rejects(
    wb().writeInChild(job(), { writerFile: fake }),
    (e) => e.reason === "answer" && note.test(e.message),
  );
  fs.writeFileSync(
    fake,
    'process.once("message", () => process.send({ replyBytes: 2 ** 40 })); process.on("disconnect", () => process.exit(0));',
  );
  await assert.rejects(
    wb().writeInChild(job(), { writerFile: fake }),
    (e) => e.reason === "answer" && /more than the reply limit/.test(e.message),
  );
  fs.rmSync(fake);
  assert.deepEqual(await writerDirs(tmpRoot), []);
  assert.equal(wb().writeState().running, false);
});

test("the writer refuses parts the host does not send", () => {
  // The checks run in the child; here through the module the host has.
  const check = wb().writeMessageError;
  const state = () => ({
    sheets: 0,
    rows: 0,
    sheetRows: 0,
    cells: 0,
    ended: false,
  });
  const s = state();
  assert.match(
    check({ rows: { at: 0, data: [[{ t: "n", v: 1 }]] } }, s),
    /before the job/,
  );
  assert.equal(
    check(
      {
        job: {
          bookType: "xls",
          sheets: 1,
          cells: 1,
          date1904: false,
          heapMb: 64,
          memoryMb: 256,
          deadlineMs: 1000,
        },
      },
      s,
    ),
    undefined,
  );
  assert.match(
    check(
      {
        job: {
          bookType: "xls",
          sheets: 1,
          cells: 1,
          date1904: false,
          heapMb: 64,
          memoryMb: 256,
          deadlineMs: 1000,
        },
      },
      s,
    ),
    /twice/,
  );
  assert.equal(
    check({ sheet: { name: "S", ref: "A1", rows: 1 } }, s),
    undefined,
  );
  assert.match(
    check(
      { rows: { at: 0, data: [[{ t: "n", v: 1, l: { Target: "x" } }]] } },
      s,
    ),
    /field/,
  );
  assert.match(
    check(
      {
        rows: {
          at: 0,
          data: [
            [
              { t: "n", v: 1 },
              { t: "n", v: 2 },
            ],
          ],
        },
      },
      s,
    ),
    /more cells/,
  );
  assert.equal(
    check({ rows: { at: 0, data: [[{ t: "n", v: 1 }]] } }, s),
    undefined,
  );
  assert.equal(check({ end: true }, s), undefined);
  assert.match(check({ end: true }, s), /after the end/);
  const t = state();
  assert.match(
    check(
      {
        job: {
          bookType: "xlsx",
          sheets: 1,
          cells: 1,
          date1904: false,
          heapMb: 64,
          memoryMb: 256,
          deadlineMs: 1,
        },
      },
      t,
    ),
    /not one/,
  );
  assert.match(
    check(
      {
        job: {
          bookType: "ods",
          sheets: 1,
          cells: 1,
          date1904: false,
          heapMb: 64,
          memoryMb: 256,
          deadlineMs: 1,
        },
        end: true,
      },
      t,
    ),
    /more than one/,
  );
});

test("the estimate: a write that clearly would not fit is refused before a child starts", async () => {
  const W = wb();
  // Measured MB for each cell with a value and each empty cell of a range, and the base (see limits.ts).
  assert.equal(W.writeEstimateMb("ods", 0, 0), W.writeEstimateMb("xls", 0, 0));
  assert.ok(
    W.writeEstimateMb("xlsb", 40_000, 40_000) >
      W.writeEstimateMb("xls", 40_000, 40_000) &&
      W.writeEstimateMb("xls", 40_000, 40_000) >
        W.writeEstimateMb("ods", 40_000, 40_000),
  );
  // An empty cell of a range costs far less than one with a value.
  for (const t of ["ods", "xls", "xlsb"])
    assert.ok(
      W.writeEstimateMb(t, 1000, 400_000) <
        W.writeEstimateMb(t, 400_000, 400_000) / 4,
    );
  assert.equal(W.writeTimeMs(0) < W.writeTimeMs(100_000), true);
  // 25,000 rows of four numbers of .xlsb: 100,000 cells with a value, far over.
  const data = Array.from({ length: 25_000 }, (_, r) =>
    [1, 2, 3, 4].map((v) => ({ t: "n", v: r + v })),
  );
  const job = {
    bookType: "xlsb",
    sheets: [{ name: "S", sheet: { "!ref": "A1:D25000", "!data": data } }],
    date1904: false,
  };
  assert.deepEqual(W.jobCells(job), { range: 100_000, filled: 100_000 });
  const before = W.writeState();
  await assert.rejects(
    W.writeInChild(job),
    (e) =>
      e.reason === "estimate" &&
      /its 100,000 cells with a value \(of 100,000 in its ranges\) would need about [\d,]+ MB, more than the 800 MB a save may use/.test(
        e.message,
      ),
  );
  assert.deepEqual(W.writeState(), before);
});

test("a sparse wide sheet that fits is saved in each format, not refused for the size of its range", async () => {
  // 2,000 numbers in A and one text at row 1, column 200: 400,000 cells in the range, 2,001 with a value.
  const sparse = { A1: { t: "n", v: 1 }, GR1: { t: "s", v: "far" } };
  for (let r = 2; r <= 2000; r++) sparse[`A${r}`] = { t: "n", v: r };
  sparse["!ref"] = "A1:GR2000";
  // 10,000 rows of one number and one text in column AA: 270,000 cells in the range.
  const wide = { AA1: { t: "s", v: "x" } };
  for (let r = 1; r <= 10_000; r++) wide[`A${r}`] = { t: "n", v: r };
  wide["!ref"] = "A1:AA10000";
  const cases = [
    [sparse, ["ods", "xls", "xlsb"]],
    [wide, ["xls", "xlsb"]],
  ];
  for (const [ws, types] of cases) {
    const book = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(book, ws, "S");
    const bytes = new Uint8Array(
      XLSX.write(book, { type: "array", bookType: "xlsx" }),
    );
    for (const type of types) {
      const W = wb();
      const model = W.retarget(
        W.receivedModel(W.sentModel(reader.readWorkbook(bytes, "xlsx")), bytes),
        type,
      );
      const out = await W.writeInChild(
        W.serializeModel(model, { writer: "child" }).pending,
      );
      const back = XLSX.read(out, { type: "array", dense: true });
      assert.equal(back.Sheets.S["!data"][0][0].v, 1, type);
    }
  }
  assert.deepEqual(await writerDirs(tmpRoot), []);
});

test("Save As .xls that fails: the note, the target unchanged, the sheet still unsaved and backed up; a second save or closing ends a running write", async () => {
  h.resetFake();
  const s = await h.open(bookBytes(3000), "fails.xlsx");
  await s.edit(0, 0, 0, "7");
  const target = path.join(h.tmp, "fails-target.xls");
  fs.writeFileSync(target, "before");
  const saveTo = (file) =>
    s.provider.saveCustomDocumentAs(s.doc, h.Uri.file(file));
  wb().setWriteDefaults({ memoryMb: 120, noEstimate: true });
  try {
    await assert.rejects(saveTo(target), (e) =>
      /^Sheet Editor could not write this file: \.xls needs more memory than this save may use at this size \(.*\)\. The file was not changed\. Save as \.xlsx or \.csv instead\.$/.test(
        e.message,
      ),
    );
  } finally {
    wb().setWriteDefaults({});
  }
  assert.equal(fs.readFileSync(target, "utf8"), "before");
  assert.equal(s.doc.isDirty, true);
  const destination = h.Uri.file(path.join(h.tmp, "fails-backup"));
  await s.provider.backupCustomDocument(s.doc, { destination });
  assert.ok(fs.existsSync(destination.fsPath));
  // A second save ends the first.
  const first = saveTo(path.join(h.tmp, "first.xls"));
  for (let i = 0; i < 400 && !wb().writeState().pid; i++)
    await new Promise((r) => setTimeout(r, 5));
  const firstPid = wb().writeState().pid;
  const second = saveTo(path.join(h.tmp, "second.xls"));
  await assert.rejects(first, /Save cancelled/);
  await second;
  assert.ok(!fs.existsSync(path.join(h.tmp, "first.xls")));
  assert.ok(fs.statSync(path.join(h.tmp, "second.xls")).size > 0);
  assert.throws(() => process.kill(firstPid, 0));
  // Closing the document while its write runs ends it.
  await s.edit(0, 0, 0, "8");
  const saving = saveTo(path.join(h.tmp, "closed.xls"));
  for (let i = 0; i < 400 && !wb().writeState().pid; i++)
    await new Promise((r) => setTimeout(r, 5));
  const pid = wb().writeState().pid;
  s.close();
  s.doc.dispose();
  await assert.rejects(saving, /Save cancelled/);
  for (let i = 0; i < 400 && wb().writeState().running; i++)
    await new Promise((r) => setTimeout(r, 10));
  assert.equal(wb().writeState().running, false);
  assert.throws(() => process.kill(pid, 0));
  assert.ok(!fs.existsSync(path.join(h.tmp, "closed.xls")));
  // And a save that works writes the child's bytes.
  const s2 = await h.open(bookBytes(50), "works.xlsx");
  await s2.edit(0, 0, 0, "7");
  const written = await s2.saveAs("works.ods");
  const back = XLSX.read(written, { type: "array" });
  assert.equal(back.Sheets.S.A1.v, 7);
  assert.deepEqual(await writerDirs(tmpRoot), []);
});

test("the host's memory stays flat while the child writes", async () => {
  const model = modelFor(3000, "xls");
  const peak = async (work) => {
    if (global.gc) global.gc();
    const base = process.memoryUsage().rss;
    let most = base;
    const t = setInterval(
      () => (most = Math.max(most, process.memoryUsage().rss)),
      5,
    );
    try {
      await work();
    } finally {
      clearInterval(t);
    }
    most = Math.max(most, process.memoryUsage().rss);
    return (most - base) / 1048576;
  };
  const child = await peak(() =>
    wb().writeInChild(wb().serializeModel(model, { writer: "child" }).pending, {
      noEstimate: true,
    }),
  );
  const host = await peak(async () => wb().serializeModel(model));
  assert.ok(
    child < host / 3,
    `the host grew ${child.toFixed(0)} MB with the child, ${host.toFixed(0)} MB writing itself`,
  );
});

test("the first write in a folder removes empty writer folders left by an extension host that ended over an hour ago, and no others", async () => {
  const dir = fs.mkdtempSync(path.join(h.tmp, "stale-"));
  // A process id that has ended.
  const gone = require("child_process").spawnSync(process.execPath, [
    "-e",
    "",
  ]).pid;
  const hourAgo = (Date.now() - 2 * 3600 * 1000) / 1000;
  const make = (name, { old = true, file = false } = {}) => {
    const p = path.join(dir, name);
    fs.mkdirSync(p);
    if (file) fs.writeFileSync(path.join(p, "x"), "x");
    if (old) fs.utimesSync(p, hourAgo, hourAgo);
    return name;
  };
  const stale = make(`sheet-editor-writer-${gone}-aaaaaa`);
  const live = make(`sheet-editor-writer-${process.pid}-bbbbbb`); // this host: still running
  const recent = make(`sheet-editor-writer-${gone}-cccccc`, { old: false });
  const full = make(`sheet-editor-writer-${gone}-dddddd`, { file: true });
  const other = make("sheet-editor-writer-notapid");
  const before = wb().setWriteHooks({ tmpdir: () => dir });
  try {
    const writing = wb().writeInChild(
      wb().serializeModel(modelFor(5, "ods"), { writer: "child" }).pending,
    );
    let made;
    for (let i = 0; i < 1000 && !made; i++) {
      made = wb().writeState().dir;
      if (!made) await new Promise((r) => setTimeout(r, 2));
    }
    // The folder a write makes names this extension host.
    assert.match(
      path.basename(made),
      new RegExp(`^sheet-editor-writer-${process.pid}-`),
    );
    assert.ok((await writing).length > 0);
    for (let i = 0; i < 1000 && wb().writeState().running; i++)
      await new Promise((r) => setTimeout(r, 10));
  } finally {
    wb().setWriteHooks(before);
  }
  assert.deepEqual(
    fs.readdirSync(dir).sort(),
    [live, recent, full, other].sort(),
  );
  assert.ok(!fs.existsSync(path.join(dir, stale)));
});
