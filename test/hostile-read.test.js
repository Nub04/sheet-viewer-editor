// Fix round 2, item A: SheetJS reads in a child process with a heap limit and a time limit
// (src/sheet/readProcess.ts). Round 1 counted shared formula text before the read; the review
// got past that count four ways, held the process for 172 s with an 8 KB file, and reached
// the same growth through .xls and .xlsb, which had no count. Every workbook here is built in
// the test (test/helpers/hostile-books.js). The first tests open the file through the editor
// in a new process with small limits, as the extension host would, and measure that process:
// the file is refused with the plain message, within the time limit, while the host's timers
// keep running and the host itself does not grow. The others follow the child's life. Memory
// is measured the same way on every system (test/helpers/memory-watch.js).
const { test } = require("node:test");
const assert = require("node:assert/strict");
const fs = require("fs");
const os = require("os");
const path = require("path");
const { execFile, fork, spawn } = require("child_process");
const books = require("./helpers/hostile-books");

const repo = path.join(__dirname, "..");
const childTmp = fs.mkdtempSync(path.join(os.tmpdir(), "sve-hostile-read-"));
process.on("exit", () => fs.rmSync(childTmp, { recursive: true, force: true }));

/** The limits the refusal tests read with: far below the real ones, so they are reached quickly. */
const LIMITS = { heapMb: 256, timeoutMs: 8000 };
const refused = (name) =>
  new RegExp(
    // The editor's test helper puts a random prefix on the file name.
    `^Sheet Editor cannot open "(?:[a-z0-9]+-)?${name.replace(".", "\\.")}": it is too large or too complex to read here \\(reading it (needed more than 256 MB of memory|took longer than 8 seconds)\\)\\. The file is unchanged\\.$`,
  );

/**
 * Opens `bytes` as `name` through the editor (test/helpers/sheet-provider.js) in a new Node
 * process that reads with LIMITS, and gives what happened: the error, or that it opened; how
 * long the open took; the longest gap between two runs of a 10 ms timer of that process
 * meanwhile; how far its heap grew; how far its peak memory rose (`how` says how that was
 * measured); and, for a file that opened, what the open document holds once its reader has
 * exited: `heldMb`, its heap and the memory outside the heap (external, which counts the
 * ArrayBuffers, also given apart). `atOpen` is the same just after the open, with the reads'
 * state then, for messages. A process still busy after `wait` ms is ended, and says so.
 */
function openFresh(bytes, name, wait = 60000, limits = LIMITS) {
  const input = path.join(childTmp, `input-${process.hrtime.bigint()}`);
  fs.writeFileSync(input, bytes);
  const script = `
const fs = require("fs");
const sp = require(${JSON.stringify(path.join(__dirname, "helpers", "sheet-provider.js"))});
const { watchMemory } = require(${JSON.stringify(path.join(__dirname, "helpers", "memory-watch.js"))});
if (sp.workbook.setReadLimits) sp.workbook.setReadLimits(${JSON.stringify(limits)});
const bytes = new Uint8Array(fs.readFileSync(${JSON.stringify(input)}));
const MB = 1048576;
// V8 counts memory outside the heap as it frees it, over a few collections: so several, apart.
const settle = async () => {
  for (let i = 0; i < 4; i++) {
    global.gc();
    await new Promise((r) => setTimeout(r, 50));
  }
};
(async () => {
  global.gc();
  const memory = await watchMemory();
  const m0 = process.memoryUsage();
  let last = performance.now();
  let gapMs = 0;
  const timer = setInterval(() => {
    const now = performance.now();
    gapMs = Math.max(gapMs, now - last);
    last = now;
  }, 10);
  const t0 = Date.now();
  let error;
  let opened = false;
  let held, atOpen;
  try {
    const s = await sp.open(bytes, ${JSON.stringify(name)});
    // The answer is taken in and the model built in steps that may end just before this one.
    gapMs = Math.max(gapMs, performance.now() - last);
    opened = true;
    const heldNow = () => {
      const m = process.memoryUsage();
      return { heapMb: (m.heapUsed - m0.heapUsed) / MB, externalMb: (m.external - m0.external) / MB, arrayBuffersMb: (m.arrayBuffers - m0.arrayBuffers) / MB };
    };
    await settle();
    atOpen = { ...heldNow(), reads: sp.workbook.readState() };
    for (let i = 0; i < 500 && (sp.workbook.readState().running || sp.workbook.readState().waiting); i++) await new Promise((r) => setTimeout(r, 10));
    await settle();
    held = { ...heldNow(), reads: sp.workbook.readState() };
    s.close();
    s.doc.dispose();
  } catch (e) {
    gapMs = Math.max(gapMs, performance.now() - last);
    error = e instanceof Error ? e.message : String(e);
  }
  const ms = Date.now() - t0;
  clearInterval(timer);
  const peakGrewMb = memory.peakGrewMb();
  await settle();
  const heapGrewMb = (process.memoryUsage().heapUsed - m0.heapUsed) / MB;
  const heldMb = held && held.heapMb + held.externalMb;
  process.stdout.write(JSON.stringify({ error, opened, ms, gapMs, heapGrewMb, peakGrewMb, heldMb, held, atOpen, how: memory.how }));
  await memory.stop();
  await sp.cleanup();
  process.exit(0);
})();`;
  return new Promise((resolve) => {
    execFile(process.execPath, ["--expose-gc", "-e", script], { cwd: repo, encoding: "utf8", timeout: wait, maxBuffer: 1 << 20 }, (err, stdout) => {
      fs.rmSync(input, { force: true });
      if (err && !stdout) resolve({ ended: err.killed ? `still busy after ${wait} ms` : String(err.message).slice(0, 300) });
      else resolve(JSON.parse(stdout));
    });
  });
}

/** Asserts that `got` (from openFresh) is the refusal, within the limits, with the host free and not grown. */
function assertRefused(got, name) {
  assert.equal(got.ended, undefined, `${name}: ${got.ended}`);
  assert.match(got.error ?? "(opened)", refused(name), name);
  assert.ok(got.ms < LIMITS.timeoutMs + 4000, `${name}: took ${got.ms} ms`);
  // The host's timer ran while the child read: it never waited long for its turn.
  assert.ok(got.gapMs < 1500, `${name}: the host's 10 ms timer waited ${Math.round(got.gapMs)} ms once, in ${got.ms} ms`);
  // The memory the read takes is the child's: the host neither builds the model nor holds SheetJS's work.
  assert.ok(got.heapGrewMb < 32, `${name}: the host's heap grew by ${Math.round(got.heapGrewMb)} MB`);
  assert.ok(got.peakGrewMb < 100, `${name}: the host's peak memory rose by ${Math.round(got.peakGrewMb)} MB`);
}

test("the memory measure of a new process sees a rise it is shown, on this system", () => {
  // 200 MB written page by page and held for a moment, then let go: the rise must be seen.
  const script = `
const { watchMemory } = require(${JSON.stringify(path.join(__dirname, "helpers", "memory-watch.js"))});
(async () => {
  const memory = await watchMemory();
  const idle = memory.peakGrewMb();
  let big = Buffer.alloc(200 * 1048576, 1);
  await new Promise((r) => setTimeout(r, 50));
  big = null;
  const grew = memory.peakGrewMb();
  process.stdout.write(JSON.stringify({ idle, grew, how: memory.how }));
  await memory.stop();
  process.exit(0);
})();`;
  const got = JSON.parse(require("child_process").execFileSync(process.execPath, ["-e", script], { encoding: "utf8", timeout: 60000 }));
  assert.ok(got.idle < 32, `before: ${Math.round(got.idle)} MB (${got.how})`);
  assert.ok(got.grew > 180 && got.grew < 260, `after 200 MB: ${Math.round(got.grew)} MB (${got.how})`);
  if (process.platform === "linux") assert.match(got.how, /VmHWM/);
});

// ---------------------------------------------------------------------------- refused within the limits

for (const form of ["upperSI", "unquotedSI", "underscoreSI", "otherElement"]) {
  test(`a shared formula written so round 1's count missed it (${form}) is refused at the heap limit, the host free`, async () => {
    // 226 KB; in the extension host, before this round, it opened with a peak 535 MB higher.
    const bytes = books.sharedForm(form);
    assert.ok(bytes.length < 240 * 1024, `${bytes.length} bytes`);
    assertRefused(await openFresh(bytes, `${form}.xlsx`), `${form}.xlsx`);
  });
}

test("8 KB of shared formulas at cells far outside the grid is refused at the time limit, the host free", async () => {
  // Before this round it held the extension host for 172 s.
  const bytes = books.sharedForm("farCell");
  assert.ok(bytes.length < 9 * 1024, `${bytes.length} bytes`);
  const got = await openFresh(bytes, "far.xlsx");
  assertRefused(got, "far.xlsx");
  assert.match(got.error, /took longer than 8 seconds/);
});

test("an .xls whose shared formula (SHRFMLA) is used by 50,000 cells is refused at the heap limit, the host free", async () => {
  // The review's 1.57 MB file: it opened at a peak 635 MB higher.
  assertRefused(await openFresh(books.xlsShared(50000), "shared.xls"), "shared.xls");
});

const xlsb = books.xlsbShared(50000);

test("an .xlsb whose shared formula (BrtShrFmla) is used by 50,000 cells is refused at the heap limit, the host free", async () => {
  assert.ok(xlsb.length < 150 * 1024, `${xlsb.length} bytes`);
  assertRefused(await openFresh(xlsb, "shared.xlsb"), "shared.xlsb");
});

test("the same .xlsb named .xlsx (SheetJS reads it by its content) is refused the same way", async () => {
  assertRefused(await openFresh(xlsb, "shared.xlsx"), "shared.xlsx");
});

// ---------------------------------------------------------------------------- files that are not a zip

test("bytes that are not a zip go to SheetJS as before: a password-protected package named .xlsx says so", async () => {
  const XLSX = require("xlsx");
  const cfb = XLSX.CFB.utils.cfb_new();
  const info = Buffer.concat([Buffer.from([4, 0, 4, 0, 0x40, 0, 0, 0]), Buffer.from('<?xml version="1.0"?><encryption xmlns="http://schemas.microsoft.com/office/2006/encryption"><keyData saltSize="16"/></encryption>')]);
  XLSX.CFB.utils.cfb_add(cfb, "EncryptionInfo", info);
  XLSX.CFB.utils.cfb_add(cfb, "EncryptedPackage", Buffer.alloc(4096, 7));
  const sp = require("./helpers/sheet-provider");
  await assert.rejects(sp.open(new Uint8Array(XLSX.CFB.write(cfb, { type: "buffer" })), "locked.xlsx"), { message: /^Sheet Editor could not read "[^"]*locked\.xlsx": File is password-protected$/ });
});

// ---------------------------------------------------------------------------- limits

const wb = require(path.join(repo, "dist", "workbook.js"));
const limitsTs = require("./helpers/bundle.js").loadTs("src/sheet/limits.ts");
const MB = 1024 * 1024;
const DEFAULTS = {
  heapMb: undefined,
  timeoutMs: limitsTs.READ_TIME_MS,
  replyMb: limitsTs.READ_REPLY_MB,
  memory: () => ({ totalMb: wb.totalMb ? wb.totalMb() : Math.floor(os.totalmem() / MB), availableMb: wb.availableMb() }),
};
/** A machine with 16 GB and `availableMb` MB available. */
const machine = (availableMb) => () => ({ totalMb: 16384, availableMb });
const small = () => books.xlsxWith('<sheetData><row r="1"><c r="A1"><v>1</v></c></row></sheetData>');
/** Resolves once no read's child is running or waiting, or fails after `ms`. */
/** Waits until no read runs or waits in `reads` (this file's workbook module unless another copy is named). */
async function settled(ms = 3000, reads = wb) {
  const t = Date.now();
  while (reads.readState().running || reads.readState().waiting) {
    if (Date.now() - t > ms) assert.fail(`a read is still ${JSON.stringify(reads.readState())} after ${ms} ms`);
    await new Promise((r) => setTimeout(r, 10));
  }
}
const alive = (pid) => {
  try {
    process.kill(pid, 0);
    return true;
  } catch (err) {
    return err.code !== "ESRCH";
  }
};
/** Resolves once process `pid` has ended, or fails after `ms`. */
async function gone(pid, ms = 2000) {
  const t = Date.now();
  while (alive(pid)) {
    if (Date.now() - t > ms) assert.fail(`process ${pid} still runs after ${ms} ms`);
    await new Promise((r) => setTimeout(r, 10));
  }
}
/** A stand-in reader at `name` in the test's folder: `body` runs on the job, with `answer(model)` to send it. */
function fakeReader(name, body) {
  const file = path.join(childTmp, name);
  fs.writeFileSync(
    file,
    `const { serialize } = require("v8");\nconst answer = (model) => { const reply = serialize({ model, strings: [] }); process.send({ replyBytes: reply.length }); process.send({ part: reply }); };\nprocess.once("message", (job) => { ${body} });`,
  );
  return file;
}

test("the heap limit: a quarter of the machine's memory, 1,024 to 3,072 MB, and no more than half of what is available, where that is read", () => {
  assert.equal(limitsTs.READ_HEAP_MIN_MB, 1024);
  assert.equal(limitsTs.READ_HEAP_MAX_MB, 3072);
  assert.equal(limitsTs.READ_TIME_MS, 120000);
  // The ceiling, from the total alone.
  for (const [total, heap] of [[2048, 1024], [4096, 1024], [8192, 2048], [12288, 3072], [16384, 3072], [65536, 3072]]) assert.equal(wb.readHeapCeilingMb(total), heap, `${total} MB in all`);
  // With no reading of available memory, the ceiling.
  assert.equal(wb.readHeapMb({ totalMb: 16384 }), 3072);
  assert.equal(wb.readHeapMb({ totalMb: 8192 }), 2048);
  // With one, half of it, between 1,024 MB and the ceiling.
  for (const [available, heap] of [[500, 1024], [2048, 1024], [3072, 1536], [4097, 2048], [6144, 3072], [16000, 3072]]) assert.equal(wb.readHeapMb({ totalMb: 16384, availableMb: available }), heap, `${available} MB available`);
  assert.equal(wb.readHeapMb({ totalMb: 8192, availableMb: 7000 }), 2048);
  // Read when the read starts, unless a test gives its own.
  try {
    wb.setReadLimits({ memory: machine(3072) });
    assert.deepEqual(wb.readLimits(), { heapMb: 1536, timeoutMs: 120000, replyMb: 256, memory: { totalMb: 16384, availableMb: 3072 }, short: true });
    wb.setReadLimits({ memory: machine(9000) });
    assert.equal(wb.readLimits().heapMb, 3072);
    assert.equal(wb.readLimits().short, false);
    wb.setReadLimits({ memory: () => ({ totalMb: 16384 }) });
    assert.equal(wb.readLimits().heapMb, 3072);
  } finally {
    wb.setReadLimits(DEFAULTS);
  }
});

test("available memory is read on Windows (os.freemem) and Linux (MemAvailable), and not on macOS or elsewhere", () => {
  const GB = 1024 * 1024 * 1024;
  const meminfo = "MemTotal:       16378020 kB\nMemFree:          812344 kB\nMemAvailable:   10547200 kB\nBuffers:          100 kB\n";
  const never = () => assert.fail("not read on this platform");
  assert.equal(wb.availableMb("win32", never, () => 6 * GB), 6144);
  // Linux: MemAvailable, not MemFree (which an older libuv gives as os.freemem()).
  assert.equal(wb.availableMb("linux", () => meminfo, never), 10300);
  assert.equal(wb.availableMb("linux", () => "MemTotal: 1 kB\nMemFree: 1 kB\n", never), undefined);
  assert.equal(
    wb.availableMb("linux", () => {
      throw new Error("EACCES");
    }, never),
    undefined,
  );
  // macOS: os.freemem() counts free pages only, so there is no reading and the limit is the ceiling.
  assert.equal(wb.availableMb("darwin", never, never), undefined);
  assert.equal(wb.availableMb("freebsd", never, never), undefined);
  // This machine.
  if (process.platform === "linux") assert.ok(wb.availableMb() > 0);
});

/** The same folder: both resolved by the system (macOS's /var is /private/var, Windows has short names), in any case where names ignore it. */
function sameFolder(a, b) {
  const norm = (p) => {
    const real = fs.realpathSync.native(p);
    return process.platform === "win32" || process.platform === "darwin" ? real.toLowerCase() : real;
  };
  return norm(a) === norm(b);
}

test("in a container whose memory limit is below the machine's, that limit is the total the heap limit follows", () => {
  const GB = 1024 * 1024 * 1024;
  // No limit known (0), none given (an older Node), or "no limit" as a number above the machine's.
  for (const none of [0, undefined, 2 ** 64, 16 * GB]) assert.equal(wb.totalMb(16 * GB, none), 16384, String(none));
  assert.equal(wb.totalMb(16 * GB, 2 * GB), 2048);
  assert.equal(wb.totalMb(16 * GB, 6 * GB), 6144);
  // So a container of 2 GB on a machine of 16 GB reads with 1,024 MB, not 3,072.
  assert.equal(wb.readHeapMb({ totalMb: wb.totalMb(16 * GB, 2 * GB) }), 1024);
  assert.equal(wb.readHeapMb({ totalMb: wb.totalMb(16 * GB, 8 * GB) }), 2048);
  // This process: what Node gives, read the same way.
  const constrained = process.constrainedMemory?.();
  assert.equal(wb.totalMb(), Math.floor((constrained > 0 && constrained < os.totalmem() ? constrained : os.totalmem()) / MB));
});

test("the child gets the heap limit, the reader's own folder, and none of the host's environment but what Node needs", async () => {
  const file = fakeReader(
    "show.js",
    // What it saw, in the one field of its own the host takes: a sheet's name.
    'answer({ fileType: "xls", sheets: [{ name: JSON.stringify({ execArgv: process.execArgv, argv: process.argv.slice(2), env: { ...process.env }, cwd: process.cwd(), heapMb: job.heapMb, deadlineMs: job.deadlineMs }), cells: [], editable: true }] });',
  );
  // Set in the host only: none may reach the child. TZ is passed on.
  const set = { NODE_OPTIONS: "--max-old-space-size=99", SHEET_EDITOR_TEST_MARKER: "host only", TZ: "Etc/GMT-3" };
  const before = Object.fromEntries(Object.keys(set).map((k) => [k, process.env[k]]));
  Object.assign(process.env, set);
  let got;
  try {
    wb.setReadLimits({ memory: machine(3000) });
    got = { seen: JSON.parse((await wb.parseModel(small(), "xls", { readerFile: file })).sheets[0].name) };
  } finally {
    wb.setReadLimits(DEFAULTS);
    for (const [k, v] of Object.entries(before)) {
      if (v === undefined) delete process.env[k];
      else process.env[k] = v;
    }
  }
  assert.deepEqual(got.seen.execArgv, ["--max-old-space-size=1500"]);
  assert.equal(got.seen.heapMb, 1500);
  // The child ends itself a little after the host's time limit.
  assert.equal(got.seen.deadlineMs, limitsTs.READ_TIME_MS + 5000);
  assert.deepEqual(got.seen.argv, ["--sheet-editor-reader"]);
  assert.ok(sameFolder(got.seen.cwd, childTmp), `${got.seen.cwd} is the reader's folder`);
  const env = got.seen.env;
  assert.equal(env.ELECTRON_RUN_AS_NODE, "1");
  assert.equal(env.TZ, "Etc/GMT-3");
  assert.equal(env.NODE_OPTIONS, undefined, "NODE_OPTIONS is not passed on");
  assert.equal(env.SHEET_EDITOR_TEST_MARKER, undefined, "the host's own variables are not passed on");
  // On Linux nothing else is added to what the extension passes. (Windows adds the variables a
  // process needs there, such as PATH and TEMP, from the host's; macOS may add its own.)
  if (process.platform === "linux") assert.deepEqual(Object.keys(env).filter((k) => !k.startsWith("NODE_CHANNEL_")).sort(), ["ELECTRON_RUN_AS_NODE", "TZ"]);
  await settled();
});

test("short of free memory, a file that needs more is refused with a message that says why", async () => {
  // 917 KB of shared formulas that need more than 1,024 MB to read.
  try {
    wb.setReadLimits({ memory: machine(1800) });
    await assert.rejects(wb.parseModel(books.sharedForm("upperSI", 200000), "xlsx", { name: "big.xlsx" }), {
      message:
        'Sheet Editor cannot open "big.xlsx": reading it needs more memory than is free right now. It used more than 1,024 MB, ' +
        "the most a read may use while 1,800 MB are free. Close other programs and open it again. The file is unchanged.",
      temporary: true,
    });
  } finally {
    wb.setReadLimits(DEFAULTS);
  }
  await settled();
});

// ---------------------------------------------------------------------------- what crosses back

test("a model larger than the reply limit is refused in the child, before it is sent", async () => {
  // 2,000 cells that share a formula of 9,006 characters: 18,000,000 characters of formula text.
  try {
    wb.setReadLimits({ heapMb: 512, replyMb: 8 });
    await assert.rejects(wb.parseModel(books.sharedForm("upperSI", 2000), "xlsx", { name: "wide.xlsx" }), {
      message: 'Sheet Editor cannot open "wide.xlsx": it is too large or too complex to read here (its cells and formulas come to more than 8 MB). The file is unchanged.',
    });
  } finally {
    wb.setReadLimits(DEFAULTS);
  }
  await settled();
});

/** Every typed array (and Buffer) reachable from `value`, with where it is. */
function typedArrays(value, at = "model", seen = new Set(), out = []) {
  if (typeof value !== "object" || value === null || seen.has(value)) return out;
  seen.add(value);
  if (ArrayBuffer.isView(value)) {
    out.push({ at, view: value });
    return out;
  }
  const entries = value instanceof Map ? [...value] : Object.entries(value);
  for (const [k, v] of entries) typedArrays(v, `${at}.${k}`, seen, out);
  return out;
}

test("the model the host keeps holds no view of the reader's answer: each typed array has its own memory", async () => {
  // Node gives typed arrays read from a message as views of that message, so one kept array,
  // even an empty one, kept the whole answer alive while the file was open. Three sheets of
  // cells the model keeps (text that reads as a number, dates, errors, formulas shown as dates).
  const XLSX = require("xlsx");
  const book = XLSX.utils.book_new();
  for (let s = 0; s < 3; s++) {
    const rows = [];
    for (let r = 0; r < 2000 + s * 7; r++) rows.push(["007", { t: "n", v: 45000 + r, z: "yyyy-mm-dd" }, { t: "e", v: 0x2a }, { t: "n", v: 45000, f: `B${r + 1}+1`, z: "d-mmm" }, "x".repeat(100 + s)]);
    XLSX.utils.book_append_sheet(book, XLSX.utils.aoa_to_sheet(rows), `S${s}`);
  }
  const bytes = new Uint8Array(XLSX.write(book, { type: "buffer", bookType: "xlsx" }));
  const model = await wb.parseModel(bytes, "xlsx");
  const views = typedArrays(model).filter((v) => v.at !== "model.xlsx.bytes");
  assert.ok(views.length >= 18, `${views.length} typed arrays`);
  for (const { at, view } of views) assert.equal(view.buffer.byteLength, view.byteLength, `${at} is a view of ${view.buffer.byteLength} bytes`);
  // The bytes of the file are the host's own.
  assert.equal(model.xlsx.bytes, bytes);
  await settled();
});

const UNREADABLE = /^Sheet Editor could not read this file: its reader's answer could not be read \(.+\)\.$/;

test("the host checks the form of the reader's answer, and the lengths and indexes in its model, before it takes it in", () => {
  const { serialize } = require("v8");
  // Messages that are not in the reader's form.
  for (const m of [null, 5, "x", [], { reply: "x" }, { reply: serialize(5) }, { reply: serialize({}) }, { reply: serialize({ error: 5 }) }]) {
    assert.match(wb.readerAnswer(m, 256).error ?? "(taken)", UNREADABLE, JSON.stringify(m));
  }
  // Larger than the reply limit allows, by its size alone.
  assert.match(wb.readerAnswer({ reply: new Uint8Array(3 * MB) }, 1).error, /more than the reply limit/);
  // Models whose lengths or indexes are out of range: each refused at once, before a cell is unpacked.
  const one = (cells, extra = {}) => ({ fileType: "xls", sheets: [{ name: "S", cells, editable: true, ...extra }] });
  const sparse = [];
  sparse[2 ** 32 - 2] = "x";
  const noKept = { textAt: new Uint32Array(0), text: [], valueAt: new Uint32Array(0), valueText: [], value: new Float64Array(0), format: new Uint16Array(0), formats: [""], formulaAt: new Uint32Array(0), formulaFormat: new Uint16Array(0) };
  const cases = {
    "a row of 4,294,967,295 cells": one([sparse]),
    "more rows than the grid holds": one(Object.assign([], { length: 20000001 })),
    "two sheets over the grid together": { fileType: "xls", sheets: [0, 1].map((i) => ({ name: `S${i}`, cells: Array.from({ length: 2 }, () => Object.assign([], { length: 6000000 })), editable: true })) },
    "a text index past the table": one([[5]]),
    "a negative text index": one([[-1]]),
    "a cell that is not text": one([[[{}]]]),
    "a formula cache key outside the grid": one([["=A1"]], { fc: { "3:0": [null, 1] } }),
    "a formula cache key __proto__": one([["=A1"]], { fc: JSON.parse('{"__proto__": [null, 1]}') }),
    "kept arrays of different lengths": one([["007"]], { kept: { width: 1, ...noKept, textAt: new Uint32Array(2), text: ["007"] } }),
    "a kept format past its table": one([["1/1/2020"]], { kept: { width: 1, ...noKept, valueAt: new Uint32Array(1), valueText: ["1/1/2020"], value: new Float64Array(1), format: new Uint16Array([9]) } }),
    "a formula text key outside the grid": {
      fileType: "xlsx",
      sheets: [{ name: "S", cells: [["=A1"]], editable: true }],
      xlsx: { fileType: "xlsx", bytes: new Uint8Array(0), sheetNames: ["S"], sheetParts: [null], workbookPart: "", snapshot: [], formulas: [new Map([["0:9", null]])] },
    },
  };
  for (const [what, model] of Object.entries(cases)) {
    const t = Date.now();
    // Refused as it comes in (a list longer than the answer) or as the model is taken in.
    const answer = wb.readerAnswer({ reply: serialize({ model, strings: ["a long text"] }) }, 256);
    if (answer.sent) assert.throws(() => wb.receivedModel(answer.sent, new Uint8Array(4)), { message: UNREADABLE }, what);
    else assert.match(answer.error, UNREADABLE, what);
    assert.ok(Date.now() - t < 1000, `${what}: refused after ${Date.now() - t} ms`);
  }
  // In range, the same forms are taken.
  const fine = wb.readerAnswer({ reply: serialize({ model: one([[0, "b"]], { fc: { "0:1": [null, 1] } }), strings: ["a long text"] }) }, 256);
  assert.deepEqual(wb.receivedModel(fine.sent, new Uint8Array(4)).sheets[0].cells, [["a long text", "b"]]);
});

test("the host refuses an answer with more sheets than a workbook has, and lists longer than they can be, before it walks them", () => {
  const { serialize } = require("v8");
  const cap = 65535;
  const sheet = (i) => ({ name: `S${i}`, cells: [], editable: true });
  const sparse = (fill) => {
    const a = [];
    a[2 ** 32 - 2] = fill;
    return a;
  };
  const noKept = { textAt: new Uint32Array(0), text: [], valueAt: new Uint32Array(0), valueText: [], value: new Float64Array(0), format: new Uint16Array(0), formats: [""], formulaAt: new Uint32Array(0), formulaFormat: new Uint16Array(0) };
  const xlsx = (formulas) => ({ fileType: "xlsx", bytes: new Uint8Array(0), sheetNames: ["S"], sheetParts: [null], workbookPart: "", snapshot: [], formulas });
  const cases = {
    "one sheet more than the cap": { fileType: "xls", sheets: Array.from({ length: cap + 1 }, (_, i) => sheet(i)) },
    "a list of formula texts of 4,294,967,295 sheets": { fileType: "xlsx", sheets: [sheet(0)], xlsx: xlsx(sparse(new Map())) },
    "kept texts of 4,294,967,295": { fileType: "xls", sheets: [{ ...sheet(0), cells: [["a"]], kept: { width: 1, ...noKept, text: sparse("x") } }] },
    "kept value texts of 4,294,967,295": { fileType: "xls", sheets: [{ ...sheet(0), cells: [["a"]], kept: { width: 1, ...noKept, valueText: sparse("x") } }] },
    "kept formats of 4,294,967,295": { fileType: "xls", sheets: [{ ...sheet(0), cells: [["a"]], kept: { width: 1, ...noKept, formats: sparse("x") } }] },
  };
  const wrong = [];
  for (const [what, model] of Object.entries(cases)) {
    const t = Date.now();
    let error;
    try {
      // Refused as it comes in (a list longer than the answer) or as the model is taken in.
      const answer = wb.readerAnswer({ reply: serialize({ model, strings: [] }) }, 256);
      if (answer.error) throw new Error(answer.error);
      wb.receivedModel(answer.sent, new Uint8Array(4));
    } catch (err) {
      error = err;
    }
    const ms = Date.now() - t;
    if (!UNREADABLE.test(error?.message ?? "") || ms >= 1000) wrong.push(`${what}: ${error ? error.message : "taken"} after ${ms} ms`);
  }
  assert.deepEqual(wrong, []);
  // At the cap, taken.
  const most = wb.readerAnswer({ reply: serialize({ model: { fileType: "xls", sheets: Array.from({ length: cap }, (_, i) => sheet(i)) }, strings: [] }) }, 256);
  assert.equal(wb.receivedModel(most.sent, new Uint8Array(4)).sheets.length, cap);
  assert.equal(limitsTs.MAX_WORKBOOK_SHEETS, cap);
});

test("a workbook of more than 65,535 sheets is refused with a plain message, not as an unreadable answer", async () => {
  // An .ods of 65,536 one-cell sheets: about 200 KB, read by the library in under a second.
  const XLSX = require("xlsx");
  const { zipSync, unzipSync, strToU8, strFromU8 } = require("fflate");
  const book = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(book, XLSX.utils.aoa_to_sheet([["a"]]), "S");
  const files = unzipSync(new Uint8Array(XLSX.write(book, { type: "array", bookType: "ods" })));
  const content = strFromU8(files["content.xml"]);
  const table = content.match(/<table:table [\s\S]*?<\/table:table>/)[0];
  const tables = Array.from({ length: 65_536 }, (_, i) => table.replace(/table:name="[^"]*"/, `table:name="S${i}"`));
  files["content.xml"] = strToU8(content.replace(table, tables.join("")));
  await assert.rejects(wb.parseModel(zipSync(files), "ods"), {
    message: "Sheet Editor cannot open this workbook: it has 65,536 sheets, more than the 65,535 it opens. The file is unchanged.",
  });
});

test("every list in the reader's answer counts against the answer's size, named or not, and fields the reader never sends refuse it", () => {
  const { serialize } = require("v8");
  const sparse = (fill) => {
    const a = [];
    a[2 ** 32 - 2] = fill;
    return a;
  };
  const sheet = (extra = {}) => ({ name: "S", cells: [["a"]], editable: true, fc: {}, ...extra });
  const cases = {
    "defined names of 4,294,967,295": { fileType: "xls", sheets: [sheet()], names: sparse({ Name: "n", Ref: "S!A1" }) },
    "sheet moves of 4,294,967,295": { fileType: "xls", sheets: [sheet({ moves: sparse({ kind: "row", at: 0, count: 1 }) })] },
    "a list of 4,294,967,295 in a field the host does not name": { fileType: "xls", sheets: [sheet()], other: { deeper: [sparse(1)] } },
    "a list of 4,294,967,295 in a sheet field the host does not name": { fileType: "xls", sheets: [sheet({ other: sparse("x") })] },
    "a list of 4,294,967,295 in a formula cache": { fileType: "xls", sheets: [sheet({ fc: { "0:0": sparse("x") } })] },
    "one list reached 100,000 times": (() => {
      const shared = Array.from({ length: 1000 }, () => "x");
      return { fileType: "xls", sheets: [sheet()], other: Array.from({ length: 100_000 }, () => shared) };
    })(),
  };
  const wrong = [];
  for (const [what, model] of Object.entries(cases)) {
    const reply = serialize({ model, strings: [] });
    const t = Date.now();
    let error;
    try {
      const answer = wb.readerAnswer({ reply }, 256);
      if (answer.error) throw new Error(answer.error);
      wb.receivedModel(answer.sent, new Uint8Array(4));
    } catch (err) {
      error = err;
    }
    const ms = Date.now() - t;
    if (!UNREADABLE.test(error?.message ?? "") || ms >= 1000) wrong.push(`${what} (${reply.length} bytes): ${error ? error.message : "taken"} after ${ms} ms`);
  }
  assert.deepEqual(wrong, []);
  // Fields the reader never sends refuse the answer (fix round 2, B1: the reader sends one
  // known shape); those it sends are taken.
  const model = {
    fileType: "xls",
    sheets: [sheet()],
    names: [{ Name: "n", Ref: "S!A1", Sheet: 0 }],
    date1904: true,
    lineBreaksLost: true,
  };
  const answer = wb.readerAnswer({ reply: serialize({ model, strings: [] }) }, 256);
  const bytes = new Uint8Array(4);
  const back = wb.receivedModel(answer.sent, bytes);
  // opened: the bytes the host itself sent to the reader (an .xls is backed up from them), added by
  // the host, never taken from the reader's answer (see the refusals below).
  assert.deepEqual(Object.keys(back).sort(), ["date1904", "fileType", "lineBreaksLost", "names", "opened", "sheets"]);
  assert.equal(back.opened.bytes, bytes);
  assert.equal(back.opened.fileType, "xls");
  assert.deepEqual(Object.keys(back.sheets[0]).sort(), ["cells", "editable", "fc", "name"]);
  assert.deepEqual(back.names, [{ Name: "n", Ref: "S!A1", Sheet: 0 }]);
  for (const odd of [
    { ...model, keptLost: true },
    { ...model, opened: { fileType: "xls", bytes: new Uint8Array(4) } },
    { ...model, openedCells: [[["a"]]] },
    { ...model, openedLost: true },
    { ...model, convertedFrom: "csv" },
    { ...model, runnable: ["A1"] },
    { ...model, sheets: [sheet({ moves: [{ kind: "row", at: 0, count: 1 }], shifts: 1 })] },
    { ...model, sheets: [sheet({ note: "n" })] },
    { ...model, names: [{ Name: 1, Ref: "S!A1" }] },
  ]) {
    assert.match(wb.readerAnswer({ reply: serialize({ model: odd, strings: [] }) }, 256).error, UNREADABLE);
  }
});

test("once the answer is whole, or refused, the host takes nothing more from that reader: no new size makes it make room", () => {
  const { serialize } = require("v8");
  const whole = serialize({ model: { fileType: "xls", sheets: [{ name: "S", cells: [["a"]], editable: true }] }, strings: [] });
  const ends = {
    "a whole answer": [{ replyBytes: whole.length }, { part: whole }],
    "the heap limit": [{ limit: "heap" }],
    "a part before its size": [{ part: whole }],
    "a size that is not a count": [{ replyBytes: -1 }],
  };
  for (const [what, messages] of Object.entries(ends)) {
    const parts = wb.replyParts(16);
    let answer;
    for (const m of messages) answer = parts(m);
    assert.ok(answer !== undefined, `${what}: answered`);
    // Messages already read from the channel still arrive after it is closed.
    const external = process.memoryUsage().arrayBuffers;
    const late = parts({ replyBytes: 12 * MB });
    const grew = process.memoryUsage().arrayBuffers - external;
    assert.ok(grew < 4 * MB, `${what}: ${Math.round(grew / MB)} MB made for a size given after the answer`);
    assert.ok(late !== undefined && "error" in late, `${what}: a size after the answer is ${late === undefined ? "taken" : JSON.stringify(late)}`);
    assert.ok(parts({ part: new Uint8Array(4) }) !== undefined, `${what}: a part after the answer is taken`);
  }
});

test("a reader that sends anything but its answer ends the read with a plain error, at once, and the host goes on", async () => {
  await assert.rejects(wb.parseModel(small(), "xls", { readerFile: fakeReader("five.js", "process.send(5);") }), { message: UNREADABLE });
  const sparse = fakeReader("sparse.js", 'const row = []; row[2 ** 32 - 2] = "x"; answer({ fileType: "xls", sheets: [{ name: "S", cells: [row], editable: true }] });');
  const t = Date.now();
  await assert.rejects(wb.parseModel(small(), "xls", { readerFile: sparse }), { message: UNREADABLE });
  assert.ok(Date.now() - t < 5000, `refused after ${Date.now() - t} ms`);
  await settled(5000);
  assert.equal((await wb.parseModel(small(), "xlsx")).sheets[0].cells[0][0], "1");
});

test("the reply limit is 256 MB", () => {
  assert.equal(limitsTs.READ_REPLY_MB, 256);
  wb.setReadLimits(DEFAULTS);
  assert.equal(wb.readLimits().replyMb, 256);
});

test("a formula crosses once for its cell, its formula cache and its formula text, and the model comes back the same", async () => {
  const bytes = books.sharedForm("upperSI", 2000);
  const reader = require(path.join(repo, "dist", "workbookReadThread.js"));
  const text = reader.readWorkbook(bytes, "xlsx").sheets[0].cells.reduce((n, row) => n + row.reduce((m, c) => m + c.length, 0), 0);
  assert.ok(text > 18000000, `${text} characters`);
  const sent = require("v8").serialize(wb.sentModel(reader.readWorkbook(bytes, "xlsx")));
  // Not three copies: the cache and the formula text as SheetJS read it are the cell's own.
  assert.ok(sent.length < 1.1 * text, `${sent.length} bytes sent for ${text} characters of cell text`);
  const back = wb.receivedModel(require("v8").deserialize(sent), bytes);
  assert.deepEqual(back, await wb.parseModel(bytes, "xlsx"));
  await settled();
});

test("what a file can make the host take: just under the reply limit it opens within the stated bound, just over it is refused", async (t) => {
  // Long text, as the readme measured it at full size: 243,000,000 characters raised the host's
  // peak by 633 MB, 2.6 times the text, and the open document held about the text in heap.
  // Here at 16 MB, with 1,800 and 1,900 cells of a 9,006-character shared formula: 16,200,000
  // and 17,100,000 characters. The answer comes in parts of 256 KB (see readProcess.ts). Node
  // joins each message with Buffer.concat and hands the part over as a view of it, so once the
  // part is copied into the answer those buffers are garbage outside the heap, which V8 collects
  // only when external memory crosses its own threshold: at 16 MB none runs while the answer
  // comes in, and the host can hold about one more copy of the answer for a moment. So the
  // bound is 2.6 times the limit, plus the limit, plus 24 MB. Measured on Linux: 64 MB, against
  // 55 MB when the answer came in one message; on macOS (CI) 77 MB.
  // (Many short cells and formula cells cost the host more per MB sent; the cell cap and the
  // reader's heap limit bound them, as measured at full size in the readme.)
  const limits = { heapMb: 512, timeoutMs: 20000, replyMb: 16 };
  const under = await openFresh(books.sharedForm("upperSI", 1800), "under.xlsx", 60000, limits);
  assert.equal(under.error, undefined);
  assert.ok(under.opened);
  t.diagnostic(`just under the 16 MB reply limit the host's peak rose by ${under.peakGrewMb.toFixed(1)} MB (bound ${2.6 * 16 + 16 + 24} MB)`);
  assert.ok(under.peakGrewMb < 2.6 * 16 + 16 + 24, `the host's peak memory rose by ${Math.round(under.peakGrewMb)} MB`);
  assert.ok(under.heldMb < 16 + 8, `the open document holds ${Math.round(under.heldMb)} MB of heap and outside it: ${JSON.stringify({ held: under.held, atOpen: under.atOpen })}`);
  assert.ok(under.held.externalMb < 4, `the open document holds ${Math.round(under.held.externalMb)} MB outside the heap: ${JSON.stringify({ held: under.held, atOpen: under.atOpen })}`);
  const over = await openFresh(books.sharedForm("upperSI", 1900), "over.xlsx", 60000, limits);
  assert.match(over.error ?? "(opened)", /^Sheet Editor cannot open "(?:[a-z0-9]+-)?over\.xlsx": it is too large or too complex to read here \(its cells and formulas come to more than 16 MB\)\. The file is unchanged\.$/);
  assert.ok(over.peakGrewMb < 24, `the host's peak memory rose by ${Math.round(over.peakGrewMb)} MB`);
});

test("an open file whose model keeps typed arrays holds them, not the answer they came in", async () => {
  // Four sheets of 25,000 rows of text that reads as a number, a date and about 400 characters
  // of text: an answer of about 45 MB, and 1.8 MB of typed arrays. Before, an array that was a
  // view of the answer kept all of it. Node reads an array as a view only when its place in the
  // answer suits its element size, so there are four sheets with texts of other lengths.
  const XLSX = require("xlsx");
  const book = XLSX.utils.book_new();
  for (let s = 0; s < 4; s++) {
    const rows = [];
    const long = "L".repeat(400 + s);
    for (let r = 0; r < 25000; r++) rows.push(["007", { t: "n", v: 45000 + (r % 999), z: "yyyy-mm-dd" }, long + r]);
    XLSX.utils.book_append_sheet(book, XLSX.utils.aoa_to_sheet(rows), `S${s}`);
  }
  const got = await openFresh(new Uint8Array(XLSX.write(book, { type: "buffer", bookType: "xlsx" })), "kept.xlsx", 120000, { heapMb: 1024, timeoutMs: 60000 });
  assert.equal(got.error, undefined);
  assert.ok(
    got.held.externalMb < 8,
    `the open document holds ${Math.round(got.held.externalMb)} MB outside the heap (${Math.round(got.held.arrayBuffersMb)} MB in ArrayBuffers): ${JSON.stringify({ held: got.held, atOpen: got.atOpen })}`,
  );
});

test("a read refused at a limit keeps nothing of the file, also while its error is kept", async () => {
  // The error's stack refers to the reader's closures; one of them kept the file's bytes, so
  // whatever kept the error (here the test; in the editor the notification's Cancel button)
  // kept the whole file: 24 MB for a refused file of 24 MB. Measured in a new process, which
  // can collect its garbage on demand.
  const XLSX = require("xlsx");
  const crypto = require("crypto");
  const rows = Array.from({ length: 20000 }, () => [crypto.randomBytes(300).toString("base64")]);
  const book = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(book, XLSX.utils.aoa_to_sheet(rows), "S");
  const input = path.join(childTmp, "refused-kept.xlsx");
  fs.writeFileSync(input, XLSX.write(book, { type: "buffer", bookType: "xlsx" }));
  const script = `
const fs = require("fs");
const wb = require(${JSON.stringify(path.join(repo, "dist", "workbook.js"))});
const outside = async () => {
  for (let i = 0; i < 4; i++) {
    global.gc();
    await new Promise((r) => setTimeout(r, 50));
  }
  return process.memoryUsage().arrayBuffers / 1048576;
};
(async () => {
  wb.setReadLimits({ replyMb: 1 });
  let bytes = new Uint8Array(fs.readFileSync(${JSON.stringify(input)}));
  const fileMb = bytes.length / 1048576;
  // Here this process holds the file; after the read it does not.
  const withFile = await outside();
  const err = await wb.parseModel(bytes, "xlsx", { signal: new AbortController().signal, name: "refused.xlsx" }).catch((e) => e);
  bytes = undefined;
  for (let t = Date.now(); wb.readState().running && Date.now() - t < 5000; ) await new Promise((r) => setTimeout(r, 20));
  const kept = (await outside()) - (withFile - fileMb);
  process.stdout.write(JSON.stringify({ message: err.message, fileMb, kept }));
  process.exit(0);
})();`;
  const got = await new Promise((resolve, reject) =>
    execFile(process.execPath, ["--expose-gc", "-e", script], { cwd: repo, encoding: "utf8", timeout: 60000 }, (err, stdout) => (err && !stdout ? reject(err) : resolve(JSON.parse(stdout)))),
  );
  assert.match(got.message, /come to more than 1 MB/);
  assert.ok(got.fileMb > 5, `a file of ${got.fileMb} MB`);
  assert.ok(got.kept < got.fileMb / 2, `${got.kept.toFixed(1)} MB kept of a file of ${got.fileMb.toFixed(1)} MB`);
});

// ---------------------------------------------------------------------------- the child's life

test("an ordinary workbook reads in a child while the host's timers run, and the child is gone after", async () => {
  let ticks = 0;
  const timer = setInterval(() => ticks++, 1);
  let model, pid;
  try {
    const reading = wb.parseModel(small(), "xlsx");
    pid = wb.readState().pid;
    model = await reading;
  } finally {
    clearInterval(timer);
  }
  assert.equal(model.sheets[0].cells[0][0], "1");
  assert.ok(ticks > 0, "the timer ran while the child read");
  await settled();
  await gone(pid);
});

test("an abort kills the child that is reading, and a read aborted before it starts never starts", async () => {
  const ac = new AbortController();
  const reading = wb.parseModel(books.sharedForm("farCell"), "xlsx", { signal: ac.signal, timeoutMs: 60000 });
  await new Promise((r) => setTimeout(r, 300));
  const { running, pid } = wb.readState();
  assert.ok(running && pid);
  const t = Date.now();
  ac.abort();
  await assert.rejects(reading, { name: "AbortError", message: "The file was closed before it was read." });
  await gone(pid, 5000);
  await settled(5000);
  assert.ok(Date.now() - t < 5000, `ended after ${Date.now() - t} ms`);
  const before = new AbortController();
  before.abort();
  await assert.rejects(wb.parseModel(small(), "xlsx", { signal: before.signal }), { name: "AbortError" });
  assert.deepEqual(wb.readState(), { running: false, pid: undefined, waiting: 0 });
});

test("the time limit kills the child", async () => {
  const reading = wb.parseModel(books.sharedForm("farCell"), "xlsx", { timeoutMs: 1000, name: "far.xlsx" });
  const pid = wb.readState().pid;
  await assert.rejects(reading, { message: /^Sheet Editor cannot open "far\.xlsx": it is too large or too complex to read here \(reading it took longer than 1 second\)\./ });
  await gone(pid, 5000);
  await settled(5000);
});

test("two reads at once: the second waits until the first's child has exited", async () => {
  const far = books.sharedForm("farCell");
  const first = wb.parseModel(far, "xlsx", { timeoutMs: 1500 });
  const order = [];
  const second = wb.parseModel(small(), "xlsx").then((m) => (order.push("second"), m));
  assert.equal(wb.readState().running, true);
  assert.equal(wb.readState().waiting, 1);
  await assert.rejects(first.finally(() => order.push("first")), { message: /took longer than 2 seconds/ });
  assert.equal((await second).sheets[0].cells[0][0], "1");
  assert.deepEqual(order, ["first", "second"]);
  await settled();
  // A waiting read that is aborted leaves the queue and never starts.
  const blocker = wb.parseModel(far, "xlsx", { timeoutMs: 1500 });
  const ac = new AbortController();
  const waiting = wb.parseModel(small(), "xlsx", { signal: ac.signal });
  assert.equal(wb.readState().waiting, 1);
  ac.abort();
  await assert.rejects(waiting, { name: "AbortError" });
  assert.equal(wb.readState().waiting, 0);
  await assert.rejects(blocker);
  await settled();
});

test("stopping every read (the extension's deactivate) kills the running child and ends the waiting reads", async () => {
  const running = wb.parseModel(books.sharedForm("farCell"), "xlsx", { timeoutMs: 60000 });
  const waiting = wb.parseModel(small(), "xlsx");
  await new Promise((r) => setTimeout(r, 200));
  const pid = wb.readState().pid;
  wb.stopAllReads();
  await assert.rejects(running, { name: "AbortError" });
  await assert.rejects(waiting, { name: "AbortError" });
  await gone(pid, 5000);
  await settled(5000);
});

test("a child that does not exit after it answered is killed", async () => {
  // It answers, then ignores the closed channel and keeps running.
  const file = fakeReader("stubborn.js", 'process.on("disconnect", () => {}); setInterval(() => {}, 1000); answer({ fileType: "xls", sheets: [] });');
  const reading = wb.parseModel(small(), "xls", { readerFile: file });
  const pid = wb.readState().pid;
  assert.deepEqual((await reading).sheets, []);
  assert.ok(alive(pid), "it still runs right after its answer");
  await gone(pid, 7000);
  await settled(5000);
});

test("the reader answers, then stays until the host closes the channel, and then ends", async () => {
  // So the host has the answer before it sees the exit: on Windows the exit can come before
  // the last read of the channel, which made a good file "stop before it answered".
  const reader = path.join(repo, "dist", "workbookReader.js");
  const child = fork(reader, ["--sheet-editor-reader"], { serialization: "advanced", stdio: ["ignore", "ignore", "ignore", "ipc"], env: { ELECTRON_RUN_AS_NODE: "1" } });
  const exited = new Promise((r) => child.once("exit", r));
  const answer = wholeAnswer(child);
  child.send({ bytes: small(), fileType: "xlsx", heapMb: 512, replyMb: 8, deadlineMs: 60000 });
  assert.ok((await answer).reply, "it answered");
  await new Promise((r) => setTimeout(r, 500));
  assert.equal(child.exitCode, null, "it has not exited");
  assert.equal(child.signalCode, null, "it has not exited");
  const t = Date.now();
  child.disconnect();
  await exited;
  assert.ok(Date.now() - t < 5000, `ended ${Date.now() - t} ms after the channel closed`);
});

/**
 * The messages `child` (a reader) sends until its answer is whole: its size, then its parts
 * (see readProcess.ts's replyParts), with the answer put together. Ends early on a message in
 * another form, which it gives as `other`.
 */
function wholeAnswer(child, ms = 30000) {
  return new Promise((resolve, reject) => {
    const messages = [];
    let reply;
    let got = 0;
    const timer = setTimeout(() => reject(new Error(`no whole answer after ${ms} ms: ${JSON.stringify(messages.map((m) => Object.keys(m)))}`)), ms);
    child.on("message", (m) => {
      messages.push(m);
      if (Number.isInteger(m.replyBytes) && !reply) reply = new Uint8Array(m.replyBytes);
      else if (m.part instanceof Uint8Array && reply) reply.set(m.part, (got += m.part.byteLength) - m.part.byteLength);
      else {
        clearTimeout(timer);
        resolve({ messages, other: m });
        return;
      }
      if (reply && got === reply.length) {
        clearTimeout(timer);
        resolve({ messages, reply });
      }
    });
  });
}

test("the reader sends its answer in parts of 256 KB at most, so no read of the channel needs room for the whole answer", async () => {
  // Node 26.14 reads a channel into a buffer it keeps until a later read does not fit in it, and
  // on Windows makes that buffer as large as the message being read. An answer sent as one
  // message stayed in the host's memory, as large as the answer, after the file was open (CI,
  // Windows: 16 MB and 48 MB in the two tests above).
  const reader = path.join(repo, "dist", "workbookReader.js");
  const child = fork(reader, ["--sheet-editor-reader"], { serialization: "advanced", stdio: ["ignore", "ignore", "ignore", "ipc"], env: { ELECTRON_RUN_AS_NODE: "1" } });
  const exited = new Promise((r) => child.once("exit", r));
  const answer = wholeAnswer(child);
  child.send({ bytes: books.sharedForm("upperSI", 400), fileType: "xlsx", heapMb: 1024, replyMb: 16, deadlineMs: 60000 });
  const { messages, reply, other } = await answer;
  child.disconnect();
  await exited;
  // Not assert.equal: its error for an answer of a few MB takes gigabytes to make.
  assert.ok(other === undefined, `it sent ${JSON.stringify(Object.keys(other ?? {}))} where a part of its answer belongs`);
  assert.ok(reply.length > 3 * MB, `an answer of ${reply.length} bytes`);
  const largest = Math.max(...messages.map((m) => require("v8").serialize(m).length));
  assert.ok(largest <= 256 * 1024 + 64, `its largest message is ${largest} bytes`);
  assert.equal(messages.length, 1 + Math.ceil(reply.length / (256 * 1024)));
  const sent = wb.readerAnswer({ reply }, 16).sent;
  assert.ok(sent, "the parts make its answer");
  // The row of the formula and the 400 that share it.
  assert.equal(wb.receivedModel(sent, new Uint8Array(4)).sheets[0].cells.length, 401);
});

test("the host takes the answer's size, then its parts up to that size, and refuses parts in any other order", () => {
  const { serialize } = require("v8");
  const whole = serialize({ model: { fileType: "xls", sheets: [{ name: "S", cells: [["a"]], editable: true }] }, strings: [] });
  /** What the host makes of `messages`: the first answer, or undefined while it waits for more. */
  const take = (messages, replyMb = 1) => {
    const parts = wb.replyParts(replyMb);
    for (const m of messages) {
      const answer = parts(m);
      if (answer !== undefined) return answer;
    }
    return undefined;
  };
  const fine = take([{ replyBytes: whole.length }, { part: whole.subarray(0, 10) }, { part: whole.subarray(10) }]);
  assert.deepEqual(wb.receivedModel(fine.sent, new Uint8Array(4)).sheets[0].cells, [["a"]]);
  assert.equal(take([{ replyBytes: whole.length }, { part: whole.subarray(0, 10) }]), undefined, "not whole yet");
  assert.deepEqual(take([{ limit: "heap" }]), { limit: "heap" });
  const cases = {
    "not an object": [5],
    "the whole answer in one message": [{ reply: whole }],
    "a part before the size": [{ part: whole }],
    "a second size": [{ replyBytes: whole.length }, { replyBytes: whole.length }],
    "a size that is not a count": [{ replyBytes: 1.5 }],
    "a size of 0": [{ replyBytes: 0 }],
    "a part that is not bytes": [{ replyBytes: 4 }, { part: "abcd" }],
    "an empty part": [{ replyBytes: 4 }, { part: new Uint8Array(0) }],
    "parts past the size": [{ replyBytes: 4 }, { part: whole }],
  };
  for (const [what, messages] of Object.entries(cases)) assert.match(take(messages)?.error ?? "(taken)", UNREADABLE, what);
  // A size over the reply limit is refused when it is given, before the host makes room for it.
  assert.match(take([{ replyBytes: 3 * MB }]).error, /more than the reply limit/);
});

test("300 small reads in a row all read", async () => {
  const bytes = small();
  const failed = [];
  for (let i = 0; i < 300; i++) {
    try {
      const model = await wb.parseModel(bytes, "xlsx");
      if (model.sheets[0].cells[0][0] !== "1") failed.push(`read ${i}: ${model.sheets[0].cells[0][0]}`);
    } catch (err) {
      failed.push(`read ${i}: ${err.message}`);
    }
  }
  assert.deepEqual(failed, []);
  await settled(5000);
});

/** A copy of the real reader in a folder of its own, beside a stand-in for its thread that runs `thread`. */
function readerWithThread(name, thread) {
  const dir = path.join(childTmp, name);
  fs.mkdirSync(dir, { recursive: true });
  fs.copyFileSync(path.join(repo, "dist", "workbookReader.js"), path.join(dir, "workbookReader.js"));
  fs.writeFileSync(path.join(dir, "workbookReadThread.js"), thread);
  return path.join(dir, "workbookReader.js");
}

test("the reader ends at once when its channel closes, even inside a long call of V8's own", async () => {
  // A replace over 150,000,000 characters runs for seconds and cannot be interrupted; an exit
  // that waits for the thread would wait for it.
  const reader = readerWithThread("busy-builtin", 'const s = "a".repeat(150000000); s.replace(/a/g, "b"); require("worker_threads").parentPort.postMessage(new Uint8Array(1));');
  const child = fork(reader, ["--sheet-editor-reader"], { serialization: "advanced", stdio: ["ignore", "ignore", "ignore", "ipc"], env: { ELECTRON_RUN_AS_NODE: "1" } });
  const exited = new Promise((r) => child.once("exit", r));
  child.send({ bytes: small(), fileType: "xlsx", heapMb: 1024, replyMb: 8, deadlineMs: 60000 });
  await new Promise((r) => setTimeout(r, 1500));
  assert.equal(child.exitCode, null, "it is reading");
  const t = Date.now();
  child.disconnect();
  await exited;
  assert.ok(Date.now() - t < 3000, `ended ${Date.now() - t} ms after the channel closed`);
});

test("the reader ends itself at its deadline when the host neither closes the channel nor kills it", async () => {
  const reader = readerWithThread("endless", "for (;;) {}");
  const child = fork(reader, ["--sheet-editor-reader"], { serialization: "advanced", stdio: ["ignore", "ignore", "ignore", "ipc"], env: { ELECTRON_RUN_AS_NODE: "1" } });
  const exited = new Promise((r) => child.once("exit", r));
  const t = Date.now();
  child.send({ bytes: small(), fileType: "xlsx", heapMb: 256, replyMb: 8, deadlineMs: 1000 });
  const ended = await Promise.race([exited.then(() => true), new Promise((r) => setTimeout(() => r(false), 8000))]);
  if (!ended) child.kill("SIGKILL");
  assert.ok(ended, "it still ran 8 s after its 1 s deadline");
  assert.ok(Date.now() - t >= 900, `ended after ${Date.now() - t} ms`);
});

test("a killed child that does not exit holds up the next read for 5 s at most, and that is logged", async () => {
  assert.equal(wb.RELEASE_AFTER_KILL_MS, 5000);
  // A child that never answers, ignores the closed channel, and here survives its kill.
  const file = fakeReader("survivor.js", 'process.on("disconnect", () => {}); setInterval(() => {}, 1000);');
  const logged = [];
  const before = wb.setReadHooks({ kill: () => {}, releaseAfterKillMs: 300, log: (line) => logged.push(line) });
  let pid;
  try {
    const ac = new AbortController();
    const stuck = wb.parseModel(small(), "xlsx", { readerFile: file, signal: ac.signal });
    await new Promise((r) => setTimeout(r, 300));
    pid = wb.readState().pid;
    const next = wb.parseModel(small(), "xlsx");
    ac.abort();
    await assert.rejects(stuck, { name: "AbortError" });
    const t = Date.now();
    assert.equal((await next).sheets[0].cells[0][0], "1");
    assert.ok(Date.now() - t < 5000, `the next read ended ${Date.now() - t} ms later`);
    assert.ok(alive(pid), "the stand-in for a child that cannot be ended still runs");
    assert.equal(logged.length, 1);
    assert.match(logged[0], new RegExp(`^Sheet Editor: the workbook reader \\(process ${pid}\\) has not exited 300 ms after it was killed; the next read starts anyway\\.$`));
  } finally {
    wb.setReadHooks(before);
    if (pid && alive(pid)) process.kill(pid, "SIGKILL");
  }
  await gone(pid, 5000);
  await settled(5000);
});

test("the reader exits when its channel to the host closes, also in the middle of a read", async () => {
  const reader = path.join(repo, "dist", "workbookReader.js");
  const child = fork(reader, ["--sheet-editor-reader"], { serialization: "advanced", stdio: ["ignore", "ignore", "ignore", "ipc"], env: { ELECTRON_RUN_AS_NODE: "1" } });
  const exited = new Promise((r) => child.once("exit", r));
  child.send({ bytes: books.sharedForm("farCell"), fileType: "xlsx", heapMb: 512 });
  await new Promise((r) => setTimeout(r, 500));
  assert.ok(alive(child.pid), "it is reading");
  const t = Date.now();
  child.disconnect();
  await exited;
  assert.ok(Date.now() - t < 5000, `exited ${Date.now() - t} ms after the channel closed`);
  // Before its job, the same.
  const idle = fork(reader, ["--sheet-editor-reader"], { serialization: "advanced", stdio: ["ignore", "ignore", "ignore", "ipc"], env: { ELECTRON_RUN_AS_NODE: "1" } });
  const idleExit = new Promise((r) => idle.once("exit", r));
  await new Promise((r) => idle.once("spawn", r));
  idle.disconnect();
  await idleExit;
});

test("the reader does not outlive a host process that is killed while it reads", async () => {
  const input = path.join(childTmp, "far-host.xlsx");
  fs.writeFileSync(input, books.sharedForm("farCell"));
  const host = spawn(
    process.execPath,
    [
      "-e",
      `const wb = require(${JSON.stringify(path.join(repo, "dist", "workbook.js"))});
wb.parseModel(new Uint8Array(require("fs").readFileSync(${JSON.stringify(input)})), "xlsx", { timeoutMs: 60000 }).catch(() => {});
setTimeout(() => process.stdout.write(String(wb.readState().pid) + "\\n"), 500);`,
    ],
    { stdio: ["ignore", "pipe", "ignore"] },
  );
  const pid = Number(await new Promise((r) => host.stdout.once("data", (d) => r(String(d).trim()))));
  assert.ok(pid > 0 && alive(pid), "the reader runs");
  host.kill("SIGKILL");
  await gone(pid, 5000);
});

test("a reader that cannot start gives a plain error, and the next read still runs", async () => {
  await assert.rejects(wb.parseModel(small(), "xlsx", { readerFile: path.join(childTmp, "no-such-reader.js") }), {
    message: /^Sheet Editor could not start the reader for this file: its file .*no-such-reader\.js is missing\. The file is unchanged\.$/,
  });
  // One that dies before it answers.
  const file = fakeReader("dies.js", "process.exit(3);");
  await assert.rejects(wb.parseModel(small(), "xlsx", { readerFile: file }), { message: /its reader stopped \(exit code 3\) before it answered/ });
  await settled();
  assert.equal((await wb.parseModel(small(), "xlsx")).sheets[0].cells[0][0], "1");
});

test("in the editor: closing a document ends its read, VS Code's cancel ends an open, and the provider's stop ends any read", async () => {
  const sp = require("./helpers/sheet-provider");
  const provider = require(path.join(sp.tmp, "provider.js"));
  const s = await sp.open(small(), "small.xlsx");
  // A reload from disk that is still reading when the document closes.
  const reload = s.doc.loadFromDisk(books.sharedForm("farCell"), s.doc.changeStamp());
  await new Promise((r) => setTimeout(r, 200));
  const pid = sp.workbook.readState().pid;
  assert.ok(pid);
  s.close();
  s.doc.dispose();
  await assert.rejects(reload, { name: "AbortError" });
  await gone(pid, 5000);
  assert.equal(s.doc.model.sheets[0].cells[0][0], "1", "the model is the one opened");
  // An open that VS Code cancels (its editor closed while the file was read).
  const file = path.join(sp.tmp, "far-open.xlsx");
  fs.writeFileSync(file, books.sharedForm("farCell"));
  const listeners = [];
  const token = { isCancellationRequested: false, onCancellationRequested: (f) => (listeners.push(f), { dispose() {} }) };
  const opening = new provider.SheetEditorProvider({ extensionUri: sp.Uri.file(repo) }).openCustomDocument(sp.Uri.file(file), {}, token);
  await new Promise((r) => setTimeout(r, 200));
  const openPid = sp.workbook.readState().pid;
  for (const f of listeners) f();
  // VS Code is told the open was cancelled, which it does not show as an error.
  await assert.rejects(opening, sp.CancellationError);
  await gone(openPid, 5000);
  // The extension stopping.
  const late = new provider.SheetEditorProvider({ extensionUri: sp.Uri.file(repo) }).openCustomDocument(sp.Uri.file(file), {});
  await new Promise((r) => setTimeout(r, 200));
  const latePid = sp.workbook.readState().pid;
  provider.stopWorkbookReads();
  await assert.rejects(late, sp.CancellationError);
  await gone(latePid, 5000);
});

// ---------------------------------------------------------------------------- reads the user can see and cancel

/** Opens `file` through a new provider, as VS Code does, without waiting for it. */
function openInEditor(sp, file) {
  const provider = require(path.join(sp.tmp, "provider.js"));
  return new provider.SheetEditorProvider({ extensionUri: sp.Uri.file(repo) }).openCustomDocument(sp.Uri.file(file), {});
}
/** Waits, with real turns of the event loop, until `check()` holds, or fails after `ms`. */
async function until(check, ms, what) {
  const t = Date.now();
  while (!check()) {
    if (Date.now() - t > ms) assert.fail(`${what}: not after ${ms} ms`);
    await new Promise((r) => setImmediate(r));
  }
}

test("a read that runs or waits 2 s shows a notification with the file's name, what it waits for, and Cancel", async (t) => {
  const sp = require("./helpers/sheet-provider");
  sp.resetFake();
  await settled(5000, sp.workbook);
  const slow = path.join(sp.tmp, "slow-progress.xlsx");
  const quick = path.join(sp.tmp, "quick-progress.xlsx");
  fs.writeFileSync(slow, books.sharedForm("farCell"));
  fs.writeFileSync(quick, small());
  t.mock.timers.enable({ apis: ["setTimeout"] });
  let first, second;
  try {
    first = openInEditor(sp, slow);
    await until(() => sp.workbook.readState().running, 5000, "the first read runs");
    second = openInEditor(sp, quick);
    await until(() => sp.workbook.readState().waiting === 1, 5000, "the second read waits");
    t.mock.timers.tick(1999);
    assert.equal(sp.fake.progress.length, 0, "nothing before 2 s");
    t.mock.timers.tick(1);
    await until(() => sp.fake.progress.length === 2, 1000, "both notifications");
    const [running, waiting] = sp.fake.progress;
    assert.equal(running.title, 'Sheet Editor: "slow-progress.xlsx"');
    assert.equal(running.cancellable, true);
    assert.equal(running.location, 15);
    assert.deepEqual(running.messages, ["Reading the file."]);
    assert.equal(waiting.title, 'Sheet Editor: "quick-progress.xlsx"');
    assert.deepEqual(waiting.messages, ['Waiting for "slow-progress.xlsx" to be read first.']);
    // The first one cancelled: it opens as an editor that says so; the second reads, says so, and opens.
    running.cancel();
    assert.equal((await first).unread?.cancelled, true);
    const doc = await second;
    assert.equal(doc.model.sheets[0].cells[0][0], "1");
    assert.deepEqual(waiting.messages, ['Waiting for "slow-progress.xlsx" to be read first.', "Reading the file."]);
    await until(() => running.done && waiting.done, 1000, "the notifications close");
    // Neither keeps a listener on its Cancel button, through which it would keep the read.
    assert.deepEqual([running.listening(), waiting.listening()], [0, 0]);
  } finally {
    t.mock.timers.reset();
    sp.workbook.stopAllReads();
  }
  await settled(5000, sp.workbook);
  // A read that ends sooner shows none.
  sp.resetFake();
  t.mock.timers.enable({ apis: ["setTimeout"] });
  try {
    await openInEditor(sp, quick);
    t.mock.timers.tick(5000);
    assert.equal(sp.fake.progress.length, 0);
  } finally {
    t.mock.timers.reset();
  }
  assert.ok(!sp.fake.warnings.some((w) => !w.modal), "no message");
  await settled(5000, sp.workbook);
});

test("Cancel on a read that waits takes it out of the queue: it opens as a calm editor that says so, and the read ahead goes on", async () => {
  const sp = require("./helpers/sheet-provider");
  sp.resetFake();
  await settled(5000, sp.workbook);
  const blocker = sp.workbook.parseModel(books.sharedForm("farCell"), "xlsx", { name: "ahead.xlsx", timeoutMs: 30000 });
  const file = path.join(sp.tmp, "queued.xlsx");
  fs.writeFileSync(file, small());
  const opening = openInEditor(sp, file);
  await until(() => sp.fake.progress.length === 1, 5000, "the notification");
  assert.deepEqual(sp.fake.progress[0].messages, ['Waiting for "ahead.xlsx" to be read first.']);
  const ahead = sp.workbook.readState().pid;
  const t = Date.now();
  sp.fake.progress[0].cancel();
  // It opens as an editor that says the read was cancelled (test/open-unread.test.js).
  assert.equal((await opening).unread?.cancelled, true);
  assert.ok(Date.now() - t < 1000, `cancelled after ${Date.now() - t} ms`);
  assert.deepEqual(sp.workbook.readState(), { running: true, pid: ahead, waiting: 0 });
  assert.ok(!sp.fake.warnings.some((w) => !w.modal), JSON.stringify(sp.fake.warnings));
  sp.workbook.stopAllReads();
  await assert.rejects(blocker, { name: "AbortError" });
  await settled(5000, sp.workbook);
});

test("Cancel on a read that runs ends its child: it opens as a calm editor that says so", async () => {
  const sp = require("./helpers/sheet-provider");
  sp.resetFake();
  await settled(5000, sp.workbook);
  const file = path.join(sp.tmp, "running.xlsx");
  fs.writeFileSync(file, books.sharedForm("farCell"));
  const opening = openInEditor(sp, file);
  await until(() => sp.fake.progress.length === 1, 5000, "the notification");
  assert.deepEqual(sp.fake.progress[0].messages, ["Reading the file."]);
  const pid = sp.workbook.readState().pid;
  sp.fake.progress[0].cancel();
  assert.equal((await opening).unread?.cancelled, true);
  await gone(pid, 5000);
  await settled(5000, sp.workbook);
  assert.ok(!sp.fake.warnings.some((w) => !w.modal), JSON.stringify(sp.fake.warnings));
});

test("a version on disk that reaches a limit is read once, not again a second later, and the message says why", async () => {
  const sp = require("./helpers/sheet-provider");
  sp.resetFake();
  await settled(5000, sp.workbook);
  const s = await sp.open(small(), "limit-reload.xlsx");
  const watcher = sp.fake.watchers.find((w) => w.folder === path.dirname(s.file) && !w.disposed);
  try {
    sp.workbook.setReadLimits({ timeoutMs: 1000 });
    fs.writeFileSync(s.file, books.sharedForm("farCell"));
    watcher.change.fire(sp.Uri.file(s.file));
    await until(() => sp.fake.warnings.some((w) => !w.modal), 8000, "the message");
    // The refused read's child is gone; then another event for the same version, and time for a retry: no second read.
    await settled(5000, sp.workbook);
    watcher.change.fire(sp.Uri.file(s.file));
    const t = Date.now();
    while (Date.now() - t < 2500) {
      assert.equal(sp.workbook.readState().running, false, "no second read");
      await new Promise((r) => setTimeout(r, 20));
    }
  } finally {
    sp.workbook.setReadLimits(DEFAULTS);
  }
  const told = sp.fake.warnings.filter((w) => !w.modal).map((w) => w.message);
  assert.equal(told.length, 1, JSON.stringify(told));
  assert.match(
    told[0],
    /^"[a-z0-9]+-limit-reload\.xlsx" changed on disk, and Sheet Editor did not load the new version: it is too large or too complex to read here \(reading it took longer than 1 second\)\. The sheet shows the earlier version; saving asks before it replaces the file\.$/,
  );
  assert.equal(s.doc.model.sheets[0].cells[0][0], "1");
  s.close();
  s.doc.dispose();
});

test("a reload cancelled in its notification keeps the sheet as it was, says so in the status bar, and is not read again", async () => {
  const sp = require("./helpers/sheet-provider");
  sp.resetFake();
  await settled(5000, sp.workbook);
  const s = await sp.open(small(), "cancel-reload.xlsx");
  const watcher = sp.fake.watchers.find((w) => w.folder === path.dirname(s.file) && !w.disposed);
  fs.writeFileSync(s.file, books.sharedForm("farCell"));
  watcher.change.fire(sp.Uri.file(s.file));
  await until(() => sp.fake.progress.length === 1, 6000, "the notification");
  const pid = sp.workbook.readState().pid;
  sp.fake.progress[0].cancel();
  await gone(pid, 5000);
  await until(() => sp.fake.status.length > 0, 2000, "the status bar message");
  assert.match(sp.fake.status.at(-1), /^"[a-z0-9]+-cancel-reload\.xlsx" changed on disk; reading it was cancelled, so the sheet shows the earlier version\.$/);
  watcher.change.fire(sp.Uri.file(s.file));
  await new Promise((r) => setTimeout(r, 800));
  assert.equal(sp.workbook.readState().running, false, "not read again");
  assert.equal(s.doc.model.sheets[0].cells[0][0], "1");
  assert.ok(!sp.fake.warnings.some((w) => !w.modal), JSON.stringify(sp.fake.warnings));
  s.close();
  s.doc.dispose();
});

test("Load from Disk cancelled in its notification is quiet: no error message, and the edits are kept", async () => {
  const sp = require("./helpers/sheet-provider");
  sp.resetFake();
  await settled(5000, sp.workbook);
  const s = await sp.open(small(), "cancel-load.xlsx");
  const watcher = sp.fake.watchers.find((w) => w.folder === path.dirname(s.file) && !w.disposed);
  await s.edit(0, 0, 0, "mine");
  sp.fake.toastAnswers.push("Load from Disk");
  fs.writeFileSync(s.file, books.sharedForm("farCell"));
  watcher.change.fire(sp.Uri.file(s.file));
  await until(() => sp.fake.progress.length === 1, 8000, "the notification");
  const pid = sp.workbook.readState().pid;
  sp.fake.progress[0].cancel();
  await gone(pid, 5000);
  await new Promise((r) => setTimeout(r, 500));
  const told = sp.fake.warnings.filter((w) => !/you have unsaved edits/.test(w.message)).map((w) => w.message);
  assert.deepEqual(told, [], "no message after the question");
  assert.equal(s.doc.model.sheets[0].cells[0][0], "mine");
  assert.equal(s.doc.isDirty, true);
  s.close();
  s.doc.dispose();
});

test("a new version on disk refused for want of free memory says how to read it again", async () => {
  const sp = require("./helpers/sheet-provider");
  sp.resetFake();
  await settled(5000, sp.workbook);
  const s = await sp.open(small(), "short-reload.xlsx");
  const watcher = sp.fake.watchers.find((w) => w.folder === path.dirname(s.file) && !w.disposed);
  // A reader that reaches its heap limit at once, as one that needs more than the memory free
  // would: the reads of this provider fork the reader in its folder.
  const reader = path.join(sp.tmp, "workbookReader.js");
  const real = fs.readFileSync(reader);
  fs.writeFileSync(reader, 'process.once("message", () => process.send({ limit: "heap" }));');
  try {
    sp.workbook.setReadLimits({ memory: machine(1800) });
    fs.writeFileSync(s.file, books.sharedForm("upperSI", 10));
    watcher.change.fire(sp.Uri.file(s.file));
    await until(() => sp.fake.warnings.some((w) => !w.modal), 8000, "the message");
  } finally {
    fs.writeFileSync(reader, real);
    sp.workbook.setReadLimits(DEFAULTS);
  }
  const told = sp.fake.warnings.map((w) => w.message);
  assert.equal(told.length, 1, JSON.stringify(told));
  assert.match(told[0], /needs more memory than is free right now\..* The sheet shows the earlier version; saving asks before it replaces the file\. To read it once more memory is free, close the file and open it again\.$/);
  assert.doesNotMatch(told[0], /Revert/, "File: Revert of a clean sheet does not read the file again");
  assert.equal(s.doc.model.sheets[0].cells[0][0], "1");
  await settled(5000, sp.workbook);
  s.close();
  s.doc.dispose();
});
