// Fix round 2, item A: SheetJS reads in a child process with a heap limit and a time limit
// (src/sheet/readProcess.ts). Round 1 counted shared formula text before the read; the review
// got past that count four ways, held the process for 172 s with an 8 KB file, and reached
// the same growth through .xls and .xlsb, which had no count. Every workbook here is built in
// the test (test/helpers/hostile-books.js). The first tests open the file through the editor
// in a new process with small limits, as the extension host would, and measure that process:
// the file is refused with the plain message, within the time limit, while the host's timers
// keep running and the host itself does not grow. The others follow the child's life.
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
 * long the open took; how often a 10 ms timer of that process ran meanwhile; how far its heap
 * grew, and how far its peak memory (VmHWM) rose. A process still busy after `wait` ms is
 * ended, and says so.
 */
function openFresh(bytes, name, wait = 60000) {
  const input = path.join(childTmp, `input-${process.hrtime.bigint()}`);
  fs.writeFileSync(input, bytes);
  const script = `
const fs = require("fs");
const sp = require(${JSON.stringify(path.join(__dirname, "helpers", "sheet-provider.js"))});
if (sp.workbook.setReadLimits) sp.workbook.setReadLimits(${JSON.stringify(LIMITS)});
const bytes = new Uint8Array(fs.readFileSync(${JSON.stringify(input)}));
const mb = (field) => Number(new RegExp(field + ":\\\\s+(\\\\d+) kB").exec(fs.readFileSync("/proc/self/status", "utf8"))[1]) / 1024;
global.gc();
const rss0 = mb("VmRSS");
const heap0 = process.memoryUsage().heapUsed;
let ticks = 0;
const timer = setInterval(() => ticks++, 10);
const t0 = Date.now();
(async () => {
  let error;
  let opened = false;
  try {
    const s = await sp.open(bytes, ${JSON.stringify(name)});
    opened = true;
    s.close();
    s.doc.dispose();
  } catch (e) {
    error = e instanceof Error ? e.message : String(e);
  }
  const ms = Date.now() - t0;
  const counted = ticks;
  clearInterval(timer);
  const peakGrewMb = mb("VmHWM") - rss0;
  global.gc();
  const heapGrewMb = (process.memoryUsage().heapUsed - heap0) / 1048576;
  process.stdout.write(JSON.stringify({ error, opened, ms, ticks: counted, heapGrewMb, peakGrewMb }));
  sp.cleanup();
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
  // The host's timer ran while the child read: at least a quarter of the ticks it could have.
  assert.ok(got.ticks >= got.ms / 40, `${name}: the host's 10 ms timer ran ${got.ticks} times in ${got.ms} ms`);
  // The memory the read takes is the child's: the host neither builds the model nor holds SheetJS's work.
  assert.ok(got.heapGrewMb < 32, `${name}: the host's heap grew by ${Math.round(got.heapGrewMb)} MB`);
  assert.ok(got.peakGrewMb < 100, `${name}: the host's peak memory rose by ${Math.round(got.peakGrewMb)} MB`);
}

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
  await assert.rejects(sp.open(new Uint8Array(XLSX.CFB.write(cfb, { type: "buffer" })), "locked.xlsx"), { message: "File is password-protected" });
});

// ---------------------------------------------------------------------------- limits

const wb = require(path.join(repo, "dist", "workbook.js"));
const limitsTs = require("./helpers/bundle.js").loadTs("src/sheet/limits.ts");
const MB = 1024 * 1024;
const DEFAULTS = { heapMb: undefined, timeoutMs: limitsTs.READ_TIME_MS, freeMb: () => Math.floor(os.freemem() / MB) };
const small = () => books.xlsxWith('<sheetData><row r="1"><c r="A1"><v>1</v></c></row></sheetData>');
/** Resolves once no read's child is running or waiting, or fails after `ms`. */
async function settled(ms = 3000) {
  const t = Date.now();
  while (wb.readState().running || wb.readState().waiting) {
    if (Date.now() - t > ms) assert.fail(`a read is still ${JSON.stringify(wb.readState())} after ${ms} ms`);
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
  fs.writeFileSync(file, `const { serialize } = require("v8");\nconst answer = (model) => process.send({ reply: serialize({ model }) });\nprocess.once("message", (job) => { ${body} });`);
  return file;
}

test("the heap limit is half the free memory, at least 1,024 MB and at most 3,072 MB, and the time limit 120 s", () => {
  assert.equal(limitsTs.READ_HEAP_MIN_MB, 1024);
  assert.equal(limitsTs.READ_HEAP_MAX_MB, 3072);
  assert.equal(limitsTs.READ_TIME_MS, 120000);
  for (const [free, heap] of [[500, 1024], [2048, 1024], [3072, 1536], [4097, 2048], [6144, 3072], [16384, 3072]]) assert.equal(wb.readHeapMb(free), heap, `${free} MB free`);
  // Read when the read starts, from os.freemem() unless a test gives its own.
  try {
    wb.setReadLimits({ freeMb: () => 3072 });
    assert.deepEqual(wb.readLimits(), { heapMb: 1536, timeoutMs: 120000, freeMb: 3072, short: true });
    wb.setReadLimits({ freeMb: () => 9000 });
    assert.deepEqual(wb.readLimits(), { heapMb: 3072, timeoutMs: 120000, freeMb: 9000, short: false });
  } finally {
    wb.setReadLimits(DEFAULTS);
  }
});

test("the child gets the heap limit, the reader's own folder, and none of the host's environment but what Node needs", async () => {
  const file = fakeReader(
    "show.js",
    'answer({ fileType: "xls", sheets: [], seen: { execArgv: process.execArgv, argv: process.argv.slice(2), env: { ...process.env }, cwd: process.cwd(), heapMb: job.heapMb } });',
  );
  const before = process.env.NODE_OPTIONS;
  process.env.NODE_OPTIONS = "--max-old-space-size=99";
  process.env.SHEET_EDITOR_TEST_SECRET = "host only";
  let got;
  try {
    wb.setReadLimits({ freeMb: () => 3000 });
    got = await wb.parseModel(small(), "xls", { readerFile: file });
  } finally {
    wb.setReadLimits(DEFAULTS);
    if (before === undefined) delete process.env.NODE_OPTIONS;
    else process.env.NODE_OPTIONS = before;
    delete process.env.SHEET_EDITOR_TEST_SECRET;
  }
  assert.deepEqual(got.seen.execArgv, ["--max-old-space-size=1500"]);
  assert.equal(got.seen.heapMb, 1500);
  assert.deepEqual(got.seen.argv, ["--sheet-editor-reader"]);
  assert.equal(got.seen.cwd, fs.realpathSync(childTmp));
  const env = Object.keys(got.seen.env).filter((k) => !k.startsWith("NODE_CHANNEL_"));
  assert.deepEqual(env.filter((k) => k !== "TZ" && k !== "SystemRoot"), ["ELECTRON_RUN_AS_NODE"]);
  assert.equal(got.seen.env.ELECTRON_RUN_AS_NODE, "1");
  await settled();
});

test("short of free memory, a file that needs more is refused with a message that says why", async () => {
  // 917 KB of shared formulas that need more than 1,024 MB to read.
  try {
    wb.setReadLimits({ freeMb: () => 1800 });
    await assert.rejects(wb.parseModel(books.sharedForm("upperSI", 200000), "xlsx", { name: "big.xlsx" }), {
      message:
        'Sheet Editor cannot open "big.xlsx": reading it needs more memory than is free right now. It used more than 1,024 MB, ' +
        "the most a read may use while 1,800 MB are free. Close other programs and open it again. The file is unchanged.",
    });
  } finally {
    wb.setReadLimits(DEFAULTS);
  }
  await settled();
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
  await gone(pid, 1000);
  await settled(1000);
  assert.ok(Date.now() - t < 1000, `ended after ${Date.now() - t} ms`);
  const before = new AbortController();
  before.abort();
  await assert.rejects(wb.parseModel(small(), "xlsx", { signal: before.signal }), { name: "AbortError" });
  assert.deepEqual(wb.readState(), { running: false, pid: undefined, waiting: 0 });
});

test("the time limit kills the child", async () => {
  const reading = wb.parseModel(books.sharedForm("farCell"), "xlsx", { timeoutMs: 1000, name: "far.xlsx" });
  const pid = wb.readState().pid;
  await assert.rejects(reading, { message: /^Sheet Editor cannot open "far\.xlsx": it is too large or too complex to read here \(reading it took longer than 1 second\)\./ });
  await gone(pid, 1000);
  await settled(1000);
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
  await gone(pid, 1000);
  await settled(1000);
});

test("a child that does not exit after it answered is killed", async () => {
  // It answers, then ignores the closed channel and keeps running.
  const file = fakeReader("stubborn.js", 'process.on("disconnect", () => {}); setInterval(() => {}, 1000); answer({ fileType: "xls", sheets: [] });');
  const reading = wb.parseModel(small(), "xls", { readerFile: file });
  const pid = wb.readState().pid;
  assert.deepEqual((await reading).sheets, []);
  assert.ok(alive(pid), "it still runs right after its answer");
  await gone(pid, 4000);
  await settled(1000);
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
  assert.ok(Date.now() - t < 1000, `exited ${Date.now() - t} ms after the channel closed`);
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
  await gone(pid, 2000);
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
  const reload = s.doc.loadFromDisk(books.sharedForm("farCell"), s.doc.currentEditId());
  await new Promise((r) => setTimeout(r, 200));
  const pid = sp.workbook.readState().pid;
  assert.ok(pid);
  s.close();
  s.doc.dispose();
  await assert.rejects(reload, { name: "AbortError" });
  await gone(pid, 1000);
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
  await assert.rejects(opening, { name: "AbortError" });
  await gone(openPid, 1000);
  // The extension stopping.
  const late = new provider.SheetEditorProvider({ extensionUri: sp.Uri.file(repo) }).openCustomDocument(sp.Uri.file(file), {});
  await new Promise((r) => setTimeout(r, 200));
  const latePid = sp.workbook.readState().pid;
  provider.stopWorkbookReads();
  await assert.rejects(late, { name: "AbortError" });
  await gone(latePid, 1000);
});
