// The queue of workbook reads (src/sheet/readProcess.ts): one read runs at a time, the others
// wait in order. Each read here uses a stand-in reader script that answers after a while.
const { test } = require("node:test");
const assert = require("node:assert/strict");
const fs = require("fs");
const os = require("os");
const path = require("path");
const cp = require("child_process");
const wb = require("../dist/workbook.js");

const dir = fs.mkdtempSync(path.join(os.tmpdir(), "sve-read-queue-"));
// Windows does not remove a folder whose script a process still runs: first the reads end.
test.after(async () => {
  wb.stopAllReads();
  for (let i = 0; i < 500 && (wb.readState().running || wb.readState().waiting); i++) await wait(10);
  fs.rmSync(dir, { recursive: true, force: true, maxRetries: 10, retryDelay: 100 });
});
const wait = (ms) => new Promise((r) => setTimeout(r, ms));

/** A reader script that answers with an error after `ms` milliseconds. */
function slowReader(ms) {
  const file = path.join(dir, `slow-${ms}.js`);
  fs.writeFileSync(
    file,
    `const { serialize } = require("v8");
process.once("message", () => setTimeout(() => { const reply = serialize({ error: "done" }); process.send({ replyBytes: reply.length }); process.send({ part: reply }); }, ${ms}));`,
  );
  return file;
}

async function readsDone() {
  for (let t = Date.now(); (wb.readState().running || wb.readState().waiting) && Date.now() - t < 10000; ) await wait(10);
}

test("a read whose own start aborts it starts no child", async () => {
  await readsDone();
  const fork = cp.fork;
  let forks = 0;
  cp.fork = (...args) => (forks++, fork(...args));
  try {
    const stop = new AbortController();
    const reading = wb.parseModel(new Uint8Array([1, 2, 3]), "xls", {
      signal: stop.signal,
      readerFile: slowReader(100),
      // Told as the read starts, and aborts it there and then.
      onState: (state) => state === "reading" && stop.abort(),
    });
    await assert.rejects(reading, { name: "AbortError" });
    await wait(300);
    assert.equal(forks, 0, "no child for a read that ended before it started");
    assert.deepEqual(wb.readState(), { running: false, pid: undefined, waiting: 0 });
  } finally {
    cp.fork = fork;
  }
});

test("a waiting read replaced by a newer one of the same document keeps its place in the queue", async () => {
  await readsDone();
  const order = [];
  const read = (name, extra = {}) =>
    wb
      .parseModel(new Uint8Array([1, 2, 3]), "xls", { name, readerFile: slowReader(200), onState: (s) => s === "reading" && order.push(name), ...extra })
      .catch((err) => err);
  const first = read("running");
  // A waits behind it, then B and C.
  const slot = {};
  const stopA = new AbortController();
  const a1 = read("A1", { signal: stopA.signal, slot });
  const b = read("B");
  const c = read("C");
  await wait(20);
  // A newer version of A's file: its waiting read is replaced.
  stopA.abort();
  const a2 = read("A2", { slot });
  await Promise.all([first, a1, b, c, a2]);
  assert.deepEqual(order, ["running", "A2", "B", "C"]);
});
