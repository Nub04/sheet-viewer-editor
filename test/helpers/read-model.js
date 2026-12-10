// Reading files into models in tests. The extension reads every file SheetJS reads in a child
// process (src/sheet/readProcess.ts), so its parseModel returns a promise. readModel gives the
// model at once: it reads in this process, with the reader the child runs
// (dist/workbookReadThread.js), and records each file it reads so. After the test file, each
// recorded file is read again both ways, in this process and in one other process for all of
// them (helpers/batch-reader.js), whose answers the extension's own code takes in, and the two
// models must be equal, or both reads must fail with the same message. sameModel does the same
// for one file through the extension's own child process.
const path = require("path");
const assert = require("node:assert/strict");
const { fork } = require("child_process");
const { after } = require("node:test");

const dist = path.join(__dirname, "..", "..", "dist");
const wb = require(path.join(dist, "workbook.js"));
const reader = require(path.join(dist, "workbookReadThread.js"));

/** The model of `bytes` as the extension reads it, read in this process. */
function readInProcess(bytes, fileType) {
  const own = wb.parseOwnFormat(bytes, fileType);
  if (own) return own;
  const backup = wb.backupParts(bytes, fileType);
  const model = reader.readWorkbook(backup ? backup.packageBytes : bytes, fileType);
  // As the extension host does when the model arrives (see receivedModel).
  if (model.xlsx) model.xlsx.snapshot = wb.snapshotOf(model.sheets);
  if (["ods", "xls", "xlsb"].includes(model.fileType) && model.sheets.some((s) => Object.keys(s.fc ?? {}).length > 0)) model.openedCells = wb.snapshotOf(model.sheets);
  return backup ? wb.restoredBackup(model, backup.saved) : model;
}

const recorded = [];
const seen = new Set();

/** readInProcess, recording the file when SheetJS reads it, for the check after the tests. */
function readModel(bytes, fileType) {
  if (fileType !== "csv" && fileType !== "tsv" && fileType !== "mat") {
    const key = `${fileType}:${bytes.length}:${Buffer.from(bytes.buffer, bytes.byteOffset, bytes.byteLength).toString("base64").slice(0, 64)}`;
    const copy = Uint8Array.from(bytes);
    if (!seen.has(key) || !recorded.some((r) => r.fileType === fileType && Buffer.compare(r.bytes, copy) === 0)) {
      seen.add(key);
      recorded.push({ bytes: copy, fileType });
    }
  }
  return readInProcess(bytes, fileType);
}

function outcome(read) {
  try {
    return { model: read() };
  } catch (err) {
    return { error: err.message };
  }
}

/** The path of the first place `a` and `b` differ, for the message. */
function firstDifference(a, b, at = "") {
  if (Object.is(a, b)) return undefined;
  if (typeof a !== "object" || typeof b !== "object" || a === null || b === null) return `${at} (${String(a).slice(0, 40)} / ${String(b).slice(0, 40)})`;
  if (Object.getPrototypeOf(a) !== Object.getPrototypeOf(b)) return `${at} (prototype ${a.constructor?.name} / ${b.constructor?.name})`;
  if (a instanceof Map) return firstDifference([...a], [...b], `${at}<map>`);
  const keys = new Set([...Object.keys(a), ...Object.keys(b)]);
  for (const k of keys) {
    if (!(k in a) || !(k in b)) return `${at}.${k} (only in ${k in a ? "the child's" : "this process's"})`;
    const d = firstDifference(a[k], b[k], `${at}.${k}`);
    if (d) return d;
  }
  return undefined;
}

/** Reads `bytes` in this process and through the child process, and asserts the two give the same model or the same error. */
async function sameModel(bytes, fileType, options) {
  const here = outcome(() => readInProcess(bytes, fileType));
  let there;
  try {
    there = { model: await wb.parseModel(bytes, fileType, options) };
  } catch (err) {
    there = { error: err.message };
  }
  try {
    assert.deepStrictEqual(there, here);
  } catch {
    assert.fail(`${fileType} of ${bytes.length} bytes read through the child process differs from the read in this process at ${firstDifference(there, here)}`);
  }
}

/** Reads each of `files` in this process and in one other process, and asserts the two give the same model or the same error. */
async function sameModels(files) {
  if (files.length === 0) return;
  const child = fork(path.join(__dirname, "batch-reader.js"), [], { serialization: "advanced", stdio: ["ignore", "inherit", "inherit", "ipc"] });
  const replyMb = wb.readLimits().replyMb;
  try {
    for (const { bytes, fileType } of files) {
      const here = outcome(() => readInProcess(bytes, fileType));
      // What parseModel does with the answer of its child. A damaged backup ends there, before any read.
      let backup;
      const unpacked = outcome(() => (backup = wb.backupParts(bytes, fileType)));
      if (unpacked.error !== undefined) {
        assert.deepStrictEqual({ error: unpacked.error }, here, `${fileType} of ${bytes.length} bytes: a backup refused in one reading only`);
        continue;
      }
      const source = backup ? backup.packageBytes : bytes;
      const answer = await new Promise((resolve, reject) => {
        const take = wb.replyParts(replyMb);
        const listener = (message) => {
          const whole = take(message);
          if (whole === undefined) return;
          child.off("message", listener);
          resolve(whole);
        };
        child.on("message", listener);
        child.send({ bytes: source, fileType, replyMb }, (err) => err && reject(err));
      });
      const there = outcome(() => {
        if (answer.error !== undefined) throw new Error(answer.error);
        if (answer.limit) throw new Error(`the ${answer.limit} limit`);
        const model = wb.receivedModel(answer.sent, source);
        return backup ? wb.restoredBackup(model, backup.saved) : model;
      });
      try {
        assert.deepStrictEqual(there, here);
      } catch {
        assert.fail(`${fileType} of ${bytes.length} bytes read in another process differs from the read in this process at ${firstDifference(there, here)}`);
      }
    }
  } finally {
    child.disconnect();
  }
}

after(() => sameModels(recorded.splice(0)));

module.exports = { readModel, readInProcess, sameModel, sameModels };
