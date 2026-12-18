// What it costs the extension host to check and unpack the reader's answer (readerAnswer in
// src/sheet/readProcess.ts, receivedModel in src/sheet/workbook.ts), measured on the answers
// these tests build: a refused one at most 2 seconds and a peak rise of at most 10 times its
// size plus 16 MB (assertRefusedCheaply). That is what these answers cost, not a bound for any
// answer: the check is of the shape the reader sends, not a defence against a reader that was
// taken over. Each case runs in a new process, which measures its own time and peak memory.
const { test } = require("node:test");
const assert = require("node:assert/strict");
const fs = require("fs");
const os = require("os");
const path = require("path");
const { execFile } = require("child_process");

const repo = path.join(__dirname, "..");
const MB = 1024 * 1024;
const childTmp = fs.mkdtempSync(path.join(os.tmpdir(), "sve-answer-cost-"));
process.on("exit", () => fs.rmSync(childTmp, { recursive: true, force: true }));

/**
 * In a new process: builds the answer `build` gives (source of a function of v8.serialize that
 * returns the bytes), then takes it as the host does (readerAnswer, then receivedModel when it
 * holds a model). Gives the answer's size, what the host made of it, the time that took and
 * how far the process's peak memory rose from just before.
 */
function take(build) {
  const script = `
const v8 = require("v8");
const wb = require(${JSON.stringify(path.join(repo, "dist", "workbook.js"))});
const { watchMemory } = require(${JSON.stringify(path.join(__dirname, "helpers", "memory-watch.js"))});
(async () => {
  let bytes = new Uint8Array((${build})(v8.serialize));
  global.gc();
  const memory = await watchMemory();
  const t = process.hrtime.bigint();
  let result;
  try {
    const answer = wb.readerAnswer({ reply: bytes }, 256);
    if (answer.sent) {
      const model = wb.receivedModel(answer.sent, new Uint8Array(0));
      result = "taken: " + model.sheets.length + " sheets";
    } else result = answer.error ?? answer.limit;
  } catch (err) {
    result = "threw: " + (err instanceof Error ? err.message : String(err));
  }
  const ms = Number(process.hrtime.bigint() - t) / 1e6;
  const peakGrewMb = memory.peakGrewMb();
  await memory.stop();
  process.stdout.write(JSON.stringify({ bytes: bytes.byteLength, result, ms, peakGrewMb }));
  process.exit(0);
})();`;
  return new Promise((resolve) => {
    execFile(process.execPath, ["--expose-gc", "--max-old-space-size=1024", "-e", script], { cwd: childTmp, encoding: "utf8", timeout: 120000, maxBuffer: 1 << 20 }, (err, stdout, stderr) => {
      if (err && !stdout) resolve({ ended: `${String(err.message).slice(0, 200)} ${String(stderr).slice(-300)}` });
      else resolve(JSON.parse(stdout));
    });
  });
}

/**
 * Checks that `got` was refused with the plain message, at a cost of at most `timesSize` times
 * its size in memory (plus 16 MB for the process) and `ms` milliseconds. Measured: up to about
 * 5 times on Linux and 8 on Windows, nearly all of it v8.deserialize itself (an answer of
 * 4,194,304 references to one object raised the peak by 40 MB on Linux and 64 MB on Windows,
 * for 8 MB).
 */
function assertRefusedCheaply(t, got, { timesSize = 10, ms = 2000 } = {}) {
  t.diagnostic(`${got.bytes} bytes: ${got.result}; ${Math.round(got.ms)} ms; peak rose by ${Math.round(got.peakGrewMb)} MB`);
  assert.equal(got.ended, undefined, got.ended);
  assert.match(got.result, /^Sheet Editor could not read this file: its reader's answer could not be read \(.+\)\.$/, got.result);
  assert.ok(got.peakGrewMb < (timesSize * got.bytes) / MB + 16, `the peak rose by ${Math.round(got.peakGrewMb)} MB for an answer of ${Math.round(got.bytes / MB)} MB`);
  assert.ok(got.ms < ms, `${Math.round(got.ms)} ms`);
}

test("a boxed String in the answer is refused before its characters become keys", async (t) => {
  // Object.keys of a boxed String gives one key per character: 16,000,000 keys for 16 MB.
  for (const where of ["junk: big", "strings: [big]", "model: { fileType: 'xlsx', sheets: [{ name: 'S', cells: [[big]], editable: true }] }"]) {
    const got = await take(`(serialize) => { const big = new String("a".repeat(16 * 1024 * 1024)); return serialize({ model: { fileType: "xlsx", sheets: [{ name: "S", cells: [[""]], editable: true }] }, strings: [], ${where} }); }`);
    assertRefusedCheaply(t, got);
  }
});

test("typed arrays reached from many places are refused: kept cells shared by 30 sheets", async (t) => {
  // Deserializing keeps identity, so 30 sheets can point at the same two 4 MB arrays for the
  // bytes of one; receivedModel copied them once for each sheet (240 MB).
  const got = await take(`(serialize) => {
    const K = { width: 1, textAt: new Uint32Array(0), text: [], valueAt: new Uint32Array(0), valueText: [], value: new Float64Array(0),
      format: new Uint16Array(0), formats: [""], formulaAt: new Uint32Array(1024 * 1024), formulaFormat: new Uint32Array(1024 * 1024) };
    const sheets = [];
    for (let i = 0; i < 30; i++) sheets.push({ name: "S" + i, cells: [], editable: true, kept: K });
    return serialize({ model: { fileType: "xlsx", sheets }, strings: [] });
  }`);
  assertRefusedCheaply(t, got);
});

test("a long list of references to one object is refused without a walk as wide as the list", async (t) => {
  // 4,194,304 references to one {}: 2 bytes each. The walk pushed each one on its own stack.
  for (const where of ["other: refs", "model: { fileType: 'xls', sheets: [{ name: 'S', cells: refs, editable: true }] }", "model: { fileType: 'xls', sheets: refs }"]) {
    const got = await take(`(serialize) => {
      const refs = new Array(4 * 1024 * 1024).fill({});
      return serialize({ model: { fileType: "xls", sheets: [] }, strings: [], ${where} });
    }`);
    assertRefusedCheaply(t, got);
  }
});

test("rows that are one list reached many times are refused: the reader sends no list twice", async (t) => {
  // 4,194,304 references to one row, at 2 bytes each where a row of its own takes more. Taken,
  // the row empty and the model an .xlsx (whose opened copy copies each row), they raised the
  // peak by 249 MB for 8 MB, and an edit to one row would have changed them all.
  for (const row of ["[]", '["a", "b"]']) {
    const got = await take(`(serialize) => serialize({ model: { fileType: "xlsx", sheets: [{ name: "S", cells: new Array(4 * 1024 * 1024).fill(${row}), editable: true }],
      xlsx: { fileType: "xlsx", bytes: new Uint8Array(0), sheetNames: ["S"], sheetParts: [], workbookPart: "", snapshot: [], formulas: [new Map()] } }, strings: [] })`);
    assertRefusedCheaply(t, got);
    assert.match(got.result, /\(it holds one list or object in more than one place\)/);
  }
});

test("values v8 carries that the reader never sends are refused with the plain message", () => {
  const v8 = require("v8");
  const wb = require(path.join(repo, "dist", "workbook.js"));
  const sheet = (extra) => ({ model: { fileType: "xlsx", sheets: [{ name: "S", cells: [["a"]], editable: true, ...extra }] }, strings: [] });
  const withOwnProto = sheet({});
  Object.defineProperty(withOwnProto.model.sheets[0], "__proto__", { value: { x: 1 }, enumerable: true });
  const cases = {
    "a Date as a cell": sheet({ cells: [[new Date(0)]] }),
    "a RegExp as a name": { model: { fileType: "xlsx", sheets: [{ name: /x/, cells: [["a"]], editable: true }] }, strings: [] },
    "a Set of sheets": { model: { fileType: "xlsx", sheets: new Set([1]) }, strings: [] },
    "a boxed number as a width": sheet({ kept: { width: new Number(1), textAt: new Uint32Array(0), text: [], valueAt: new Uint32Array(0), valueText: [], value: new Float64Array(0), format: new Uint16Array(0), formats: [], formulaAt: new Uint32Array(0), formulaFormat: new Uint16Array(0) } }),
    "an ArrayBuffer as kept positions": sheet({ kept: { width: 1, textAt: new ArrayBuffer(4), text: [], valueAt: new Uint32Array(0), valueText: [], value: new Float64Array(0), format: new Uint16Array(0), formats: [], formulaAt: new Uint32Array(0), formulaFormat: new Uint16Array(0) } }),
    "an own __proto__ key on a sheet": withOwnProto,
    "a Map as a formula cache entry's value": sheet({ fc: { "0:0": ["=1", new Map()] } }),
    "an object as a formula cache entry's formula": sheet({ fc: { "0:0": [{}, 1] } }),
    "a list as a cell": sheet({ cells: [[["a"]]] }),
  };
  for (const [what, answer] of Object.entries(cases)) {
    const got = wb.readerAnswer({ reply: new Uint8Array(v8.serialize(answer)) }, 256);
    assert.match(got.error ?? "taken", /^Sheet Editor could not read this file: its reader's answer could not be read \(.+\)\.$/, what);
  }
});

test("an honest answer of 2,000,000 cells is taken, at a cost near what deserializing it costs", async (t) => {
  const got = await take(`(serialize) => {
    const cells = [];
    for (let r = 0; r < 100000; r++) { const row = []; for (let c = 0; c < 20; c++) row.push("v" + ((r * 20 + c) % 1000)); cells.push(row); }
    return serialize({ model: { fileType: "xlsx", sheets: [{ name: "S", cells, editable: true, fc: {} }] }, strings: [] });
  }`);
  t.diagnostic(`${got.bytes} bytes: ${got.result}; ${Math.round(got.ms)} ms; peak rose by ${Math.round(got.peakGrewMb)} MB`);
  assert.equal(got.result, "taken: 1 sheets");
  // The model itself: 100,000 lists and 2,000,000 strings. Measured here: v8.deserialize alone
  // raised the peak by 106 MB for this 12 MB answer, and took 71 ms; checking and unpacking
  // took about 105 ms in all and the peak rose by 108 to 113 MB.
  assert.ok(got.peakGrewMb < (10 * got.bytes) / MB + 16, `the peak rose by ${Math.round(got.peakGrewMb)} MB`);
  assert.ok(got.ms < 2000, `${Math.round(got.ms)} ms`);
});

test("each field the host takes from the reader has its type and range checked: a wrong one refuses the answer", () => {
  const v8 = require("v8");
  const wb = require(path.join(repo, "dist", "workbook.js"));
  const kept = (over) => ({ width: 2, textAt: new Uint32Array([1]), text: ["007"], valueAt: new Uint32Array(0), valueText: [], value: new Float64Array(0), format: new Uint16Array(0), formats: [""], formulaAt: new Uint32Array(0), formulaFormat: new Uint16Array(0), ...over });
  const xlsx = (over) => ({ fileType: "xlsx", bytes: new Uint8Array(0), sheetNames: ["S"], sheetParts: ["xl/worksheets/sheet1.xml"], workbookPart: "xl/workbook.xml", layoutError: undefined, snapshot: [], formulas: [new Map()], ...over });
  const answer = (model) => ({ model: { fileType: "xlsx", sheets: [{ name: "S", cells: [["=1", "007"]], editable: true, fc: { "0:0": [null, 1] } }], ...model }, strings: [] });
  const take = (a) => {
    const got = wb.readerAnswer({ reply: new Uint8Array(v8.serialize(a)) }, 256);
    if (got.error) return got.error;
    try {
      wb.receivedModel(got.sent, new Uint8Array(0));
      return "taken";
    } catch (err) {
      return err.message;
    }
  };
  // What an honest reader sends is taken.
  assert.equal(take(answer({ names: [{ Name: "n", Ref: "S!$A$1", Sheet: 0 }], xlsx: xlsx() })), "taken");
  // A name local to a sheet the workbook does not have (a damaged file) is kept, to be written back.
  assert.equal(take(answer({ names: [{ Name: "n", Ref: "S!$A$1", Sheet: 5 }] })), "taken");
  const withKept = (k) => {
    const a = answer({});
    a.model.sheets[0].kept = kept(k);
    return a;
  };
  assert.equal(take(withKept({})), "taken");
  const cases = {
    "a defined name's sheet 1e300": answer({ names: [{ Name: "n", Ref: "S!$A$1", Sheet: 1e300 }] }),
    "a defined name's sheet -5": answer({ names: [{ Name: "n", Ref: "S!$A$1", Sheet: -5 }] }),
    "a formula text that is a Map value of another kind": answer({ xlsx: xlsx({ formulas: [new Map([["0:0", { a: 1 }]])] }) }),
    "more sheet parts than sheet names": answer({ xlsx: xlsx({ sheetParts: ["a", "b"] }) }),
    "a sheet part of 100,000 characters": answer({ xlsx: xlsx({ sheetParts: ["x".repeat(100_000)] }) }),
    "a workbook part of 100,000 characters": answer({ xlsx: xlsx({ workbookPart: "x".repeat(100_000) }) }),
    "a workbook part that is not text": answer({ xlsx: xlsx({ workbookPart: 5 }) }),
    "a layout error that is not text": answer({ xlsx: xlsx({ layoutError: 5 }) }),
    "a kept cell past the grid": withKept({ textAt: new Uint32Array([4]) }),
    "a kept date past the grid": withKept({ valueAt: new Uint32Array([9]), valueText: ["d"], value: new Float64Array([1]), format: new Uint16Array([0]) }),
    "a kept formula past the grid": withKept({ formulaAt: new Uint32Array([2 ** 31]), formulaFormat: new Uint16Array([0]) }),
    "a kept width of 0": withKept({ width: 0 }),
  };
  for (const [what, a] of Object.entries(cases)) {
    assert.match(take(a), /^Sheet Editor could not read this file: its reader's answer could not be read \(.+\)\.$/, what);
  }
});

test("a workbook whose defined name names a sheet it does not have opens, and both saves keep that name", async () => {
  const XLSX = require("xlsx");
  const { unzipSync, strFromU8 } = require("fflate");
  const book = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(book, XLSX.utils.aoa_to_sheet([["a", "b"], ["c", "d"]]), "S");
  book.Workbook = { Names: [{ Name: "kept", Ref: "S!$A$1" }, { Name: "local", Ref: "S!$A$1", Sheet: 0 }, { Name: "stray", Ref: "S!$A$1", Sheet: 5 }] };
  const bytes = new Uint8Array(XLSX.write(book, { type: "buffer", bookType: "xlsx" }));
  const names = (out) => (strFromU8(unzipSync(out)["xl/workbook.xml"]).match(/<definedName [^>]*>/g) ?? []).join(" ");
  const wb = require(path.join(repo, "dist", "workbook.js"));
  try {
    const model = await wb.parseModel(bytes, "xlsx");
    assert.deepEqual(model.names.map((n) => [n.Name, n.Sheet]), [["kept", undefined], ["local", 0], ["stray", 5]]);
    // A cell edit: the package is patched.
    model.sheets[0].cells[0][0] = "edited";
    const patched = wb.serializeModel(model);
    assert.equal(patched.warning, undefined);
    assert.match(names(patched.bytes), /name="stray" localSheetId="5"/);
    // A row inserted: the workbook is rebuilt from its cells, and says so.
    const moved = await wb.parseModel(bytes, "xlsx");
    const step = wb.structuralStep(moved.sheets[0].cells, "addRow", 0);
    const refs = wb.referenceStep(moved, 0, step);
    step.redo(moved.sheets[0].cells);
    refs.redo(moved);
    wb.noteMove(moved.sheets[0], step, true);
    const rebuilt = wb.serializeModel(moved);
    assert.match(rebuilt.warning ?? "", /rebuilds it/);
    assert.match(names(rebuilt.bytes), /name="stray" localSheetId="5"/);
    assert.match(names(rebuilt.bytes), /name="local" localSheetId="0"/);
  } finally {
    wb.stopAllReads();
  }
});

test("a workbook whose sheet name or part name is longer than 4,096 characters opens without its layout, and a save rebuilds it and says so", async () => {
  const XLSX = require("xlsx");
  const { unzipSync, zipSync, strToU8, strFromU8 } = require("fflate");
  const book = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(book, XLSX.utils.aoa_to_sheet([["x"]]), "S");
  const files = unzipSync(new Uint8Array(XLSX.write(book, { type: "buffer", bookType: "xlsx" })));
  const text = (name) => strFromU8(files[name]);
  const longName = "N".repeat(5000);
  const longPart = "xl/worksheets/" + "d/".repeat(2500) + "sheet1.xml";
  const cases = {
    "a sheet name": { ...files, "xl/workbook.xml": strToU8(text("xl/workbook.xml").replace('name="S"', `name="${longName}"`)) },
    "a part name": {
      ...Object.fromEntries(Object.entries(files).filter(([k]) => k !== "xl/worksheets/sheet1.xml")),
      [longPart]: files["xl/worksheets/sheet1.xml"],
      "xl/_rels/workbook.xml.rels": strToU8(text("xl/_rels/workbook.xml.rels").replace("worksheets/sheet1.xml", longPart.slice(3))),
      "[Content_Types].xml": strToU8(text("[Content_Types].xml").replace("/xl/worksheets/sheet1.xml", "/" + longPart)),
    },
  };
  const wb = require(path.join(repo, "dist", "workbook.js"));
  try {
    for (const [what, parts] of Object.entries(cases)) {
      const model = await wb.parseModel(zipSync(parts), "xlsx");
      assert.equal(model.sheets[0].cells[0][0], "x", what);
      model.sheets[0].cells[0][0] = "edited";
      const saved = wb.serializeModel(model);
      assert.match(saved.warning ?? "", /cannot keep the original formatting of this workbook \(a sheet name or part name in it is longer than 4,096 characters\), so saving rebuilds it/, what);
      const again = await wb.parseModel(saved.bytes, "xlsx");
      assert.equal(again.sheets[0].cells[0][0], "edited", what);
    }
  } finally {
    wb.stopAllReads();
  }
});
