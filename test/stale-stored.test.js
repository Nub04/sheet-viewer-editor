"use strict";
// A save that writes a formula's stored result (one the engine cannot work out here) tells the user
// once, with a count and the first cell, when that result may be out of date: a cell it reads,
// directly or through other formulas, changed since the file was opened, or the format saved to
// (.xls, .xlsb, .csv, .tsv) keeps no formula, so nothing works it out again.
const test = require("node:test");
const assert = require("node:assert/strict");
const path = require("path");
const { zipSync, strToU8 } = require("fflate");
const XLSX = require("xlsx");

const repo = path.join(__dirname, "..");
const wb = require(path.join(repo, "dist", "workbook.js"));
const reader = require(path.join(repo, "dist", "workbookReadThread.js"));

const NS = 'xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"';

/** An .xlsx of one sheet "S" holding `data` (sheetData XML), with `names` (definedName XML). */
function book(data, names = "") {
  return zipSync({
    "[Content_Types].xml": strToU8(
      '<?xml version="1.0" encoding="UTF-8"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/></Types>',
    ),
    "_rels/.rels": strToU8(
      '<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>',
    ),
    "xl/_rels/workbook.xml.rels": strToU8(
      '<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/></Relationships>',
    ),
    "xl/workbook.xml": strToU8(
      `<?xml version="1.0" encoding="UTF-8"?><workbook ${NS}><sheets><sheet name="S" sheetId="1" r:id="rId1"/></sheets>${names ? `<definedNames>${names}</definedNames>` : ""}</workbook>`,
    ),
    "xl/worksheets/sheet1.xml": strToU8(`<?xml version="1.0" encoding="UTF-8"?><worksheet ${NS}><sheetData>${data}</sheetData></worksheet>`),
  });
}
const v = (ref, n) => `<c r="${ref}"><v>${n}</v></c>`;
const f = (ref, text, cached) => `<c r="${ref}"><f>${text}</f><v>${cached}</v></c>`;

// A1 1, A2 2, A3 3. B1 =FOOBAR(A1) (a function the engine does not have: its stored 7 is written),
// B2 =FOOBAR(C2) over C2 =A1*2 (worked out here), B3 =FOOBAR(A3), B4 =SUM(A1:A3) (worked out here).
const ROWS =
  `<row r="1">${v("A1", 1)}${f("B1", "FOOBAR(A1)", 7)}</row>` +
  `<row r="2">${v("A2", 2)}${f("B2", "FOOBAR(C2)", 8)}${f("C2", "A1*2", 2)}</row>` +
  `<row r="3">${v("A3", 3)}${f("B3", "FOOBAR(A3)", 9)}</row>` +
  `<row r="4">${f("B4", "SUM(A1:A3)", 6)}</row>`;

/** The model of `bytes` as the host holds it once read: the cells as opened kept for the save. */
function opened(bytes, type = "xlsx") {
  const m = reader.readWorkbook(bytes, type);
  return wb.receivedModel(wb.sentModel(m), bytes);
}

test("Save As .xlsm with no cell changed: no note", () => {
  const r = wb.serializeModel(wb.retarget(opened(book(ROWS)), "xlsm"));
  assert.equal(r.staleWarning, undefined);
  assert.equal(r.cellNotes.stale, undefined);
});

test("Save As .xlsm after A1 changed: the stored results that read it, directly or through C2, are counted; B3 is not", () => {
  const m = opened(book(ROWS));
  m.sheets[0].cells[0][0] = "100";
  const r = wb.serializeModel(wb.retarget(m, "xlsm"));
  assert.deepEqual(r.cellNotes.stale.keys, ["S!B1", "S!B2"]);
  assert.match(r.staleWarning, /^Sheet Editor saved 2 formula result\(s\) as the file stored them, .*: S!B1 and 1 more\./);
  assert.match(r.staleWarning, /may be out of date/);
  // The results written are still the stored ones; the note only says so.
  const ws = XLSX.read(r.bytes, { type: "array" }).Sheets.S;
  assert.deepEqual([ws.B1.v, ws.B2.v, ws.B3.v, ws.B4.v], [7, 8, 9, 105]);
});

test("Save As .xlsm after only A3 changed: B3 alone", () => {
  const m = opened(book(ROWS));
  m.sheets[0].cells[2][0] = "30";
  const r = wb.serializeModel(wb.retarget(m, "xlsm"));
  assert.deepEqual(r.cellNotes.stale.keys, ["S!B3"]);
  assert.match(r.staleWarning, /saved 1 formula result\(s\) .*: S!B3\./);
});

test("Save in place (.xlsx patch) after A1 changed: the formulas left as they were, whose stored results read it, are named", () => {
  const m = opened(book(ROWS));
  m.sheets[0].cells[0][0] = "100";
  const r = wb.serializeModel(m);
  assert.deepEqual(r.cellNotes.stale.keys, ["S!B1", "S!B2"]);
  assert.match(r.staleWarning, /saved 2 formula result\(s\) .*: S!B1 and 1 more\. Such a result may be out of date/);
  // The patch leaves those cells as the file had them.
  const ws = XLSX.read(r.bytes, { type: "array" }).Sheets.S;
  assert.deepEqual([ws.B1.v, ws.B2.v, ws.B3.v], [7, 8, 9]);
});

test("Save in place (.xlsx patch) after a cell no stored result reads changed: no note", () => {
  const m = opened(book(ROWS));
  m.sheets[0].cells[1][0] = "20";
  const r = wb.serializeModel(m);
  assert.equal(r.staleWarning, undefined);
});

test("a cell that only the formula's own text names, past the cells shown, still counts once filled in", () => {
  const m = opened(book(`<row r="1">${f("B1", "FOOBAR(A9)", 7)}</row>`));
  while (m.sheets[0].cells.length < 9) m.sheets[0].cells.push([]);
  m.sheets[0].cells[8][0] = "5";
  const r = wb.serializeModel(wb.retarget(m, "xlsm"));
  assert.deepEqual(r.cellNotes.stale.keys, ["S!B1"]);
});

test("a formula over a defined name, whose cells its text does not tell, counts once any cell changed", () => {
  const bytes = book(`<row r="1">${v("A1", 1)}${f("B1", "Rate*2", 0.4)}</row><row r="2">${v("A2", 5)}</row>`, '<definedName name="Rate">S!$A$1</definedName>');
  let r = wb.serializeModel(wb.retarget(opened(bytes), "xlsm"));
  assert.equal(r.staleWarning, undefined);
  const m = opened(bytes);
  m.sheets[0].cells[1][0] = "6";
  r = wb.serializeModel(wb.retarget(m, "xlsm"));
  assert.deepEqual(r.cellNotes.stale.keys, ["S!B1"]);
});

test("a circular reference through a stored result ends, and counts it only when a changed cell is read", () => {
  const rows = `<row r="1">${v("A1", 1)}${f("B1", "FOOBAR(C1)", 7)}${f("C1", "B1+D1", 1)}${v("D1", 4)}</row>`;
  let m = opened(book(rows));
  m.sheets[0].cells[0][0] = "2";
  let r = wb.serializeModel(wb.retarget(m, "xlsm"));
  assert.equal(r.staleWarning, undefined);
  m = opened(book(rows));
  m.sheets[0].cells[0][3] = "5";
  r = wb.serializeModel(wb.retarget(m, "xlsm"));
  assert.deepEqual(r.cellNotes.stale.keys, ["S!B1"]);
});

test("Save As .xls and .xlsb: every stored result written counts, as those files keep no formula", () => {
  for (const type of ["xls", "xlsb"]) {
    const r = wb.serializeModel(wb.retarget(opened(book(ROWS)), type));
    assert.deepEqual(r.cellNotes.stale.keys, ["S!B1", "S!B2", "S!B3"], type);
    assert.match(r.staleWarning, new RegExp(`saved 3 formula result\\(s\\) .*: S!B1 and 2 more\\. A \\.${type} file keeps no formula`), type);
  }
});

test("Save As .csv and .tsv: every stored result written counts", () => {
  for (const type of ["csv", "tsv"]) {
    const r = wb.serializeModel(wb.retarget(opened(book(ROWS)), type, 0));
    assert.deepEqual(r.cellNotes.stale.keys, ["S!B1", "S!B2", "S!B3"], type);
    assert.match(r.staleWarning, new RegExp(`A \\.${type} file keeps no formula`), type);
  }
});

test("an opened .ods keeps its cells as opened: its save counts the stored results that read a changed cell", () => {
  // SheetJS writes formulas to .ods (not to .xls or .xlsb), so the .ods is made from the .xlsx.
  const ods = new Uint8Array(XLSX.write(XLSX.read(book(ROWS), { type: "array", cellFormula: true }), { type: "array", bookType: "ods" }));
  let m = opened(ods, "ods");
  assert.ok(m.openedCells, "the cells as opened are kept");
  assert.equal(wb.serializeModel(m).staleWarning, undefined);
  m = opened(ods, "ods");
  m.sheets[0].cells[0][0] = "100";
  assert.deepEqual(wb.serializeModel(m).cellNotes.stale.keys, ["S!B1", "S!B2"]);
  // Saved as .xlsx from there: the same cells.
  m = opened(ods, "ods");
  m.sheets[0].cells[0][0] = "100";
  assert.deepEqual(wb.serializeModel(wb.retarget(m, "xlsx")).cellNotes.stale.keys, ["S!B1", "S!B2"]);
  // Saved as .xls: every stored result written.
  m = opened(ods, "ods");
  assert.deepEqual(wb.serializeModel(wb.retarget(m, "xls")).cellNotes.stale.keys, ["S!B1", "S!B2", "S!B3"]);
});

test("the provider tells once, for each save that writes such cells, and not again for the same cells", async () => {
  const sp = require("./helpers/sheet-provider");
  sp.resetFake();
  const ods = new Uint8Array(XLSX.write(XLSX.read(book(ROWS), { type: "array", cellFormula: true }), { type: "array", bookType: "ods" }));
  const s = await sp.open(ods, "stale.ods");
  await s.edit(0, 0, 0, "100");
  const told = () => sp.fake.warnings.filter((w) => /formula result\(s\) as the file stored them/.test(w.message));
  await s.save();
  assert.equal(told().length, 1);
  assert.match(told()[0].message, /saved 2 formula result\(s\) .*: S!B1 and 1 more\. Such a result may be out of date/);
  await s.edit(0, 0, 0, "200");
  await s.save();
  assert.equal(told().length, 1, "the same cells are not named again");
  await s.edit(0, 2, 0, "30");
  await s.save();
  assert.equal(told().length, 2, "a new cell is named");
  assert.match(told()[1].message, /saved 1 formula result\(s\) .*: S!B3\./);
  s.close();
  sp.resetFake();
});
