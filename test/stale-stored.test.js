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

/** An .xlsx made with SheetJS from sheets of [name, cells] (cells: SheetJS cell objects by address, with !ref). */
function sheetsBook(sheets, type = "xlsx") {
  const w = XLSX.utils.book_new();
  for (const [name, ws] of sheets) XLSX.utils.book_append_sheet(w, ws, name);
  return new Uint8Array(XLSX.write(w, { type: "array", bookType: type }));
}

// S!B1:B1000 look up S!A{r} in Data!A:A and give Data!B:B (XLOOKUP, which the engine does not have: stored).
function lookups(rows, data) {
  const s = {}, d = {};
  for (let r = 1; r <= data; r++) { d[`A${r}`] = { t: "n", v: r }; d[`B${r}`] = { t: "s", v: "v" + r }; }
  d["!ref"] = `A1:B${data}`;
  for (let r = 1; r <= rows; r++) { s[`A${r}`] = { t: "n", v: r }; s[`B${r}`] = { t: "s", v: "v" + r, f: `XLOOKUP(A${r},Data!A:A,Data!B:B)` }; }
  s.Z1 = { t: "s", v: "z" };
  s["!ref"] = `A1:Z${rows}`;
  return sheetsBook([["S", s], ["Data", d]]);
}

test("many formulas over the same large ranges: an unrelated edit names none, an edit inside them names all", () => {
  const bytes = lookups(1000, 20000);
  let m = opened(bytes);
  m.sheets[0].cells[0][25] = "y";
  let r = wb.serializeModel(wb.retarget(m, "xlsm"));
  assert.equal(r.cellNotes.stale, undefined);
  m = opened(bytes);
  m.sheets[1].cells[4][1] = "w";
  r = wb.serializeModel(wb.retarget(m, "xlsm"));
  assert.equal(r.cellNotes.stale.keys.length, 1000);
});

// S!E2:E1200 a chain E(r) = E(r-1) + 1 from E1 = 1; F1 = FOOBAR(E1200) (stored); G1 a text nothing reads.
function chain(n) {
  const s = { A1: { t: "n", v: 1 }, E1: { t: "n", v: 1, f: "1" }, F1: { t: "n", v: 11, f: `FOOBAR(E${n})` }, G1: { t: "s", v: "g" } };
  for (let r = 2; r <= n; r++) s[`E${r}`] = { t: "n", v: r, f: `E${r - 1}+1` };
  s["!ref"] = `A1:G${n}`;
  return sheetsBook([["S", s]]);
}

test("a chain of 1,200 formulas: followed to its end, with no limit on its length", () => {
  const bytes = chain(1200);
  let m = opened(bytes);
  m.sheets[0].cells[0][6] = "x";
  assert.equal(wb.serializeModel(wb.retarget(m, "xlsm")).cellNotes.stale, undefined);
  m = opened(bytes);
  m.sheets[0].cells[0][4] = "=2";
  assert.deepEqual(wb.serializeModel(wb.retarget(m, "xlsm")).cellNotes.stale.keys, ["S!F1"]);
});

test("past its limit the check stops: what it has not answered is counted as not checked, not named", () => {
  const m = opened(chain(1200));
  m.sheets[0].cells[0][6] = "x";
  const e = wb.engineOf(m);
  // F1's check takes some 2,400 steps (each formula of the chain, and the range it reads).
  assert.deepEqual(wb.staleStored(m, e, [[0, 0, 5]], 100), { stale: [], unchecked: [[0, 0, 5]] });
  assert.deepEqual(wb.staleStored(m, e, [[0, 0, 5]], 100000), { stale: [], unchecked: [] });
  m.sheets[0].cells[0][4] = "=2";
  assert.deepEqual(wb.staleStored(m, e, [[0, 0, 5]], 100), { stale: [], unchecked: [[0, 0, 5]] });
  assert.deepEqual(wb.staleStored(m, e, [[0, 0, 5]], 100000), { stale: [[0, 0, 5]], unchecked: [] });
});

test("rows moved: every stored result on the sheet counts, even one whose cells read the same as before", () => {
  // A1 1, A2 1, B2 =FOOBAR(A2). Deleting row 1 leaves B1 =FOOBAR(A1), and A1 still holds 1.
  const s = { A1: { t: "n", v: 1 }, A2: { t: "n", v: 1 }, B2: { t: "n", v: 7, f: "FOOBAR(A2)" }, "!ref": "A1:B2" };
  const m = opened(sheetsBook([["S", s]]));
  // As the provider's step does it: the cells, then the formulas that point at them, then the log.
  const step = wb.structuralStep(m.sheets[0].cells, "delRow", 0);
  const refs = wb.referenceStep(m, 0, step);
  step.redo(m.sheets[0].cells);
  refs.redo(m);
  wb.noteMove(m.sheets[0], step, true);
  assert.equal(m.sheets[0].cells[0][1], "=FOOBAR(A1)");
  assert.deepEqual(wb.serializeModel(wb.retarget(m, "xlsm")).cellNotes.stale.keys, ["S!B1"]);
});

test("a restored backup in the older form (a save of the edited file): every cell counts as changed since the file was opened", async () => {
  const sp = require("./helpers/sheet-provider");
  const fs = require("fs");
  sp.resetFake();
  const ods = new Uint8Array(XLSX.write(XLSX.read(book(ROWS), { type: "array", cellFormula: true }), { type: "array", bookType: "ods" }));
  // The older form: the edited workbook saved as it is (A1 100), with no copy of the file as opened.
  const m = opened(ods, "ods");
  m.sheets[0].cells[0][0] = "100";
  const old = path.join(sp.tmp, "old-form.backup");
  fs.writeFileSync(old, wb.serializeModel(m).bytes);
  const file = path.join(sp.tmp, "old-form.ods");
  fs.writeFileSync(file, ods);
  const s = await sp.open(undefined, "old-form.ods", { file, backupId: sp.Uri.file(old).toString() });
  assert.equal(s.doc.model.sheets[0].cells[0][0], "100");
  assert.equal(s.doc.model.openedLost, true);
  await s.save();
  const told = sp.fake.warnings.filter((w) => /formula result\(s\) as the file stored them/.test(w.message));
  assert.equal(told.length, 1);
  assert.match(told[0].message, /saved 3 formula result\(s\) .*: S!B1 and 2 more\./);
  s.close();
  // A backup in this version's form holds the file as opened: only what changed counts.
  const t = await sp.open(ods, "new-form.ods");
  await t.edit(0, 0, 0, "100");
  const dest = sp.Uri.file(path.join(sp.tmp, "new-form.backup"));
  const backup = await t.provider.backupCustomDocument(t.doc, { destination: dest });
  t.close();
  sp.resetFake();
  const u = await sp.open(undefined, "new-form.ods", { file: t.file, backupId: backup.id });
  assert.equal(u.doc.model.openedLost, undefined);
  await u.save();
  const again = sp.fake.warnings.filter((w) => /formula result\(s\) as the file stored them/.test(w.message));
  assert.match(again[0].message, /saved 2 formula result\(s\) .*: S!B1 and 1 more\./);
  u.close();
  await backup.delete();
  sp.resetFake();
});

test("save in place: formulas worked out here take none of the check's steps, so a stored result is still checked", () => {
  // B: a running total of the B cells above, 8,000 rows (worked out here; a walk of them would take
  // some 32,000,000 steps). C8000 = FOOBAR(A1), stored. D1, which nothing reads, changes.
  const n = 8000;
  const s = { D1: { t: "s", v: "x" }, "!ref": `A1:D${n}` };
  for (let r = 1; r <= n; r++) {
    s[`A${r}`] = { t: "n", v: 1 };
    s[`B${r}`] = { t: "n", v: 0, f: r === 1 ? "A1" : `SUM(B$1:B${r - 1})+A${r}` };
  }
  s[`C${n}`] = { t: "n", v: 7, f: "FOOBAR(A1)" };
  const bytes = sheetsBook([["S", s]]);
  let m = opened(bytes);
  m.sheets[0].cells[0][3] = "y";
  let r = wb.serializeModel(m);
  assert.equal(r.cellNotes.stale, undefined);
  m = opened(bytes);
  m.sheets[0].cells[0][0] = "2";
  r = wb.serializeModel(m);
  assert.deepEqual(r.cellNotes.stale.keys, [`S!C${n}`]);
});

// Stored formulas (FOOBAR) that read each other in circles: B1 <-> C1 (C1 also reads A1); E1 reads
// F1:F2 and F1 reads E1:E2 (F2 a value); H1 -> I1:I2 -> J1:J2 -> H1:H2 (J2 a value); K1 reads E1:F2
// from outside the circle.
function circles() {
  const f = (v, x) => ({ t: "n", v, f: x });
  const s = {
    A1: { t: "n", v: 1 }, B1: f(1, "FOOBAR(C1)"), C1: f(2, "FOOBAR(B1,A1)"),
    E1: f(3, "FOOBAR(F1:F2)"), F1: f(4, "FOOBAR(E1:E2)"), F2: { t: "n", v: 5 },
    H1: f(6, "FOOBAR(I1:I2)"), I1: f(7, "FOOBAR(J1:J2)"), J1: f(8, "FOOBAR(H1:H2)"), J2: { t: "n", v: 9 },
    K1: f(10, "FOOBAR(E1:F2)"), G1: { t: "s", v: "g" }, "!ref": "A1:K2",
  };
  return sheetsBook([["S", s]]);
}
const ALL = [[0, 0, 1], [0, 0, 2], [0, 0, 4], [0, 0, 5], [0, 0, 7], [0, 0, 8], [0, 0, 9], [0, 0, 10]];
const names = (cells) => cells.map(([, r, c]) => XLSX.utils.encode_cell({ r, c }));

test("circles of stored formulas, through cells and ranges: each is named only when a changed cell is read, in any order", () => {
  for (const [r, c, want] of [[0, 6, []], [0, 0, ["B1", "C1"]], [1, 5, ["E1", "F1", "K1"]], [1, 9, ["H1", "I1", "J1"]]]) {
    for (const order of [ALL, [...ALL].reverse()]) {
      const m = opened(circles());
      m.sheets[0].cells[r][c] = "99";
      const got = wb.staleStored(m, wb.engineOf(m), order);
      assert.deepEqual(names(got.stale).sort(), want, `edit ${XLSX.utils.encode_cell({ r, c })}, ${order === ALL ? "forward" : "back"}`);
      assert.deepEqual(got.unchecked, []);
    }
  }
});

test("a range that holds formulas is followed once for all the formulas that read it", () => {
  // B1:B200 =A{r}; C1:C200 =FOOBAR(B$1:B$200) each. Followed once: about 600 steps; once per formula: 120,000.
  const s = { "!ref": "A1:D200", D1: { t: "s", v: "x" } };
  for (let r = 1; r <= 200; r++) {
    s[`A${r}`] = { t: "n", v: r };
    s[`B${r}`] = { t: "n", v: r, f: `A${r}` };
    s[`C${r}`] = { t: "n", v: 0, f: "FOOBAR(B$1:B$200)" };
  }
  const m = opened(sheetsBook([["S", s]]));
  m.sheets[0].cells[0][3] = "y";
  const cells = Array.from({ length: 200 }, (_, r) => [0, r, 2]);
  assert.deepEqual(wb.staleStored(m, wb.engineOf(m), cells, 5000), { stale: [], unchecked: [] });
});
