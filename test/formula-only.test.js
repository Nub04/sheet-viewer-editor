"use strict";
// A formula cell with no stored result (<f> with no <v>, or an empty <v>): SheetJS drops such a cell
// when it reads, unless it is typed "str". Excel writes none, but other tools do, and a save past
// the budget (saveLimits) writes one. Each must open as its formula, and survive a save in place, a
// rebuild and the next open.
const test = require("node:test");
const assert = require("node:assert/strict");
const path = require("path");
const XLSX = require("xlsx");
const { unzipSync, strFromU8 } = require("fflate");
const { xlsxWith } = require("./helpers/hostile-books.js");
const h = require("./helpers/sheet-provider.js");

const repo = path.join(__dirname, "..");
const reader = require(path.join(repo, "dist", "workbookReadThread.js"));

// Every form: untyped with no <v>, untyped with an empty <v>, t="str" with an empty <v>, a shared
// master and its dependent with no <v>, and a one-cell array formula with no <v>.
const SHEET =
  `<sheetData><row r="1"><c r="A1"><v>2</v></c><c r="B1"><f>A1*2</f></c><c r="C1"><f>A1*3</f><v></v></c>` +
  `<c r="D1" t="str"><f>A1&amp;"x"</f><v></v></c><c r="E1"><f t="shared" ref="E1:E2" si="0">A1+1</f></c>` +
  `<c r="F1"><f t="array" ref="F1">SUM(A1:A2)</f></c><c r="G1" t="n"><f>A1-1</f><v/></c></row>` +
  `<row r="2"><c r="A2"><v>5</v></c><c r="E2"><f t="shared" si="0"/></c></row></sheetData>`;
const FORMULAS = { B1: "=A1*2", C1: "=A1*3", D1: '=A1&"x"', E1: "=A1+1", F1: "=SUM(A1:A2)", G1: "=A1-1", E2: "=A2+1" };

/** The formula texts of `cells` at the refs of FORMULAS, rows moved down by `down`. */
function formulasAt(cells, down = 0) {
  const out = {};
  for (const ref of Object.keys(FORMULAS)) {
    const { r, c } = XLSX.utils.decode_cell(ref);
    out[ref] = cells[r + down]?.[c];
  }
  return out;
}

/** FORMULAS with every row reference moved down by `down`. */
function shifted(down) {
  const out = {};
  for (const [ref, f] of Object.entries(FORMULAS)) out[ref] = f.replace(/([A-Z])(\d+)/g, (_, col, row) => col + (Number(row) + down));
  return out;
}

test("a formula cell with no stored result opens as its formula, in every form", () => {
  const model = reader.readWorkbook(xlsxWith(SHEET), "xlsx");
  assert.deepEqual(formulasAt(model.sheets[0].cells), FORMULAS);
  // None has a stored result to show (D1's is the empty text it was written with).
  const fc = model.sheets[0].fc;
  for (const key of ["0:1", "0:2", "0:4", "0:5", "0:6", "1:4"]) assert.equal(fc[key]?.[1] ?? null, null, key);
});

test("such cells survive a save in place, a rebuild and the next open", async () => {
  const s = await h.open(xlsxWith(SHEET), "t.xlsx");
  await s.edit(0, 2, 0, "7");
  const inPlace = await s.save();
  const s2 = await h.open(inPlace, "t2.xlsx");
  assert.deepEqual(formulasAt(s2.doc.model.sheets[0].cells), FORMULAS);
  // A row inserted at the top: the workbook is rebuilt, and every formula is worked out.
  await s2.send({ type: "structural", sheet: 0, op: "addRow", index: 0 });
  for (let i = 0; i < 200 && !((s2.doc.model.sheets[0].shifts ?? 0) > 0); i++) await new Promise((r) => setTimeout(r, 10));
  const rebuilt = await s2.save();
  const s3 = await h.open(rebuilt, "t3.xlsx");
  assert.deepEqual(formulasAt(s3.doc.model.sheets[0].cells, 1), shifted(1));
  h.cleanup();
});

test("the save writes a formula past the budget as t=\"str\" with an empty value, which opens again as the formula", async () => {
  const wb = require(path.join(repo, "dist", "workbook.js"));
  const keep = wb.saveLimits.valueReads;
  wb.saveLimits.valueReads = 50;
  try {
    const cells = [];
    for (let r = 1; r <= 40; r++) cells.push([String(r), `=COUNTIF(A$1:A$40,"*"&A${r})`]);
    const book = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(book, XLSX.utils.aoa_to_sheet(cells.map((row) => [Number(row[0])])), "S");
    const bytes = new Uint8Array(XLSX.write(book, { type: "array", bookType: "xlsx" }));
    const m = wb.receivedModel(wb.sentModel(reader.readWorkbook(bytes, "xlsx")), bytes);
    m.sheets[0].cells[0][2] = "=SUM(B1:B40)";
    cells.forEach((row, r) => (m.sheets[0].cells[r][1] = row[1]));
    const out = wb.serializeModel(m);
    const xml = strFromU8(unzipSync(out.bytes)["xl/worksheets/sheet1.xml"]);
    assert.match(xml, /<c r="C1" t="str"><f>SUM\(B1:B40\)<\/f><v><\/v><\/c>/);
    const back = reader.readWorkbook(out.bytes, "xlsx");
    assert.equal(back.sheets[0].cells[0][2], "=SUM(B1:B40)");
    // Rebuilt (Save As .xlsx from the model): the same form.
    const rebuilt = wb.serializeModel(wb.retarget(m, "xlsx"));
    const back2 = reader.readWorkbook(rebuilt.bytes, "xlsx");
    assert.equal(back2.sheets[0].cells[0][2], "=SUM(B1:B40)");
    assert.equal(back2.sheets[0].cells[39][1], '=COUNTIF(A$1:A$40,"*"&A40)');
  } finally {
    wb.saveLimits.valueReads = keep;
  }
});

// The scan for such cells (valuelessFormulaTexts) reads each character of a sheet a few times,
// whatever the shape: it walks forward past each cell it looked at, and stops at a cell that does
// not close. Counted in characters walked, not timed.
const { valuelessFormulaTexts, valuelessCounts } = reader;
const { strToU8 } = require("fflate");
/** The characters the scan walks for sheet XML `xml`, and what it finds. */
function scanned(xml) {
  valuelessCounts.chars = 0;
  const found = valuelessFormulaTexts(new Map([["s.xml", strToU8(xml)]]), ["s.xml"])[0];
  return { chars: valuelessCounts.chars, found, length: xml.length };
}

test("the scan is linear: many formulas in one cell, many after a cell that does not close, and an ordinary column", () => {
  const N = 8000;
  const head = '<?xml version="1.0"?><worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData><row r="1">';
  const shapes = {
    onecell: head + '<c r="A1">' + "<f>1</f>".repeat(N) + "</c></row></sheetData></worksheet>",
    noclose: head + '<c r="A1"><v></v>' + "<f>1</f>".repeat(N) + "</row></sheetData></worksheet>",
    strays: head + '<c r="A1"><v>1</v></c>' + "<f>1</f>".repeat(N) + '<c r="B1"><f>2</f></c></row></sheetData></worksheet>',
    ordinary: head.replace('<row r="1">', "") + Array.from({ length: N }, (_, i) => `<row r="${i + 1}"><c r="A${i + 1}"><f>B${i + 1}*2</f></c></row>`).join("") + "</sheetData></worksheet>",
  };
  for (const [name, xml] of Object.entries(shapes)) {
    const { chars, length } = scanned(xml);
    assert.ok(chars <= 4 * length, `${name}: ${chars} characters walked for ${length}`);
  }
  assert.equal(scanned(shapes.ordinary).found.size, N);
  assert.deepEqual([...scanned(shapes.strays).found], [["0:1", "2"]]);
});

test("the four formula-only cells of a sheet like bug60858.xlsx's are found", () => {
  // As that file of the Apache POI test data holds them: styled cells with a formula and no value.
  const xml =
    '<?xml version="1.0"?><worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData><row r="2">' +
    '<c r="A2" s="14"/><c r="B2" s="15"/><c r="E2" s="16"/><c r="F2" s="17"><f>IF(Q2="LT",SUMIFS(O2:O1,N2:N1,N2,A2:A1,A2)," ")</f></c>' +
    '<c r="G2" s="14"><f>IF(Q2="LT",SUMIFS(E2:E1,N2:N1,N2,A2:A1,A2)-X2," ")</f></c>' +
    '<c r="I2" s="18"><f>IF(V2=0,IF(Q2&lt;>"LT"," ",IF(G2&lt;=6," ",IF(AND(G2&lt;=9,F2>=0.02)," ",IF(F2>=0.03," ","zu kurze Pausen"))))," ")</f></c>' +
    '<c r="L2" s="14"><f>IF(G2&lt;>" ",IF(G2>10,G2-10," ")," ")</f></c><c r="M2" s="14"><f>1+1</f><v>2</v></c></row></sheetData></worksheet>';
  const { found } = scanned(xml);
  assert.deepEqual([...found.keys()], ["1:5", "1:6", "1:8", "1:11"]);
  assert.equal(found.get("1:8"), 'IF(V2=0,IF(Q2<>"LT"," ",IF(G2<=6," ",IF(AND(G2<=9,F2>=0.02)," ",IF(F2>=0.03," ","zu kurze Pausen"))))," ")');
});

test("a formula text with a character reference past Unicode keeps it as written, and CDATA is read as its text", () => {
  const head = '<?xml version="1.0"?><worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData><row r="1">';
  const bad = scanned(head + '<c r="A1"><f>"&#99999999;"</f></c><c r="B1"><f>1+2</f></c></row></sheetData></worksheet>').found;
  assert.deepEqual([...bad], [["0:0", '"&#99999999;"'], ["0:1", "1+2"]]);
  const cdata = scanned(head + '<c r="A1"><f><![CDATA[1+1&2]]></f></c><c r="B1"><f>"&amp;"&amp;<![CDATA[<x>]]></f></c></row></sheetData></worksheet>').found;
  assert.deepEqual([...cdata], [["0:0", "1+1&2"], ["0:1", '"&"&<x>']]);
});
