"use strict";
// Regression tests for the review of the .xlsx save path: table totals rows,
// the formula syntax check, _xlfn/_xlpm prefixes, control characters, length
// limits, Text and date formatted cells, the raw zip writer, row-targeted
// patching and the memory-light undo steps. Fixtures are built in memory.
const test = require("node:test");
const { readModel } = require("./helpers/read-model");
const assert = require("node:assert/strict");
const { unzipSync, zipSync, strToU8, strFromU8, Zip, ZipDeflate } = require("fflate");
const XLSX = require("xlsx");
const wb = require("../dist/workbook.js");
const fx = require("./xlsx-fixtures.js");

const entries = (bytes) => unzipSync(bytes);
const sheetOf = (bytes, name = "xl/worksheets/sheet1.xml") => strFromU8(entries(bytes)[name]);
const readBack = (bytes) => XLSX.read(bytes, { type: "array", cellFormula: true, cellNF: true });
const modelOf = (bytes, fileType = "xlsx") => readModel(bytes, fileType);

function saveWithEdits(bytes, edits, fileType = "xlsx") {
  const model = modelOf(bytes, fileType);
  for (const [si, r, c, text] of edits) {
    const sheet = model.sheets[si];
    while (sheet.cells.length <= r) sheet.cells.push(new Array(sheet.cells[0].length).fill(""));
    while (sheet.cells[r].length <= c) sheet.cells[r].push("");
    sheet.cells[r][c] = text;
  }
  return wb.serializeModel(model);
}

function packageWith(changes) {
  const parts = fx.workbookParts();
  for (const [name, fn] of Object.entries(changes)) parts[name] = fn(parts[name]);
  return fx.packageOf(parts);
}

/** Each entry's compression method and compressed bytes, read from the central directory. */
function rawEntries(bytes) {
  const buf = Buffer.from(bytes);
  let end = buf.length - 22;
  while (buf.readUInt32LE(end) !== 0x06054b50) end--;
  const count = buf.readUInt16LE(end + 10);
  let p = buf.readUInt32LE(end + 16);
  const out = {};
  for (let i = 0; i < count; i++) {
    const nameLen = buf.readUInt16LE(p + 28);
    const name = buf.toString("utf8", p + 46, p + 46 + nameLen);
    const size = buf.readUInt32LE(p + 20);
    const local = buf.readUInt32LE(p + 42);
    const start = local + 30 + buf.readUInt16LE(local + 26) + buf.readUInt16LE(local + 28);
    out[name] = { flags: buf.readUInt16LE(p + 8), method: buf.readUInt16LE(p + 10), data: buf.subarray(start, start + size) };
    p += 46 + nameLen + buf.readUInt16LE(p + 30) + buf.readUInt16LE(p + 32);
  }
  return out;
}

// ------------------------------------------------------------ table totals

test("an edit in a table's totals row falls back with a warning; clearing it and body edits still patch", () => {
  const bytes = fx.buildWorkbook({ table: true, totals: true });
  // A5 holds the totals label "Sum"; B5 is the empty totals cell of a column without a function.
  assert.match(saveWithEdits(bytes, [[0, 4, 0, "Grand total"]]).warning, /totals row/);
  assert.match(saveWithEdits(bytes, [[0, 4, 1, "5"]]).warning, /totals row/);
  assert.equal(saveWithEdits(bytes, [[0, 4, 2, ""]]).warning, undefined);
  assert.equal(saveWithEdits(bytes, [[0, 2, 1, "7"]]).warning, undefined);
  // Without a totals row, row 5 is an ordinary body row.
  assert.equal(saveWithEdits(fx.buildWorkbook({ table: true }), [[0, 4, 0, "Grand total"]]).warning, undefined);
});

// ------------------------------------------------------------ formula syntax

// Each of these was written by the old check and refused by Excel's normal open.
const REFUSED_BY_EXCEL = ["{1,2", "*A1", "Total: 5", "1+*2", "B2=>2", "$", "'Sheet 1'A1", "1,2", ":B2", "SUM(1+)", "()", "A1:3"];
// Each of these Excel opens (some show #NAME?, which is Excel's own reading).
const OPENED_BY_EXCEL = ["B2..B3", "@B2:B3", " see note", "B2++B3", "sum(b2:b3)", "SUM(B2:B5)", "{1,2;3,4}", "Tbl1[@Qty]*5", "[@[Unit Price]]*2", "Größe*2", "A1:A3 B2", "#REF!+1", "SUM(Sheet1!2:3)", "INDEX(A:A,3):B5", "IF(A1,,1)", "LET(x,1,x+1)", "50%%", "A1<>B1"];

test("formulaProblem refuses the typos Excel cannot open and accepts what Excel reads", () => {
  for (const bad of REFUSED_BY_EXCEL) assert.notEqual(wb.formulaProblem(bad), null, bad);
  for (const good of OPENED_BY_EXCEL) assert.equal(wb.formulaProblem(good), null, good);
  assert.match(wb.formulaProblem("1+" + "1+".repeat(4100) + "1"), /8,192/);
});

test("formulaProblem accepts external references, #REF! references, LAMBDA calls and intersections", () => {
  for (const good of ["[1]Sheet1!A1", "[1]!Name", "SUM([2]Data!A1:A5)", "#REF!A1", "LAMBDA(a,a+1)(2)", "(A1:B2) (B1:C3)", "A:A 1:1", "1:1 A:A", "SUM(A1:A3 B1:B3)", "Sheet1!A1:Sheet1!B2"]) {
    assert.equal(wb.formulaProblem(good), null, good);
  }
  for (const bad of ["SUM(1)(2)", "1 2", '"a" B1', "A1 1"]) assert.notEqual(wb.formulaProblem(bad), null, bad);
});

test("a formula read from the file is never demoted to text, even in a full rewrite", () => {
  // "A2 1" is refused when typed, but this one came from the file.
  const bytes = packageWith({ "xl/worksheets/sheet1.xml": (xml) => xml.replace("<f>A2*B2</f>", "<f>A2 1</f>") });
  const result = saveWithEdits(bytes, [[0, 1, 1, "x\uD800y"]]);
  assert.match(result.warning, /cannot keep the original formatting/);
  assert.equal(result.formulaWarning, undefined);
  assert.equal(readBack(result.bytes).Sheets.Sheet1.C2.f, "A2 1");
  // A typed formula of that shape that the file does not hold is refused.
  assert.match(saveWithEdits(bytes, [[0, 6, 0, "=A2 2"]]).formulaWarning, /Sheet1!A7/);
});

test("a refused formula is saved as text with the formula warning, so the file still opens", () => {
  const edits = REFUSED_BY_EXCEL.map((f, i) => [0, 10 + i, 0, "=" + f]);
  const result = saveWithEdits(fx.buildWorkbook(), edits);
  assert.equal(result.warning, undefined);
  assert.match(result.formulaWarning, new RegExp(`${REFUSED_BY_EXCEL.length} formula`));
  assert.doesNotMatch(sheetOf(result.bytes), /<c r="A1[1-9]"[^>]*><f>/);
});

test("';' typed as the argument separator is stored as ',', outside array constants", () => {
  assert.equal(wb.storedFormula("SUM(B2;B3)"), "SUM(B2,B3)");
  assert.equal(wb.storedFormula('IF(A1;"a;b";{1;2})'), 'IF(A1,"a;b",{1;2})');
  const result = saveWithEdits(fx.buildWorkbook(), [[0, 1, 3, "=SUM(A2;A3)"]]);
  assert.equal(result.formulaWarning, undefined);
  assert.match(sheetOf(result.bytes), /<f>SUM\(A2,A3\)<\/f>/);
});

test("functions Excel prefixes get _xlfn., and LET/LAMBDA parameters get _xlpm.", () => {
  const stored = wb.storedFormula;
  for (const fn of ["ACOT", "BASE", "TEXTBEFORE", "VSTACK", "TAKE", "REGEXTEST", "GROUPBY", "IMAGE"]) {
    assert.equal(stored(`${fn}(1)`), `_xlfn.${fn}(1)`, fn);
  }
  assert.equal(stored("LET(x,1,y,x*2,x+y)"), "_xlfn.LET(_xlpm.x,1,_xlpm.y,_xlpm.x*2,_xlpm.x+_xlpm.y)");
  assert.equal(stored("MAP(A1:A3,LAMBDA(v,v*2))+v"), "_xlfn.MAP(A1:A3,_xlfn.LAMBDA(_xlpm.v,_xlpm.v*2))+v");
  assert.equal(stored("LET(_xlpm.x,1,x)"), "_xlfn.LET(_xlpm.x,1,_xlpm.x)");
});

test("a LET read from a file shows without prefixes and is written back with them", () => {
  const bytes = packageWith({
    "xl/worksheets/sheet1.xml": (xml) => xml.replace("<f>A2*B2</f>", "<f>_xlfn.LET(_xlpm.x,A2,_xlpm.x*B2)</f>"),
  });
  const model = modelOf(bytes);
  assert.equal(model.sheets[0].cells[1][2], "=LET(x,A2,x*B2)");
  model.sheets[0].cells[1][3] = "=LET(y,2,y+1)";
  assert.match(sheetOf(wb.serializeModel(model).bytes), /<f>_xlfn\.LET\(_xlpm\.y,2,_xlpm\.y\+1\)<\/f>/);
});

test("shiftFormula turns a range with an end moved off the grid into one #REF!", () => {
  assert.equal(wb.shiftFormula("SUM(AA1:XFC9)+64", 1, 2), "SUM(#REF!)+64");
  assert.equal(wb.shiftFormula("SUM(A2:B3)", -2, 0), "SUM(#REF!)");
  assert.equal(wb.shiftFormula("SUM(A2:B3)", -1, 0), "SUM(A1:B2)");
  assert.equal(wb.shiftFormula("#REF!+A1", 1, 0), "#REF!+A2");
  assert.equal(wb.shiftFormula("Tbl1[@Qty]*A1", 1, 0), "Tbl1[@Qty]*A2");
});

test("[@Column] in a table cell is stored as Table[[#This Row],[Column]]", () => {
  const bytes = fx.buildWorkbook({ table: true });
  const result = saveWithEdits(bytes, [
    [0, 2, 2, "=[@Price]*2"],
    [0, 3, 2, "=Tbl1[@[Item]]&[@Price]"],
    [0, 7, 0, "=[@Price]"],
  ]);
  assert.equal(result.warning, undefined);
  const xml = sheetOf(result.bytes);
  assert.match(xml, /<c r="C3"[^>]*><f>Tbl1\[\[#This Row\],\[Price\]\]\*2<\/f>/);
  assert.match(xml, /<c r="C4"[^>]*><f>Tbl1\[\[#This Row\],\[Item\]\]&amp;Tbl1\[\[#This Row\],\[Price\]\]<\/f>/);
  // Outside every table there is nothing to expand to.
  assert.match(xml, /<c r="A8"[^>]*><f>\[@Price\]<\/f>/);
});

// ------------------------------------------------------------ text limits

test("text over 32,767 characters is cut to Excel's limit with a warning, in a patch and a rewrite", () => {
  const long = "x".repeat(40000);
  const patched = saveWithEdits(fx.buildWorkbook(), [[0, 6, 0, long]]);
  assert.equal(patched.warning, undefined);
  assert.match(patched.textWarning, /32,767.*Sheet1!A7/);
  assert.equal(readBack(patched.bytes).Sheets.Sheet1.A7.v.length, 32767);

  const rewritten = saveWithEdits(fx.buildWorkbook(), [
    [0, 6, 0, long],
    [0, 1, 1, "x\uD800y"],
  ]);
  assert.match(rewritten.warning, /cannot keep the original formatting/);
  assert.match(rewritten.textWarning, /Sheet1!A7/);
  assert.equal(readBack(rewritten.bytes).Sheets.Sheet1.A7.v.length, 32767);
});

test("a formula over 8,192 characters is saved as text with the formula warning", () => {
  const result = saveWithEdits(fx.buildWorkbook(), [[0, 6, 0, "=" + "1+".repeat(5000) + "1"]]);
  assert.match(result.formulaWarning, /Sheet1!A7/);
  assert.equal(readBack(result.bytes).Sheets.Sheet1.A7.f, undefined);
});

// ------------------------------------------------------- styles and typing

/** Styles with a Text format (xf 4), a built-in date (xf 5) and a custom date (xf 6). */
function styledWorkbook() {
  return packageWith({
    "xl/styles.xml": (xml) =>
      xml
        .replace("<fonts", '<numFmts count="1"><numFmt numFmtId="164" formatCode="dd\\-mmm\\-yyyy"/></numFmts><fonts')
        .replace('<cellXfs count="4">', '<cellXfs count="7">')
        .replace(
          "</cellXfs>",
          '<xf numFmtId="49" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/><xf numFmtId="14" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/><xf numFmtId="164" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/></cellXfs>',
        ),
    "xl/worksheets/sheet1.xml": (xml) =>
      xml.replace('<dimension ref="A1:C5"/>', '<dimension ref="A1:C6"/>').replace(
        "</sheetData>",
        '<row r="6"><c r="A6" s="4" t="inlineStr"><is><t>00123</t></is></c><c r="B6" s="5"><v>45292</v></c><c r="C6" s="6"><v>45292</v></c></row></sheetData>',
      ),
  });
}

test("a number typed into a Text-formatted cell keeps its leading zeros", () => {
  const result = saveWithEdits(styledWorkbook(), [[0, 5, 0, "02134"]]);
  assert.equal(result.warning, undefined);
  const cell = readBack(result.bytes).Sheets.Sheet1.A6;
  assert.equal(cell.t, "s");
  assert.equal(cell.v, "02134");
  // Other cells still type numbers as numbers.
  assert.equal(readBack(saveWithEdits(styledWorkbook(), [[0, 6, 0, "02134"]]).bytes).Sheets.Sheet1.A7.v, 2134);
});

test("an ISO date typed into a date-formatted cell is stored as a date serial", () => {
  const model = modelOf(styledWorkbook());
  assert.equal(model.sheets[0].cells[5][1], "2024-01-01");
  const result = saveWithEdits(styledWorkbook(), [
    [0, 5, 1, "2024-02-01"],
    [0, 5, 2, "2024-03-01"],
    [0, 6, 1, "2024-02-01"],
  ]);
  const sheet = readBack(result.bytes).Sheets.Sheet1;
  assert.equal(sheet.B6.t, "n");
  assert.equal(sheet.B6.v, 45323);
  assert.equal(sheet.C6.v, 45352);
  // A cell without a date format keeps the text.
  assert.equal(sheet.B7.v, "2024-02-01");
  assert.equal(modelOf(result.bytes).sheets[0].cells[5][1], "2024-02-01");
});

// ------------------------------------------------------------ sheet names

test("a sheet name with an _xHHHH_ escape still patches", () => {
  const bytes = packageWith({ "xl/workbook.xml": (xml) => xml.replace('name="Sheet1"', 'name="Tab_x0041_"') });
  assert.equal(modelOf(bytes).sheets[0].name, "TabA");
  const result = saveWithEdits(bytes, [[0, 1, 0, "9"]]);
  assert.equal(result.warning, undefined);
  assert.match(strFromU8(entries(result.bytes)["xl/workbook.xml"]), /name="Tab_x0041_"/);
});

// --------------------------------------------------------- structure edits

test("an insert followed by a delete that brings back the opened grid saves the original bytes", () => {
  const orig = fx.buildWorkbook();
  const model = modelOf(orig);
  const sheet = model.sheets[0];
  const insert = wb.structuralStep(sheet.cells, "addRow", 2);
  insert.redo(sheet.cells);
  const remove = wb.structuralStep(sheet.cells, "delRow", 2);
  remove.redo(sheet.cells);
  sheet.shifts = 2;
  const result = wb.serializeModel(model);
  assert.equal(result.warning, undefined);
  assert.deepEqual(result.bytes, orig);
});

test("structural steps undo and redo in place, ragged rows included", () => {
  const start = () => [
    ["a", "b", "c"],
    ["d"],
    ["e", "f", "g"],
  ];
  const cases = [
    ["addRow", 1, [["a", "b", "c"], ["", "", ""], ["d"], ["e", "f", "g"]], true],
    ["addRow", undefined, [["a", "b", "c"], ["d"], ["e", "f", "g"], ["", "", ""]], false],
    ["addCol", 1, [["a", "", "b", "c"], ["d", ""], ["e", "", "f", "g"]], true],
    ["addCol", 2, [["a", "b", "", "c"], ["d"], ["e", "f", "", "g"]], true],
    ["delRow", 0, [["d"], ["e", "f", "g"]], true],
    ["delRow", 2, [["a", "b", "c"], ["d"]], false],
    ["delCol", 1, [["a", "c"], ["d"], ["e", "g"]], true],
    ["delCol", 0, [["b", "c"], [], ["f", "g"]], true],
  ];
  for (const [op, index, expected, moves] of cases) {
    const grid = start();
    const step = wb.structuralStep(grid, op, index);
    assert.equal(step.movesCells, moves, `${op} ${index}`);
    step.redo(grid);
    assert.deepEqual(grid, expected, `${op} ${index} redo`);
    assert.deepEqual(wb.structuralEdit(start(), op, index).cells, expected, `${op} ${index} structuralEdit`);
    step.undo(grid);
    assert.deepEqual(grid, start(), `${op} ${index} undo`);
    step.redo(grid);
    assert.deepEqual(grid, expected, `${op} ${index} redo again`);
  }
  assert.equal(wb.structuralStep([["a"]], "delRow", 0), null);
  assert.equal(wb.structuralStep([["a", "b"]], "delCol", 5), null);
});

test("a paste step keeps only the overwritten block and restores rows and lengths on undo", () => {
  const start = () => [
    ["a", "b"],
    ["c"],
  ];
  const grid = start();
  const step = wb.pasteStep(grid, 1, 1, [["X", "Y"], ["Z"], ["W"]], false);
  step.redo(grid);
  assert.deepEqual(grid, [["a", "b"], ["c", "X", "Y"], ["", "Z"], ["", "W"]]);
  step.undo(grid);
  assert.deepEqual(grid, start());
  step.redo(grid);
  assert.deepEqual(grid, [["a", "b"], ["c", "X", "Y"], ["", "Z"], ["", "W"]]);

  // Clipped to the grid, as for a .mat variable.
  const mat = [["1", "2"], ["3", "4"]];
  const clipped = wb.pasteStep(mat, 1, 1, [["9", "9"], ["9"]], true);
  clipped.redo(mat);
  assert.deepEqual(mat, [["1", "2"], ["3", "9"]]);
  clipped.undo(mat);
  assert.deepEqual(mat, [["1", "2"], ["3", "4"]]);

  // The step holds the block it replaced, not a copy of a large sheet.
  const big = Array.from({ length: 20000 }, (_, r) => Array.from({ length: 10 }, (_, c) => `${r}:${c}`));
  const one = wb.pasteStep(big, 5, 5, [["v"]], false);
  one.redo(big);
  one.undo(big);
  assert.equal(big[5][5], "5:5");
  assert.equal(big.length, 20000);
});

// ------------------------------------------------------------ dense reading

test("sheets read in dense mode match a sparse read for xlsx, xlsb, xls and ods", () => {
  const aoa = [
    ["name", "qty", "price", "total", "when"],
    // SheetJS writes a Date as local time, so a local midnight is stored as 2024-01-02 in every time zone.
    ["apple", 3, 1.5, null, new Date(2024, 0, 2)],
    ["pear", 0, -2, null, null],
    [null, null, "x&y", true, "z"],
  ];
  for (const type of ["xlsx", "xlsb", "xls", "ods"]) {
    const sheet = XLSX.utils.aoa_to_sheet(aoa, { cellDates: true });
    sheet.D2 = { t: "n", v: 4.5, f: "B2*C2" };
    sheet.D3 = { t: "n", v: 0, f: "B3*C3" };
    const book = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(book, sheet, "Data");
    const bytes = new Uint8Array(XLSX.write(book, { type: "array", bookType: type, cellDates: true }));
    const model = readModel(bytes, type);
    // Reference: SheetJS's sparse read, as the grid used to read it.
    const ref = XLSX.read(bytes, { type: "array", cellDates: true, xlfn: true }).Sheets.Data;
    const rows = XLSX.utils.sheet_to_json(ref, { header: 1, raw: true, defval: "", blankrows: true, range: 0 });
    const cells = model.sheets[0].cells;
    assert.equal(cells.length, rows.length, type);
    rows.forEach((row, r) =>
      row.forEach((v, c) => {
        const addr = XLSX.utils.encode_cell({ r, c });
        const formula = ref[addr]?.f;
        // A true/false cell shows as Excel shows it: TRUE or FALSE.
        const want = formula
          ? "=" + String(formula).replace(/_xlfn\.|_xlws\.|_xlpm\./g, "")
          : v instanceof Date
            ? "2024-01-02"
            : typeof v === "boolean"
              ? (v ? "TRUE" : "FALSE")
              : String(v);
        assert.equal(cells[r][c], want, `${type} ${addr}`);
      }),
    );
    // SheetJS writes formulas into xlsx and ods only, so only those can show one here.
    if (type === "xlsx" || type === "ods") assert.equal(cells[1][3], "=B2*C2", type);
  }
});

// ------------------------------------------------------------ zip writer

test("unchanged entries keep their compressed bytes, and only the edited parts are deflated again", () => {
  const parts = fx.workbookParts();
  const files = {};
  for (const [name, data] of Object.entries(parts)) files[name] = typeof data === "string" ? strToU8(data) : data;
  const orig = zipSync(files, { level: 9 });
  const result = saveWithEdits(orig, [[0, 1, 0, "42"]]);
  assert.equal(result.warning, undefined);
  const before = rawEntries(orig);
  const after = rawEntries(result.bytes);
  assert.deepEqual(Object.keys(after), Object.keys(before));
  for (const name of Object.keys(before)) {
    if (name === "xl/worksheets/sheet1.xml" || name === "xl/workbook.xml") continue;
    assert.equal(Buffer.compare(after[name].data, before[name].data), 0, name);
  }
  assert.equal(after["xl/worksheets/sheet1.xml"].method, 8);
  assert.equal(readBack(result.bytes).Sheets.Sheet1.A2.v, 42);
});

test("a package written with data descriptors is patched and reads back whole", () => {
  const chunks = [];
  const zip = new Zip((err, data) => {
    if (err) throw err;
    chunks.push(data);
  });
  for (const [name, data] of Object.entries(fx.workbookParts())) {
    const file = new ZipDeflate(name, { level: 6 });
    zip.add(file);
    file.push(typeof data === "string" ? strToU8(data) : data, true);
  }
  zip.end();
  const orig = new Uint8Array(Buffer.concat(chunks));
  assert.ok(Object.values(rawEntries(orig)).some((e) => e.flags & 8), "the fixture uses data descriptors");
  const result = saveWithEdits(orig, [[0, 1, 0, "42"]]);
  assert.equal(result.warning, undefined);
  const out = entries(result.bytes);
  const src = entries(orig);
  assert.deepEqual(Object.keys(out), Object.keys(src));
  assert.equal(Buffer.compare(Buffer.from(out["xl/charts/chart1.xml"]), Buffer.from(src["xl/charts/chart1.xml"])), 0);
  assert.equal(readBack(result.bytes).Sheets.Sheet1.A2.v, 42);
});

// --------------------------------------------------------- row targeting

test("new rows land in order before, between and after existing rows", () => {
  const sheet = `<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><dimension ref="A3:A6"/><sheetData><row r="3"><c r="A3"><v>3</v></c></row><row r="6"><c r="A6"><v>6</v></c></row></sheetData></worksheet>`;
  const bytes = packageWith({ "xl/worksheets/sheet1.xml": () => sheet });
  const result = saveWithEdits(bytes, [
    [0, 7, 0, "8"],
    [0, 0, 0, "1"],
    [0, 3, 1, "4b"],
    [0, 4, 0, "5"],
    [0, 2, 1, "3b"],
  ]);
  assert.equal(result.warning, undefined);
  const xml = sheetOf(result.bytes);
  const order = [...xml.matchAll(/<row r="(\d+)"/g)].map((m) => Number(m[1]));
  assert.deepEqual(order, [1, 3, 4, 5, 6, 8]);
  assert.match(xml, /<row r="3"><c r="A3"><v>3<\/v><\/c><c r="B3" t="inlineStr">/);
  assert.match(xml, /<dimension ref="A1:B8"\/>/);
  const back = modelOf(result.bytes).sheets[0].cells;
  assert.deepEqual([back[0][0], back[2][1], back[3][1], back[4][0], back[7][0]], ["1", "3b", "4b", "5", "8"]);
});

test("a shared formula with a dependent outside its range falls back instead of losing it", () => {
  const sheet = `<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData><row r="2"><c r="A2"><v>1</v></c><c r="B2"><f t="shared" ref="B2:B3" si="0">A2*2</f><v>2</v></c></row><row r="3"><c r="A3"><v>1</v></c><c r="B3"><f t="shared" si="0"/><v>2</v></c></row><row r="5"><c r="A5"><v>1</v></c><c r="B5"><f t="shared" si="0"/><v>2</v></c></row></sheetData></worksheet>`;
  const result = saveWithEdits(packageWith({ "xl/worksheets/sheet1.xml": () => sheet }), [[0, 1, 1, "9"]]);
  assert.match(result.warning, /outside its range/);
});

test("shared-formula texts read by scanning match the element-tree reading", () => {
  const rows = [];
  for (let r = 2; r <= 300; r++) {
    const f = r === 2 ? `<f t="shared" ref="C2:C300" si="3">A2&amp;"x"&amp;B$1</f>` : `<f t='shared' si='3'/>`;
    rows.push(`<row r="${r}"><c r="A${r}"><v>${r}</v></c><c r="C${r}" t="str">${f}<v>x</v></c></row>`);
  }
  const plain = `<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData>${rows.join("")}</sheetData></worksheet>`;
  // A comment anywhere in the part makes the reader use the element tree.
  const commented = plain.replace("<sheetData>", "<!-- a note --><sheetData>");
  const a = modelOf(packageWith({ "xl/worksheets/sheet1.xml": () => plain })).sheets[0].cells;
  const b = modelOf(packageWith({ "xl/worksheets/sheet1.xml": () => commented })).sheets[0].cells;
  assert.equal(a[299][2], '=A300&"x"&B$1');
  assert.equal(a[150][2], '=A151&"x"&B$1');
  assert.deepEqual(a, b);
});
