"use strict";
// Tests for saving .xlsx and .xlsm files in place (src/sheet/xlsxPatch.ts,
// used through src/sheet/workbook.ts, built to dist/workbook.js). The
// fixtures come from test/xlsx-fixtures.js; the bytes are read back with
// SheetJS and fflate to check what the saved file really contains.
const test = require("node:test");
const { readModel } = require("./helpers/read-model");
const assert = require("node:assert/strict");
const { unzipSync, strFromU8 } = require("fflate");
const XLSX = require("xlsx");
const wb = require("../dist/workbook.js");
const fx = require("./xlsx-fixtures.js");

const STYLE_PARTS = ["xl/styles.xml", "xl/sharedStrings.xml", "xl/drawings/drawing1.xml", "xl/drawings/_rels/drawing1.xml.rels", "xl/charts/chart1.xml", "xl/comments1.xml", "xl/drawings/vmlDrawing1.vml", "xl/worksheets/_rels/sheet1.xml.rels"];

const entries = (bytes) => unzipSync(bytes);
const textOf = (bytes, name) => strFromU8(entries(bytes)[name]);
const sheetOf = (bytes, name = "xl/worksheets/sheet1.xml") => textOf(bytes, name);

/** Entries whose bytes differ between two packages (names only). */
function changedEntries(before, after) {
  const a = entries(before);
  const b = entries(after);
  const names = new Set([...Object.keys(a), ...Object.keys(b)]);
  return [...names].filter((n) => !a[n] || !b[n] || Buffer.compare(Buffer.from(a[n]), Buffer.from(b[n])) !== 0).sort();
}

/** Read back with SheetJS, keeping formulas and number formats. */
const readBack = (bytes) => XLSX.read(bytes, { type: "array", cellFormula: true, cellStyles: true, cellNF: true });

/** Parse the saved bytes the way the grid does. */
const modelOf = (bytes, fileType = "xlsx") => readModel(bytes, fileType);

/** The cell text the grid shows for a value, used to compare with what was written. */
function expectedText(text) {
  if (text === "" || text.startsWith("=")) return text;
  const t = text.trim();
  if (t === "TRUE" || t === "true") return "TRUE";
  if (t === "FALSE" || t === "false") return "FALSE";
  if (/^-?\d+(\.\d+)?([eE][+-]?\d+)?$/.test(t) && Number.isFinite(Number(t))) return String(Number(t));
  return text;
}

/** A workbook whose first sheet XML is produced by `transform` from the sample sheet. */
function packageWithSheet1(transform, { workbookTransform } = {}) {
  const parts = fx.workbookParts();
  parts["xl/worksheets/sheet1.xml"] = transform(fx.SHEET1);
  if (workbookTransform) parts["xl/workbook.xml"] = workbookTransform(parts["xl/workbook.xml"]);
  return fx.packageOf(parts);
}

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

/** Text that no XML escape can store: any save holding it falls back to the full rewrite. */
const FORCE_REWRITE = "x\uD800y";

// ------------------------------------------------------------------ basics

test("an untouched save returns the opened bytes", () => {
  const orig = fx.buildWorkbook();
  const result = wb.serializeModel(modelOf(orig));
  assert.equal(result.warning, undefined);
  assert.deepEqual(changedEntries(orig, result.bytes), []);
  assert.equal(Buffer.compare(Buffer.from(result.bytes), Buffer.from(orig)), 0);
});

test("saving an edited cell rewrites only its sheet and the workbook calc flag", () => {
  const orig = fx.buildWorkbook();
  const { bytes, warning } = saveWithEdits(orig, [[0, 1, 0, "42"]]);
  assert.equal(warning, undefined);
  assert.deepEqual(changedEntries(orig, bytes), ["xl/workbook.xml", "xl/worksheets/sheet1.xml"]);
  assert.equal(
    textOf(bytes, "xl/workbook.xml").replace(' fullCalcOnLoad="1"', ""),
    textOf(orig, "xl/workbook.xml"),
  );
  assert.match(textOf(bytes, "xl/workbook.xml"), /<calcPr calcId="191029" fullCalcOnLoad="1"\/>/);
});

test("styles, drawings, charts, comments, shared strings and relationships keep their bytes", () => {
  const orig = fx.buildWorkbook();
  const { bytes } = saveWithEdits(orig, [[0, 1, 0, "42"]]);
  const before = entries(orig);
  const after = entries(bytes);
  for (const name of STYLE_PARTS) assert.ok(after[name], `${name} is kept`);
  for (const name of STYLE_PARTS) assert.equal(Buffer.compare(Buffer.from(after[name]), Buffer.from(before[name])), 0, name);
  assert.equal(Buffer.compare(Buffer.from(after["xl/worksheets/sheet2.xml"]), Buffer.from(before["xl/worksheets/sheet2.xml"])), 0);
  assert.equal(Buffer.compare(Buffer.from(after["[Content_Types].xml"]), Buffer.from(before["[Content_Types].xml"])), 0);
  assert.equal(Buffer.compare(Buffer.from(after["xl/_rels/workbook.xml.rels"]), Buffer.from(before["xl/_rels/workbook.xml.rels"])), 0);
});

test("merged cells, column widths, conditional formats, validations and defined names survive", () => {
  const orig = fx.buildWorkbook();
  const { bytes } = saveWithEdits(orig, [[0, 1, 0, "42"]]);
  const sheet = sheetOf(bytes);
  const origSheet = sheetOf(orig);
  for (const tag of ["<cols>", "<mergeCells", "<conditionalFormatting", "<dataValidations", "<drawing ", "<legacyDrawing", "<pageMargins", "<sheetViews>"]) {
    const grab = (xml) => xml.slice(xml.indexOf(tag), xml.indexOf(tag) + 400).split("</")[0];
    assert.equal(grab(sheet), grab(origSheet), tag);
  }
  const read = readBack(bytes);
  assert.deepEqual(read.Sheets.Sheet1["!merges"], [{ s: { r: 0, c: 4 }, e: { r: 0, c: 5 } }]);
  assert.equal(read.Sheets.Sheet1["!cols"][0].wpx, readBack(orig).Sheets.Sheet1["!cols"][0].wpx);
  assert.deepEqual(read.Workbook.Names.map((n) => [n.Name, n.Ref]), [["Total", "Sheet1!$C$5"]]);
});

test("an edited cell reads back with the new value and keeps its number format", () => {
  const { bytes } = saveWithEdits(fx.buildWorkbook(), [[0, 1, 0, "42"]]);
  const cell = readBack(bytes).Sheets.Sheet1.A2;
  assert.equal(cell.v, 42);
  assert.equal(cell.z, "0.00");
  assert.match(sheetOf(bytes), /<c r="A2" s="2"><v>42<\/v><\/c>/);
});

test("an edited cell keeps its fill style index", () => {
  const { bytes } = saveWithEdits(fx.buildWorkbook(), [[0, 2, 0, "9"]]);
  assert.match(sheetOf(bytes), /<c r="A3" s="1"><v>9<\/v><\/c>/);
});

test("text is written as an inline string and reads back exactly, with escaping", () => {
  const { bytes } = saveWithEdits(fx.buildWorkbook(), [[0, 0, 1, "  Cost & <tax> \"q\"  "]]);
  assert.match(sheetOf(bytes), /<c r="B1" s="3" t="inlineStr"><is><t xml:space="preserve">  Cost &amp; &lt;tax&gt; "q"  <\/t><\/is><\/c>/);
  assert.equal(modelOf(bytes).sheets[0].cells[0][1], '  Cost & <tax> "q"  ');
});

test("booleans and numeric-looking text use the same rule as the full rewrite", () => {
  const { bytes } = saveWithEdits(fx.buildWorkbook(), [
    [0, 4, 0, "TRUE"],
    [0, 4, 1, "007"],
    [0, 4, 2, "1e400"],
  ]);
  const row = sheetOf(bytes).match(/<row r="5"[\s\S]*?<\/row>/)[0];
  assert.match(row, /<c r="A5" t="b"><v>1<\/v><\/c>/);
  assert.match(row, /<c r="B5"><v>7<\/v><\/c>/);
  assert.match(row, /<c r="C5" t="inlineStr"><is><t xml:space="preserve">1e400<\/t><\/is><\/c>/);
  assert.doesNotMatch(sheetOf(bytes), /Infinity/);
});

// ---------------------------------------------------------- cells and rows

test("new cells beyond the original extent are inserted in order and the dimension grows", () => {
  const { bytes } = saveWithEdits(fx.buildWorkbook(), [
    [0, 8, 0, "late"],
    [0, 1, 7, "H2 wide"],
    [0, 4, 3, "D5"],
  ]);
  const sheet = sheetOf(bytes);
  assert.match(sheet, /<dimension ref="A1:H9"\/>/);
  const rowNumbers = [...sheet.matchAll(/<row r="(\d+)"/g)].map((m) => Number(m[1]));
  assert.deepEqual(rowNumbers, [...rowNumbers].sort((a, b) => a - b));
  assert.deepEqual(rowNumbers, [1, 2, 3, 4, 5, 9]);
  const read = readBack(bytes).Sheets.Sheet1;
  assert.equal(read.A9.v, "late");
  assert.equal(read.H2.v, "H2 wide");
  assert.equal(read.D5.v, "D5");
  // Row 5 keeps its cells in column order: A5, C5, then the new D5.
  assert.ok(sheet.indexOf('<c r="A5"') < sheet.indexOf('<c r="C5"') && sheet.indexOf('<c r="C5"') < sheet.indexOf('<c r="D5"'));
});

test("clearing a styled cell keeps an empty styled cell; clearing an unstyled cell removes it", () => {
  const { bytes } = saveWithEdits(fx.buildWorkbook(), [
    [0, 1, 1, ""],
    [0, 3, 0, ""],
  ]);
  const sheet = sheetOf(bytes);
  assert.match(sheet, /<c r="B2" s="2"\/>/);
  assert.doesNotMatch(sheet, /<c r="A4"/);
  assert.equal(modelOf(bytes).sheets[0].cells[1][1], "");
  assert.equal(modelOf(bytes).sheets[0].cells[3][0], "");
});

test("a rewritten row loses its spans attribute and an untouched row keeps it", () => {
  const { bytes } = saveWithEdits(fx.buildWorkbook(), [[0, 1, 0, "3"]]);
  const sheet = sheetOf(bytes);
  assert.match(sheet, /<row r="2">/);
  assert.match(sheet, /<row r="5" spans="1:3">/);
});

test("rows and cells with a prefixed namespace are patched with the same prefix", () => {
  const { bytes } = saveWithEdits(fx.buildWorkbook(), [
    [1, 1, 0, "8"],
    [1, 1, 1, "=A2*3"],
  ]);
  const sheet = textOf(bytes, "xl/worksheets/sheet2.xml");
  assert.match(sheet, /<x:c r="A2"><x:v>8<\/x:v><\/x:c>/);
  assert.match(sheet, /<x:c r="B2"><x:f>A2\*3<\/x:f><x:v>24<\/x:v><\/x:c>/);
  assert.doesNotMatch(sheet, /<c /);
  const read = readBack(bytes).Sheets["Notes & Data"];
  assert.equal(read.A2.v, 8);
  assert.equal(read.B2.v, 24);
  assert.equal(read.B2.f, "A2*3");
});

test("an empty sheetData element is expanded to hold the new rows", () => {
  const bytes = packageWithSheet1((xml) => xml.replace(/<sheetData>[\s\S]*<\/sheetData>/, "<sheetData/>").replace('<dimension ref="A1:C5"/>', '<dimension ref="A1"/>'));
  const { bytes: out, warning } = saveWithEdits(bytes, [[0, 0, 0, "hello"]]);
  assert.equal(warning, undefined);
  assert.match(sheetOf(out), /<sheetData><row r="1"><c r="A1" t="inlineStr"><is><t xml:space="preserve">hello<\/t><\/is><\/c><\/row><\/sheetData>/);
  assert.equal(readBack(out).Sheets.Sheet1.A1.v, "hello");
});

// ------------------------------------------------------------------ formulas

test("writing a formula removes calcChain, sets fullCalcOnLoad and stores the computed result", () => {
  const orig = fx.buildWorkbook();
  const { bytes, warning } = saveWithEdits(orig, [[0, 1, 2, "=A2*10"]]);
  assert.equal(warning, undefined);
  const names = Object.keys(entries(bytes));
  assert.equal(names.includes("xl/calcChain.xml"), false);
  assert.equal(textOf(bytes, "[Content_Types].xml").includes("calcChain"), false);
  assert.equal(textOf(bytes, "xl/_rels/workbook.xml.rels").includes("calcChain"), false);
  assert.match(textOf(bytes, "xl/workbook.xml"), /fullCalcOnLoad="1"/);
  const cell = readBack(bytes).Sheets.Sheet1.C2;
  assert.equal(cell.f, "A2*10");
  assert.equal(cell.v, 2 * 10);
});

test("clearing a formula cell drops its formula and the calcChain entry", () => {
  const { bytes } = saveWithEdits(fx.buildWorkbook(), [[0, 4, 2, ""]]);
  assert.equal(entries(bytes)["xl/calcChain.xml"], undefined);
  const cell = readBack(bytes).Sheets.Sheet1.C5;
  assert.equal(cell, undefined);
});

test("a number edit marks the workbook for recalculation so dependent results refresh", () => {
  const orig = fx.buildWorkbook();
  const { bytes } = saveWithEdits(orig, [[0, 1, 0, "10"]]);
  assert.match(textOf(bytes, "xl/workbook.xml"), /fullCalcOnLoad="1"/);
  // calcChain stays because no formula was added or removed.
  assert.ok(entries(bytes)["xl/calcChain.xml"]);
});

test("overwriting a shared-formula master gives its dependents their own formulas", () => {
  const { bytes, warning } = saveWithEdits(fx.buildWorkbook(), [[0, 2, 1, "77"]]);
  assert.equal(warning, undefined);
  const read = readBack(bytes).Sheets.Sheet1;
  assert.equal(read.B3.v, 77);
  assert.equal(read.B3.f, undefined);
  assert.equal(read.B4.f, "A4*2");
  assert.equal(read.B4.v, 10);
  assert.doesNotMatch(sheetOf(bytes), /t="shared"/);
});

test("an expanded shared formula keeps the _xlfn prefix of a function outside the typed-name list", () => {
  const sheet = fx.SHEET1.replace('<f t="shared" ref="B3:B4" si="0">A3*2</f>', '<f t="shared" ref="B3:B4" si="0">_xlfn.XLOOKUP(A3,A2:A4,A2:A4)</f>');
  const bytes = packageWithSheet1(() => sheet);
  const { bytes: out, warning } = saveWithEdits(bytes, [[0, 2, 1, "1"]]);
  assert.equal(warning, undefined);
  // The dependent one row down shifts its relative references: A2:A4 becomes A3:A5.
  assert.match(sheetOf(out), /<c r="B4" s="2"><f>_xlfn\.XLOOKUP\(A4,A3:A5,A3:A5\)<\/f>/);
});

test("a formula whose result is an error Excel has no code for is stored as 0, as the full rewrite does", () => {
  const { bytes, warning } = saveWithEdits(fx.buildWorkbook(), [[0, 1, 2, "=C2"]]);
  assert.equal(warning, undefined);
  assert.match(sheetOf(bytes), /<c r="C2" s="2"><f>C2<\/f><v>0<\/v><\/c>/);
});

test("a new cell in a row with its own style takes that style, as the empty cell it replaces would show", () => {
  const bytes = packageWithSheet1((xml) =>
    xml.replace("</sheetData>", '<row r="7" s="3" customFormat="1"><c r="A7" s="3"><v>1</v></c></row></sheetData>'),
  );
  const { bytes: out } = saveWithEdits(bytes, [[0, 6, 1, "bold"]]);
  assert.match(sheetOf(out), /<c r="B7" s="3" t="inlineStr">/);
});

test("a new cell in a column with a default style takes that style", () => {
  const bytes = packageWithSheet1((xml) => xml.replace("<cols>", '<cols><col min="4" max="4" width="9" style="2" customWidth="1"/>'));
  const { bytes: out } = saveWithEdits(bytes, [[0, 0, 3, "x"]]);
  assert.match(sheetOf(out), /<c r="D1" s="2" t="inlineStr">/);
});

test("overwriting one dependent of a shared formula leaves the master and the rest of the group", () => {
  const { bytes: out, warning } = saveWithEdits(fx.buildWorkbook(), [[0, 3, 1, "99"]]);
  assert.equal(warning, undefined);
  const sheet = sheetOf(out);
  assert.match(sheet, /<f t="shared" ref="B3:B4" si="0">A3\*2<\/f>/);
  assert.equal(readBack(out).Sheets.Sheet1.B4.v, 99);
});

test("a formula that errors is stored as an error cell", () => {
  const { bytes } = saveWithEdits(fx.buildWorkbook(), [[0, 1, 2, "=1/0"]]);
  assert.match(sheetOf(bytes), /<c r="C2" s="2" t="e"><f>1\/0<\/f><v>#DIV\/0!<\/v><\/c>/);
});

test("a formula that yields text is stored as a string result", () => {
  const { bytes } = saveWithEdits(fx.buildWorkbook(), [[0, 1, 2, '="a"&"b"']]);
  assert.match(sheetOf(bytes), /<c r="C2" s="2" t="str"><f>"a"&amp;"b"<\/f><v>ab<\/v><\/c>/);
});

// --------------------------------------------------------- package kinds

test("an xlsm keeps vbaProject.bin byte-identical and its macro content type", () => {
  const orig = fx.buildWorkbook({ macro: true });
  const { bytes, warning } = saveWithEdits(orig, [[0, 1, 0, "42"]], "xlsm");
  assert.equal(warning, undefined);
  assert.equal(Buffer.compare(Buffer.from(entries(bytes)["xl/vbaProject.bin"]), Buffer.from(entries(orig)["xl/vbaProject.bin"])), 0);
  assert.match(textOf(bytes, "[Content_Types].xml"), /macroEnabled\.main\+xml/);
  assert.match(textOf(bytes, "[Content_Types].xml"), /application\/vnd\.ms-office\.vbaProject/);
  assert.deepEqual(changedEntries(orig, bytes), ["xl/workbook.xml", "xl/worksheets/sheet1.xml"]);
  assert.equal(readBack(bytes).Sheets.Sheet1.A2.v, 42);
});

test("the calcPr element is created in schema order when the workbook has none", () => {
  const bytes = packageWithSheet1((xml) => xml, {
    workbookTransform: (xml) => xml.replace('<calcPr calcId="191029"/>', ""),
  });
  const { bytes: out } = saveWithEdits(bytes, [[0, 0, 0, "x"]]);
  const workbook = textOf(out, "xl/workbook.xml");
  assert.match(workbook, /<\/definedNames>\s*<calcPr fullCalcOnLoad="1"\/>\s*<\/workbook>/);
});

test("a Save As to another workbook type warns that the rewrite drops formatting", () => {
  const model = modelOf(fx.buildWorkbook());
  for (const type of ["xlsm", "ods", "xls"]) {
    const result = wb.serializeModel(wb.retarget(model, type));
    assert.match(result.warning, /rebuilds it from its cell values/, type);
    assert.equal(readBack(result.bytes).Sheets.Sheet1.A2.v, 2, type);
  }
  // Delimited text has no formatting to lose.
  assert.equal(wb.serializeModel(wb.retarget(model, "csv")).warning, undefined);
});

test("a backup restores with its formatting for later saves", () => {
  const orig = fx.buildWorkbook();
  const model = modelOf(orig);
  model.sheets[0].cells[1][0] = "11";
  const backup = wb.backupBytes(model);
  const restored = modelOf(backup);
  restored.sheets[0].cells[2][0] = "12";
  const saved = wb.serializeModel(restored).bytes;
  for (const name of STYLE_PARTS) assert.equal(Buffer.compare(Buffer.from(entries(saved)[name]), Buffer.from(entries(orig)[name])), 0, name);
  assert.match(sheetOf(saved), /<cols><col min="1" max="1" width="20" customWidth="1"\/>/);
  assert.equal(readBack(saved).Sheets.Sheet1.A3.v, 12);
  assert.equal(readBack(saved).Sheets.Sheet1.A2.v, 11);
});

// ------------------------------------------------------------ fallbacks

test("a changed cell inside an array formula range falls back to a rewrite with a warning", () => {
  const bytes = packageWithSheet1((xml) => xml.replace('<c r="C2" s="2"><f>A2*B2</f><v>3</v></c>', '<c r="C2" s="2"><f t="array" ref="C2:C3">A2:A3*2</f><v>3</v></c>'));
  const { bytes: out, warning } = saveWithEdits(bytes, [[0, 2, 2, "5"]]);
  assert.match(warning, /cannot keep the original formatting/);
  assert.match(warning, /array formula/);
  // The rewritten file still holds every value, including the edit.
  const read = readBack(out).Sheets.Sheet1;
  assert.equal(read.C3.v, 5);
  assert.equal(read.A4.v, 5);
});

test("a cell with dynamic array metadata falls back with a warning", () => {
  const bytes = packageWithSheet1((xml) => xml.replace('<c r="A2" s="2"><v>2</v></c>', '<c r="A2" s="2" cm="1"><v>2</v></c>'));
  const { warning } = saveWithEdits(bytes, [[0, 1, 0, "3"]]);
  assert.match(warning, /dynamic array/);
});

test("comments inside sheetData fall back with a warning", () => {
  const bytes = packageWithSheet1((xml) => xml.replace("<row r=\"3\"", "<!-- note --><row r=\"3\""));
  const { warning } = saveWithEdits(bytes, [[0, 1, 0, "3"]]);
  assert.match(warning, /comment or CDATA/);
});

test("sheet XML that declares a non-UTF-8 encoding falls back with a warning", () => {
  const bytes = packageWithSheet1((xml) => xml.replace('encoding="UTF-8"', 'encoding="windows-1252"'));
  const { warning } = saveWithEdits(bytes, [[0, 1, 0, "3"]]);
  assert.match(warning, /not UTF-8/);
});

test("control characters such as a pasted Word line break are written as _xHHHH_ escapes and patch", () => {
  const { bytes, warning } = saveWithEdits(fx.buildWorkbook(), [[0, 1, 0, "line1\u000bline2\u0001\ufffe"]]);
  assert.equal(warning, undefined);
  assert.match(sheetOf(bytes), /line1_x000B_line2_x0001__xFFFE_/);
  assert.ok(entries(bytes)["xl/charts/chart1.xml"], "the chart survives");
  assert.equal(modelOf(bytes).sheets[0].cells[1][0], "line1\u000bline2\u0001\ufffe");
});

test("text XML cannot store even escaped (a lone surrogate) falls back with a warning", () => {
  const { warning } = saveWithEdits(fx.buildWorkbook(), [[0, 1, 0, FORCE_REWRITE]]);
  assert.match(warning, /characters XML cannot store/);
});

test("a typed post-2007 function gets the _xlfn prefix, but not inside a string literal", () => {
  const { bytes, warning } = saveWithEdits(fx.buildWorkbook(), [
    [0, 1, 2, '=concat(A2,"x")'],
    [0, 4, 3, '="CONCAT("&A2'],
  ]);
  assert.equal(warning, undefined);
  assert.match(sheetOf(bytes), /<f>_xlfn\.CONCAT\(A2,"x"\)<\/f>/);
  assert.match(sheetOf(bytes), /<f>"CONCAT\("&amp;A2<\/f>/);
  assert.equal(readBack(bytes).Sheets.Sheet1.C2.f, 'CONCAT(A2,"x")');
});

test("a sheet list that no longer matches the package is not patched", () => {
  const orig = fx.buildWorkbook();
  const model = modelOf(orig);
  model.sheets[0].name = "Renamed";
  model.sheets[0].cells[1][0] = "3";
  const result = wb.serializeModel(model);
  assert.match(result.warning, /sheet list changed/);
});

test("rows out of order fall back with a warning", () => {
  // Swap rows 2 and 3 so the sheet lists them out of order.
  const bytes = packageWithSheet1((xml) => xml.replace(/(<row r="2"[\s\S]*?<\/row>)\s*(<row r="3"[\s\S]*?<\/row>)/, "$2$1"));
  const { warning } = saveWithEdits(bytes, [[0, 1, 0, "3"]]);
  assert.match(warning, /out of order/);
});

test("a shared-formula master whose dependent has no known formula text falls back with a warning", () => {
  const model = modelOf(fx.buildWorkbook());
  // B4 (row 3, column 1) is the dependent; forget its formula text.
  model.xlsx.formulas[0].delete("3:1");
  model.sheets[0].cells[2][1] = "5";
  const result = wb.serializeModel(model);
  assert.match(result.warning, /no formula text is known/);
});

// ------------------------------------------------------ randomized checks

/** Seeded generator so a failure can be reproduced. */
function random(seed) {
  let s = seed >>> 0;
  return () => {
    s = (s + 0x6d2b79f5) >>> 0;
    let t = s;
    t = Math.imul(t ^ (t >>> 15), t | 1);
    t ^= t + Math.imul(t ^ (t >>> 7), t | 61);
    return ((t ^ (t >>> 14)) >>> 0) / 4294967296;
  };
}

const SAMPLE_VALUES = ["12", "-3.5", "1e3", "007", "apple", " spaced ", "a&b<c>", "TRUE", "false", "", "x y z", "2026-01-02"];

test("random edits read back with the values that were written", () => {
  for (let seed = 1; seed <= 25; seed++) {
    const rnd = random(seed);
    const orig = fx.buildWorkbook();
    const model = modelOf(orig);
    const edits = [];
    const count = 1 + Math.floor(rnd() * 12);
    for (let k = 0; k < count; k++) {
      const r = Math.floor(rnd() * 12);
      const c = Math.floor(rnd() * 6);
      const text = SAMPLE_VALUES[Math.floor(rnd() * SAMPLE_VALUES.length)];
      edits.push([r, c, text]);
      const sheet = model.sheets[0];
      while (sheet.cells.length <= r) sheet.cells.push(new Array(sheet.cells[0].length).fill(""));
      while (sheet.cells[r].length <= c) sheet.cells[r].push("");
      sheet.cells[r][c] = text;
    }
    const { bytes, warning } = wb.serializeModel(model);
    assert.equal(warning, undefined, `seed ${seed}`);
    const back = modelOf(bytes).sheets[0].cells;
    model.sheets[0].cells.forEach((row, r) =>
      row.forEach((text, c) => {
        if (text.startsWith("=")) return;
        assert.equal(back[r]?.[c] ?? "", expectedText(text), `seed ${seed} cell ${r},${c} (${JSON.stringify(text)})`);
      }),
    );
  }
});

// ------------------------------------------------------- table headers

test("editing a table header falls back with a warning, while body cells still patch", () => {
  const bytes = fx.buildWorkbook({ table: true });
  assert.equal(saveWithEdits(bytes, [[0, 1, 0, "9"]]).warning, undefined);
  assert.match(saveWithEdits(bytes, [[0, 0, 0, "Customer"]]).warning, /table header/);
  assert.match(saveWithEdits(bytes, [[0, 0, 2, ""]]).warning, /table header/);
});

// ------------------------------------------------------ formula text

test("storedFormula prefixes post-2007 functions only, never text in quotes or sheet names", () => {
  const stored = wb.storedFormula;
  assert.equal(stored("IFS(TRUE,'Days (2024)'!A1+1)"), "_xlfn.IFS(TRUE,'Days (2024)'!A1+1)");
  assert.equal(stored('"IFS(1)"&XLOOKUP(1,A1:A2,A1:A2)'), '"IFS(1)"&_xlfn.XLOOKUP(1,A1:A2,A1:A2)');
  assert.equal(stored("CEILING.PRECISE(2.1)"), "_xlfn.CEILING.PRECISE(2.1)");
  assert.equal(stored("FILTER(A1:A5,B1:B5)"), "_xlfn._xlws.FILTER(A1:A5,B1:B5)");
  assert.equal(stored("sort(A1:A3)"), "_xlfn._xlws.SORT(A1:A3)");
  for (const unchanged of ["_xlfn.DAYS(1)", "MYIFS(1)", "LOG10(A1)", "NETWORKDAYS.INTL(A1,B1)", "WORKDAY.INTL(A1,2)", "ISO.CEILING(2)", "ECMA.CEILING(2,1)"]) {
    assert.equal(stored(unchanged), unchanged);
  }
});

test("shiftFormula moves relative references and leaves literals, sheet names and absolute references alone", () => {
  const shift = wb.shiftFormula;
  assert.equal(shift('"A2"&LOG10(A2)', 1, 0), '"A2"&LOG10(A3)');
  assert.equal(shift("Q1!A2+1", 1, 0), "Q1!A3+1");
  assert.equal(shift("'Q 1'!$A2*B$2", 1, 1), "'Q 1'!$A3*C$2");
  assert.equal(shift("$A$1+A1", 2, 2), "$A$1+C3");
  assert.equal(shift("SUM(A:A)+SUM(2:2)", 1, 1), "SUM(B:B)+SUM(3:3)");
  assert.equal(shift("A1E2+LOG10(A1)", 1, 0), "A1E2+LOG10(A2)");
  assert.equal(shift("T[[#This Row],[A1]]+A1", 1, 0), "T[[#This Row],[A1]]+A2");
  assert.equal(shift("A1", -1, 0), "#REF!");
});

test("formulaProblem accepts formulas Excel reads and reports the ones it refuses", () => {
  for (const ok of ["SUM(A1:A3)", "{1,2}", "'Days (2024)'!A1", "A1%", "-A1", '"a""b"', "SUM(A1,(B1))", "T[[#This Row],[Qty]]"]) {
    assert.equal(wb.formulaProblem(ok), null, ok);
  }
  assert.match(wb.formulaProblem("SUM("), /parentheses/);
  assert.match(wb.formulaProblem("SUM(A1))"), /unmatched/);
  assert.match(wb.formulaProblem('"open'), /unterminated/);
  assert.match(wb.formulaProblem("1+"), /operator/);
  assert.match(wb.formulaProblem("  "), /empty/);
});

test("a formula Excel cannot read is saved as text with a warning, and valid formulas stay formulas", () => {
  const bytes = fx.buildWorkbook();
  const result = saveWithEdits(bytes, [
    [0, 6, 0, "=SUM("],
    [0, 7, 0, "=SUM(A2:A4)"],
  ]);
  assert.equal(result.warning, undefined);
  assert.match(result.formulaWarning, /1 formula\(s\) as plain text.*Sheet1!A7/);
  const sheet = readBack(result.bytes).Sheets.Sheet1;
  assert.equal(sheet.A7.v, "=SUM(");
  assert.equal(sheet.A8.f, "SUM(A2:A4)");
});

test("a formula Excel cannot read is also kept as text by the full rewrite", () => {
  const result = saveWithEdits(fx.buildWorkbook(), [
    [0, 1, 1, FORCE_REWRITE],
    [0, 7, 0, "=SUM("],
  ]);
  assert.match(result.warning, /cannot keep the original formatting/);
  assert.match(result.formulaWarning, /plain text.*Sheet1!A8/);
  assert.equal(readBack(result.bytes).Sheets.Sheet1.A8.v, "=SUM(");
});

test("a post-2007 function typed into a patched cell is written with its _xlfn prefix", () => {
  const result = saveWithEdits(fx.buildWorkbook(), [[0, 1, 3, "=XLOOKUP(2,A2:A4,A2:A4)"]]);
  assert.match(sheetOf(result.bytes), /<f>_xlfn\.XLOOKUP\(2,A2:A4,A2:A4\)<\/f>/);
});

test("the full rewrite keeps the _xlfn prefix of a typed post-2007 function", () => {
  const result = saveWithEdits(fx.buildWorkbook(), [
    [0, 1, 1, FORCE_REWRITE],
    [0, 5, 2, '=CONCAT("a","b")'],
  ]);
  assert.match(sheetOf(result.bytes), /_xlfn\.CONCAT\(/);
});

// ------------------------------------------------- shared formulas from XML

const SHARED_SHEET = `<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><dimension ref="A1:C3"/><sheetData>
<row r="1"><c r="A1"><v>1</v></c></row>
<row r="2"><c r="A2"><v>1</v></c><c r="B2"><f t="shared" ref="B2:B3" si="0">"A2"&amp;LOG10(A2)</f><v>1</v></c><c r="C2"><f t="shared" ref="C2:C3" si="1">ATAN2(A2,1)&amp;"B2"</f><v>1</v></c></row>
<row r="3"><c r="A3"><v>1</v></c><c r="B3"><f t="shared" si="0"/><v>1</v></c><c r="C3"><f t="shared" si="1"/><v>1</v></c></row>
</sheetData></worksheet>`;

test("shared-formula dependents read as Excel gives them, with string literals and cell-like text intact", () => {
  const model = modelOf(packageWithSheet1(() => SHARED_SHEET));
  assert.equal(model.sheets[0].cells[2][1], '="A2"&LOG10(A3)');
  assert.equal(model.sheets[0].cells[2][2], '=ATAN2(A3,1)&"B2"');
});

test("overwriting a shared master gives its dependent the text Excel would give", () => {
  const result = saveWithEdits(packageWithSheet1(() => SHARED_SHEET), [[0, 1, 1, "5"]]);
  assert.equal(result.warning, undefined);
  assert.match(sheetOf(result.bytes), /<c r="B3"><f>"A2"&amp;LOG10\(A3\)<\/f>/);
  assert.match(sheetOf(result.bytes), /<c r="C3"><f t="shared" si="1"\/>/);
});

const PREFIXED_SHARED_SHEET = `<x:worksheet xmlns:x="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><x:sheetData><x:row r='3'><x:c r='A3'><x:f t='shared' ref='A3:A4' si='0'>B3*2</x:f><x:v>3</x:v></x:c><x:c r='B3'><x:v>1.5</x:v></x:c></x:row><x:row r="4"><x:c r="A4"><x:f t="shared" si="0"/><x:v>3</x:v></x:c><x:c r="B4"><x:v>2</x:v></x:c></x:row></x:sheetData></x:worksheet>`;

test("a shared dependent written with single quotes or a prefix is read and expanded on master overwrite", () => {
  const bytes = packageWithSheet1(() => PREFIXED_SHARED_SHEET);
  assert.equal(modelOf(bytes).sheets[0].cells[3][0], "=B4*2");
  const result = saveWithEdits(bytes, [[0, 2, 0, "7"]]);
  assert.equal(result.warning, undefined);
  assert.match(sheetOf(result.bytes), /<x:c r="A4"><x:f>B4\*2<\/x:f>/);
});

test("a dimension is extended to the left and upward when content lands above or left of it", () => {
  const sheet = `<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><dimension ref="B2:C3"/><sheetData><row r="2"><c r="B2"><v>1</v></c></row><row r="3"><c r="C3"><v>2</v></c></row></sheetData></worksheet>`;
  const result = saveWithEdits(packageWithSheet1(() => sheet), [[0, 0, 0, "top-left"]]);
  assert.match(sheetOf(result.bytes), /<dimension ref="A1:C3"\/>/);
  assert.equal(readBack(result.bytes).Sheets.Sheet1.A1.v, "top-left");
});

test("a literal _x0041_ is escaped so Excel shows it unchanged, in a patch and in the rewrite", () => {
  // Excel decodes _xHHHH_ in string values, so the literal underscore is written as _x005F_.
  const patched = saveWithEdits(fx.buildWorkbook(), [[0, 0, 0, "a_x0041_b"]]);
  assert.match(sheetOf(patched.bytes), /<t xml:space="preserve">a_x005F_x0041_b<\/t>/);
  const rewritten = saveWithEdits(fx.buildWorkbook(), [
    [0, 0, 0, "a_x0041_b"],
    [0, 1, 1, FORCE_REWRITE],
  ]);
  assert.match(sheetOf(rewritten.bytes), /a_x005F_x0041_b/);
  assert.equal(readBack(patched.bytes).Sheets.Sheet1.A1.v, "a_x0041_b");
});

test("a sheet renamed in the model with no cell edits is written with its new name and a warning", () => {
  const model = modelOf(fx.buildWorkbook());
  model.sheets[0].name = "Renamed";
  const result = wb.serializeModel(model);
  assert.match(result.warning, /sheet list/);
  assert.equal(readBack(result.bytes).SheetNames[0], "Renamed");
});

// ----------------------------------------------- row and column inserts

test("structuralEdit says when existing cells move, and an insert that moves them is rewritten with a warning", () => {
  const cells = [
    ["a", ""],
    ["b", "c"],
  ];
  assert.deepEqual(wb.structuralEdit(cells, "addRow", 1).cells, [["a", ""], ["", ""], ["b", "c"]]);
  assert.deepEqual(wb.structuralEdit(cells, "delRow", 0).cells, [["b", "c"]]);
  assert.equal(wb.structuralEdit(cells, "addRow", 2).movesCells, false);
  assert.equal(wb.structuralEdit(cells, "addRow", 0).movesCells, true);
  assert.equal(wb.structuralEdit(cells, "delRow", 1).movesCells, false);
  assert.equal(wb.structuralEdit(cells, "delRow", 0).movesCells, true);
  assert.equal(wb.structuralEdit(cells, "addCol", 2).movesCells, false);
  assert.equal(wb.structuralEdit(cells, "delCol", 0).movesCells, true);

  const model = modelOf(fx.buildWorkbook());
  const inserted = wb.structuralEdit(model.sheets[0].cells, "addRow", 1);
  model.sheets[0].cells = inserted.cells;
  model.sheets[0].shifts = inserted.movesCells ? 1 : 0;
  assert.match(wb.serializeModel(model).warning, /inserted or deleted/);

  // Undoing the insert brings back the opened grid, so the save is patched again.
  model.sheets[0].cells = wb.structuralEdit(inserted.cells, "delRow", 1).cells;
  model.sheets[0].shifts = 0;
  assert.equal(wb.serializeModel(model).warning, undefined);
});

// --------------------------------------------------------- backups

test("a backup restores the cell text, row shifts and original package exactly", () => {
  const orig = fx.buildWorkbook();
  const model = modelOf(orig);
  model.sheets[0].cells[1][0] = "02134";
  const inserted = wb.structuralEdit(model.sheets[0].cells, "addRow", 3);
  model.sheets[0].cells = inserted.cells;
  model.sheets[0].shifts = 1;

  const restored = modelOf(wb.backupBytes(model));
  assert.equal(restored.sheets[0].cells[1][0], "02134");
  assert.equal(restored.sheets[0].cells.length, inserted.cells.length);
  assert.equal(restored.sheets[0].shifts, 1);
  assert.deepEqual(restored.xlsx.bytes, orig);
  assert.match(wb.serializeModel(restored).warning, /inserted or deleted/);
});

test("a backup of an unchanged workbook saves to the original bytes", () => {
  const orig = fx.buildWorkbook();
  assert.deepEqual(wb.serializeModel(modelOf(wb.backupBytes(modelOf(orig)))).bytes, orig);
});

test("a backup that was cut short is refused rather than opened as another workbook", () => {
  const backup = wb.backupBytes(modelOf(fx.buildWorkbook()));
  assert.throws(() => modelOf(backup.subarray(0, 40)), /damaged/);
});

test("a backup of a CSV model is the same bytes as a save", () => {
  const model = readModel(new TextEncoder().encode("a,b\n1,2\n"), "csv");
  assert.deepEqual(wb.backupBytes(model), wb.serializeModel(model).bytes);
});

test("shared strings stay right when workbooks are opened one after another", () => {
  const book = (words) => {
    const out = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(out, XLSX.utils.aoa_to_sheet([words, [1, ...words]]), "S");
    return new Uint8Array(XLSX.write(out, { type: "array", bookType: "xlsx", bookSST: true }));
  };
  const a = book(["alpha", "beta"]);
  const b = book(["gamma", "delta", "alpha"]);
  const cellsOf = (bytes) => readModel(bytes, "xlsx").sheets[0].cells;
  assert.deepEqual(cellsOf(a), [["alpha", "beta", ""], ["1", "alpha", "beta"]]);
  assert.deepEqual(cellsOf(b), [["gamma", "delta", "alpha", ""], ["1", "gamma", "delta", "alpha"]]);
  assert.deepEqual(cellsOf(a), [["alpha", "beta", ""], ["1", "alpha", "beta"]]);
});
