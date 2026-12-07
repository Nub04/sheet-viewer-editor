"use strict";
// Regression tests for the fixes from the verification of the Excel track:
// formulas Excel refuses to open, spill references, formula references that
// follow row and column inserts and deletes, the full rewrite after such a
// move, an insert taken back by a delete, a package with a repeated entry
// name, and the grid's cell diff while a cell is being typed into.
const test = require("node:test");
const assert = require("node:assert/strict");
const { unzipSync, zipSync, strFromU8, strToU8 } = require("fflate");
const XLSX = require("xlsx");
const wb = require("../dist/workbook.js");
const fx = require("./xlsx-fixtures.js");
const { installDom, flush } = require("./webview-logic-dom.js");
const { loadTs } = require("./helpers/bundle");

const sheetXml = (bytes) => strFromU8(unzipSync(bytes)["xl/worksheets/sheet1.xml"]);
const workbookXml = (bytes) => strFromU8(unzipSync(bytes)["xl/workbook.xml"]);

function setCell(model, si, r, c, text) {
  const sheet = model.sheets[si];
  while (sheet.cells.length <= r) sheet.cells.push(new Array(sheet.cells[0].length).fill(""));
  while (sheet.cells[r].length <= c) sheet.cells[r].push("");
  sheet.cells[r][c] = text;
}

/** Run a structural op the way the provider does: cells, formula references, then the move log. */
function structural(model, si, op, index) {
  const step = wb.structuralStep(model.sheets[si].cells, op, index);
  const refs = wb.referenceStep(model, si, step);
  const redo = () => {
    step.redo(model.sheets[si].cells);
    refs.redo(model);
    wb.noteMove(model.sheets[si], step, true);
  };
  const undo = () => {
    refs.undo(model);
    step.undo(model.sheets[si].cells);
    wb.noteMove(model.sheets[si], step, false);
  };
  redo();
  return { redo, undo };
}

// ------------------------------------------------------------ formula syntax

// Each of these passed the check, was saved as a formula, and Excel refused to open the file.
const REFUSED_BY_EXCEL = ["{1;;2}", "{1+1}", "TRUE FALSE", "A1[1]", "{}", "{,}", "{1,}", "{-}", "{TRUE+1}", '"a":"b"', "LAMBDA()", "LET(x)", "LET(1,1,1)"];
// Each of these Excel opened in the same test.
const OPENED_BY_EXCEL = ["A1", "{#REF!}", "{1,#DIV/0!}", "A1..A2", "XFE1", "SUM(A1;;B1)"];

test("formulaProblem refuses the 13 formulas Excel would not open and still accepts the controls", () => {
  for (const bad of REFUSED_BY_EXCEL) assert.notEqual(wb.formulaProblem(bad), null, bad);
  for (const good of OPENED_BY_EXCEL) assert.equal(wb.formulaProblem(good), null, good);
  // Excel opens LET(x,1) only by rewriting it, so it is refused with the other short LETs.
  assert.notEqual(wb.formulaProblem("LET(x,1)"), null);
  for (const bad of ["{1 2}", "{-\"a\"}", "{$1}", "{1}:A1", "A1:TRUE", "A1:\"b\"", "LET(x1,1,x1)", "LET(TRUE,1,1)", "LAMBDA(1+1,2)", "A1:B2#", "Name#"]) {
    assert.notEqual(wb.formulaProblem(bad), null, bad);
  }
  for (const good of ["{-1,\"a\";TRUE,#N/A}", "{1,2;3,4}", "LET(x,1,x)", "LET(x,1,y,2,x+y)", "_xlfn.LET(_xlpm.x,1,_xlpm.x)", "LAMBDA(x,y,x+y)(1,2)", "LAMBDA(1)", "Tbl1[@Qty]*5", "Table1[Col]", "TRUE", "IF(TRUE,1,0)", "#REF!:A1", "1:3", "A:C", "INDEX(A1:A3,1):A3"]) {
    assert.equal(wb.formulaProblem(good), null, good);
  }
});

test("every formula the fixtures hold passes the check, so none is demoted to text", () => {
  for (const options of [{}, { table: true }, { table: true, totals: true }, { macro: true }]) {
    const model = wb.parseModel(fx.buildWorkbook(options), options.macro ? "xlsm" : "xlsx");
    for (const sheet of model.sheets) {
      for (const [formula] of Object.values(sheet.fc ?? {})) assert.equal(wb.formulaProblem(formula.slice(1)), null, formula);
    }
  }
});

test("the 13 refused formulas are saved as text with the formula warning, and the file reads back", () => {
  const model = wb.parseModel(fx.buildWorkbook(), "xlsx");
  REFUSED_BY_EXCEL.forEach((f, i) => setCell(model, 0, 10 + i, 0, "=" + f));
  const result = wb.serializeModel(model);
  assert.equal(result.warning, undefined);
  assert.match(result.formulaWarning, /13 formula/);
  assert.doesNotMatch(sheetXml(result.bytes), /<c r="A1[1-9]"[^>]*><f>|<c r="A2[0-3]"[^>]*><f>/);
  assert.equal(wb.parseModel(result.bytes, "xlsx").sheets[0].cells[10][0], "={1;;2}");
});

// ------------------------------------------------------------ spill references

test("a typed spill reference is stored as _xlfn.ANCHORARRAY, and ANCHORARRAY and SINGLE keep their prefix", () => {
  assert.equal(wb.storedFormula("SUM(D1#)"), "SUM(_xlfn.ANCHORARRAY(D1))");
  assert.equal(wb.storedFormula("'My Sheet'!D1#+1"), "_xlfn.ANCHORARRAY('My Sheet'!D1)+1");
  assert.equal(wb.storedFormula("OFFSET(A1,1,1)#"), "_xlfn.ANCHORARRAY(OFFSET(A1,1,1))");
  assert.equal(wb.storedFormula('"#"&A1'), '"#"&A1');
  // A file formula shows without its prefix and gets it back when written.
  assert.equal(wb.storedFormula("SUM(ANCHORARRAY(D1))"), "SUM(_xlfn.ANCHORARRAY(D1))");
  assert.equal(wb.storedFormula("SINGLE(A1:A3)"), "_xlfn.SINGLE(A1:A3)");
  assert.equal(wb.formulaProblem("SUM(D1#)"), null);
  assert.equal(wb.formulaProblem("Sheet1!D1#"), null);
  assert.equal(wb.formulaProblem("ROWS(OFFSET(A1,1,0)#)"), null);
  // Excel refuses a file with ROWS(_xlfn.ANCHORARRAY(_xlfn.SEQUENCE(4))): "#" needs a reference, not an array.
  for (const bad of ["ROWS(SEQUENCE(4)#)", "(A1)#", "SUM(A1:A3)#"]) assert.notEqual(wb.formulaProblem(bad), null, bad);

  const model = wb.parseModel(fx.buildWorkbook(), "xlsx");
  setCell(model, 0, 6, 0, "=SUM(B3#)");
  const result = wb.serializeModel(model);
  assert.equal(result.warning, undefined);
  assert.equal(result.formulaWarning, undefined);
  assert.match(sheetXml(result.bytes), /<c r="A7"[^>]*><f>SUM\(_xlfn\.ANCHORARRAY\(B3\)\)<\/f>/);
});

// ------------------------------------------------------------ references follow moves

test("movedFormula adjusts references the way Excel does on insert and delete", () => {
  const row = (at, insert) => ({ axis: "row", at, insert });
  const col = (at, insert) => ({ axis: "col", at, insert });
  const cases = [
    ["A2*B2", row(0, true), true, "A3*B3"],
    ["SUM($A$1:A5)+S!B3+'Other'!A3", row(0, true), true, "SUM($A$2:A6)+S!B4+'Other'!A3"],
    ["SUM(A1:A5)", row(0, false), true, "SUM(A1:A4)"],
    ["SUM(A1:A5)", row(4, false), true, "SUM(A1:A4)"],
    ["SUM(A1:A5)", row(5, true), true, "SUM(A1:A5)"],
    ["A5+SUM(A5:B5)+S!A5", row(4, false), true, "#REF!+SUM(#REF!)+S!#REF!"],
    ["SUM(1:3)+SUM(B:D)", row(1, true), true, "SUM(1:4)+SUM(B:D)"],
    ["SUM(1:3)+SUM(B:D)", col(1, false), true, "SUM(1:3)+SUM(B:C)"],
    ["Sheet1:Sheet3!A1+[1]S!A2+A3", row(0, true), true, "Sheet1:Sheet3!A1+[1]S!A2+A4"],
    ["Other!A1+A1", row(0, true), false, "Other!A1+A1"],
    ["s!A1:B2 + A1", row(0, true), false, "s!A2:B3 + A1"],
    ['"A1"&T(A1)', row(0, true), true, '"A1"&T(A2)'],
    ["A1048576", row(0, true), true, "#REF!"],
    ["C1*$C$2", col(0, true), true, "D1*$D$2"],
    ["S!A1:S!B2+1", row(0, true), false, "S!A2:S!B3+1"],
    ["Other!A1:Other!B2+A5", row(0, true), true, "Other!A1:Other!B2+A6"],
    ["Other!A1:B2+A5", row(0, true), true, "Other!A1:B2+A6"],
  ];
  for (const [formula, move, local, expected] of cases) {
    assert.equal(wb.movedFormula(formula, move, "S", local), expected, `${formula} ${JSON.stringify(move)}`);
  }
});

test("a row insert moves formula references on every sheet and in defined names; undo puts back the exact text", () => {
  const model = wb.parseModel(fx.buildWorkbook(), "xlsx");
  model.sheets.push({ name: "Other", cells: [["=Sheet1!A2+1", "=A2"]], editable: true });
  const before = JSON.stringify(model.sheets.map((s) => s.cells));
  const fcBefore = model.sheets[0].fc;
  assert.equal(model.sheets[0].cells[1][2], "=A2*B2");
  const op = structural(model, 0, "addRow", 0);
  assert.equal(model.sheets[0].cells[2][2], "=A3*B3");
  assert.equal(model.sheets[0].cells[5][2], "=SUM(A3:A5)");
  assert.deepEqual(model.sheets[model.sheets.length - 1].cells[0], ["=Sheet1!A3+1", "=A2"]);
  assert.equal(model.names.find((n) => n.Name === "Total").Ref, "Sheet1!$C$6");
  // The stored results moved with their cells, so the file's values still back the shifted formulas.
  assert.equal(model.sheets[0].fc["2:2"][0], "=A3*B3");
  op.undo();
  assert.equal(JSON.stringify(model.sheets.map((s) => s.cells)), before);
  assert.equal(model.sheets[0].fc, fcBefore);
  assert.equal(model.names.find((n) => n.Name === "Total").Ref, "Sheet1!$C$5");
  op.redo();
  assert.equal(model.sheets[0].cells[2][2], "=A3*B3");
});

test("the rewrite after an insert keeps shifted formulas, leaves blank cells out and carries the defined names", () => {
  const model = wb.parseModel(fx.buildWorkbook(), "xlsx");
  structural(model, 0, "addRow", 0);
  const result = wb.serializeModel(model);
  assert.match(result.warning, /rows or columns were inserted or deleted/);
  const xml = sheetXml(result.bytes);
  // Row 1 is the inserted blank row: no cells, so =A1*2 style formulas read it as empty, not as text.
  assert.doesNotMatch(xml, /<c r="[A-Z]+1"/);
  assert.doesNotMatch(xml, /<v><\/v>/);
  assert.match(xml, /<c r="C3"[^>]*><f>A3\*B3<\/f>/);
  assert.match(workbookXml(result.bytes), /<definedName name="Total"[^>]*>Sheet1!\$C\$6<\/definedName>/);
  const back = XLSX.read(result.bytes, { type: "array", cellFormula: true });
  assert.equal(back.Sheets.Sheet1.C3.f, "A3*B3");
  assert.equal(back.Sheets.Sheet1.A1, undefined);
});

test("a hot-exit backup after an insert restores the adjusted defined names", () => {
  const model = wb.parseModel(fx.buildWorkbook(), "xlsx");
  structural(model, 0, "addRow", 0);
  const restored = wb.parseModel(wb.backupBytes(model), "xlsx");
  assert.equal(restored.names.find((n) => n.Name === "Total").Ref, "Sheet1!$C$6");
  assert.equal(restored.sheets[0].shifts, 1);
  assert.match(workbookXml(wb.serializeModel(restored).bytes), /Sheet1!\$C\$6/);
});

test("appending a row or column changes no formula; deleting the last row still turns references into #REF!", () => {
  const model = wb.parseModel(fx.buildWorkbook(), "xlsx");
  const formulas = () => JSON.stringify(model.sheets[0].cells.flat().filter((t) => t.startsWith("=")));
  const before = formulas();
  const fc = model.sheets[0].fc;
  structural(model, 0, "addRow", undefined);
  structural(model, 0, "addCol", undefined);
  assert.equal(formulas(), before);
  assert.equal(model.sheets[0].fc, fc);
  assert.equal(model.names.find((n) => n.Name === "Total").Ref, "Sheet1!$C$5");
  assert.equal(model.sheets[0].shifts ?? 0, 0);

  const fresh = wb.parseModel(fx.buildWorkbook(), "xlsx");
  const last = fresh.sheets[0].cells.length - 1;
  assert.equal(fresh.sheets[0].cells[last][2], "=SUM(A2:A4)");
  structural(fresh, 0, "delRow", last);
  // Total pointed at C5, the deleted row.
  assert.equal(fresh.names.find((n) => n.Name === "Total").Ref, "Sheet1!#REF!");
});

test("a rewrite writes sheets with no content in every workbook format", () => {
  for (const type of ["xlsx", "xlsm", "ods", "xls", "xlsb"]) {
    const model = { fileType: type, sheets: [{ name: "Empty", cells: [["", ""], ["", ""]], editable: true }, { name: "Data", cells: [["1", "=A1+1"]], editable: true }] };
    const back = wb.parseModel(wb.serializeModel(model).bytes, type);
    assert.deepEqual(back.sheets.map((s) => s.name), ["Empty", "Data"], type);
    // .xls and .xlsb are written with values only.
    assert.equal(back.sheets[1].cells[0][1], ["xls", "xlsb"].includes(type) ? "2" : "=A1+1", type);
  }
});

// ------------------------------------------------------------ an insert taken back

test("an insert then a delete of the same row cancels, so a later edit still patches", () => {
  const bytes = fx.buildWorkbook();
  const model = wb.parseModel(bytes, "xlsx");
  structural(model, 0, "addRow", 1);
  assert.equal(model.sheets[0].shifts, 1);
  structural(model, 0, "delRow", 1);
  assert.equal(model.sheets[0].shifts, 0);
  setCell(model, 0, 1, 0, "42");
  const result = wb.serializeModel(model);
  assert.equal(result.warning, undefined);
  assert.match(sheetXml(result.bytes), /<c r="A2"[^>]*><v>42<\/v>/);
  // A delete then an insert at the same row cancels too; a move that is not taken back does not.
  structural(model, 0, "delRow", 2);
  structural(model, 0, "addRow", 2);
  assert.equal(model.sheets[0].shifts, 0);
  structural(model, 0, "addCol", 0);
  structural(model, 0, "delCol", 1);
  assert.equal(model.sheets[0].shifts, 2);
});

test("undoing an insert on a reverted model counts as a move against the file on disk", () => {
  const model = wb.parseModel(fx.buildWorkbook(), "xlsx");
  const step = wb.structuralStep(model.sheets[0].cells, "addRow", 0);
  step.redo(model.sheets[0].cells);
  wb.noteMove(model.sheets[0], step, true);
  // Saved (rewritten) and reverted: a new model whose file already has the inserted row.
  const reverted = wb.parseModel(wb.serializeModel(model).bytes, "xlsx");
  step.undo(reverted.sheets[0].cells);
  wb.noteMove(reverted.sheets[0], step, false);
  assert.equal(reverted.sheets[0].shifts, 1);
  assert.match(wb.serializeModel(reverted).warning, /rows or columns were inserted or deleted/);
});

// ------------------------------------------------------------ repeated entry names

/** The fixture package with a second copy of sheet1.xml whose A2 points at a shared string that does not exist. */
function packageWithDuplicateSheet() {
  const parts = fx.workbookParts();
  const files = {};
  for (const [name, data] of Object.entries(parts)) files[name] = typeof data === "string" ? strToU8(data) : data;
  // A name of the same length, renamed in the zip bytes afterwards, so every offset stays right.
  files["xl/worksheets/sheetZ.xml"] = strToU8(parts["xl/worksheets/sheet1.xml"].replace(/<c r="A2"([^>]*)><v>[^<]*<\/v>/, '<c r="A2" t="s"><v>999</v>'));
  const bytes = Buffer.from(zipSync(files, { level: 6 }));
  const from = Buffer.from("xl/worksheets/sheetZ.xml");
  const to = Buffer.from("xl/worksheets/sheet1.xml");
  for (let at = bytes.indexOf(from); at >= 0; at = bytes.indexOf(from, at + 1)) to.copy(bytes, at);
  return new Uint8Array(bytes);
}

test("a package with two entries of one name is rewritten with a warning, not patched through the last copy", () => {
  const bytes = packageWithDuplicateSheet();
  const model = wb.parseModel(bytes, "xlsx");
  const shown = model.sheets[0].cells[1][0];
  setCell(model, 0, 1, 1, "7");
  const result = wb.serializeModel(model);
  assert.match(result.warning, /cannot keep the original formatting/);
  assert.doesNotMatch(sheetXml(result.bytes), /<v>999<\/v>/);
  // The saved file opens again with what the grid showed.
  assert.equal(wb.parseModel(result.bytes, "xlsx").sheets[0].cells[1][0], shown);
});

// ------------------------------------------------------------ grid cell diff during an edit

function bootGrid() {
  const ids = ["grid-wrap", "grid", "tabs", "filename", "status", "search", "matches", "matlabBtn", "fx", "fname", "addRow", "addCol", "delRow", "delCol", "notice"];
  const dom = installDom({ ids, tags: { search: "input", fx: "input", matlabBtn: "button" } });
  window.SheetFormula = require("../dist/formula.js");
  loadTs("src/webview/grid.ts");
  const $ = (id) => dom.document.getElementById(id);
  const text = (r, c) => $("grid").querySelector(`td[data-row="${r}"][data-col="${c}"]`)?.textContent ?? null;
  const key = (k) => dom.fire(dom.document.activeElement, "keydown", { key: k, shiftKey: false });
  const startTyping = (r, c, value) => {
    const td = $("grid").querySelector(`td[data-row="${r}"][data-col="${c}"]`);
    dom.fire(td, "mousedown", { button: 0, shiftKey: false });
    dom.fire(td, "mouseup", { button: 0 });
    dom.fire(td, "dblclick", {});
    const input = $("grid").querySelector("input");
    assert.ok(input, "an editor opened");
    input.value = value;
    return input;
  };
  return { dom, $, text, key, startTyping };
}

test("grid: a cell diff during an edit refreshes dependent formulas and lays out a new column after the edit", async () => {
  const { dom, text, key, startTyping } = bootGrid();
  await dom.message({ type: "init", fileType: "xlsx", fileName: "t.xlsx", sheets: [{ name: "S", editable: true, fc: {}, cells: [["1", "2", "=A1+B1"], ["x", "y", "z"]] }] });
  assert.equal(text(0, 2), "3");
  startTyping(1, 1, "typing");
  await dom.message({ type: "cells", sheet: 0, updates: [[0, 0, "100"]] });
  assert.equal(text(0, 0), "100");
  assert.equal(text(0, 2), "102", "the dependent formula is refreshed during the edit");
  key("Escape");
  await flush();
  assert.equal(text(0, 2), "102");

  startTyping(1, 0, "abc");
  await dom.message({ type: "cells", sheet: 0, updates: [[0, 5, "colF"]] });
  key("Enter");
  await flush();
  assert.equal(text(0, 5), "colF", "the new column is drawn once the edit closes");
  assert.equal(text(1, 0), "abc");
});

// ------------------------------------------------------------ text that reads like TRUE or a number

test("formulas read a text cell that says TRUE or 007 as text, in the host and in the grid", async () => {
  const ws = XLSX.utils.aoa_to_sheet([
    [{ t: "s", v: "TRUE" }, true, { t: "s", v: "007" }, { t: "s", v: "", f: "ISTEXT(A1)" }, { t: "s", v: "", f: "A1=B1" }, { t: "s", v: "", f: "ISTEXT(C1)" }, { t: "s", v: "", f: "ISLOGICAL(B1)" }, { t: "s", v: "", f: "C1+1" }],
  ]);
  const book = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(book, ws, "S");
  const model = wb.parseModel(new Uint8Array(XLSX.write(book, { type: "array", bookType: "xlsx" })), "xlsx");
  // Excel: ISTEXT("TRUE") is TRUE, "TRUE"=TRUE is FALSE (text never equals a boolean), ISTEXT("007") is TRUE;
  // arithmetic still reads the text "007" as 7.
  const want = ["TRUE", "FALSE", "TRUE", "TRUE", "8"];
  assert.deepEqual(wb.parseModel(wb.serializeModel(wb.retarget(model, "csv")).bytes, "csv").sheets[0].cells[0].slice(3), want);
  // The grid gets the kept cells through JSON.
  const { dom, text } = bootGrid();
  const sheets = JSON.parse(JSON.stringify(model.sheets.map((s) => ({ name: s.name, editable: true, fc: s.fc, cells: s.cells, kv: wb.keptValues(s)?.kv }))));
  await dom.message({ type: "init", fileType: "xlsx", fileName: "t.xlsx", sheets });
  assert.deepEqual([3, 4, 5, 6, 7].map((c) => text(0, c)), want);
});
