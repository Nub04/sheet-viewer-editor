"use strict";
// Formulas the engine cannot work out (a defined name, a function it does not have, text it cannot
// parse, a table reference, a name spelled like a cell) show the result the file stores, never an
// answer of IFERROR, ISERROR and the like, and the saves write that result. A workbook with a cut
// sheet shows stored results for its formulas, never ones worked out from the rows shown.
const test = require("node:test");
const assert = require("node:assert/strict");
const path = require("path");
const { zipSync, unzipSync, strToU8, strFromU8 } = require("fflate");
const XLSX = require("xlsx");
const { installDom, flush } = require("./webview-logic-dom.js");
const { loadTs } = require("./helpers/bundle");

const repo = path.join(__dirname, "..");
const wb = require(path.join(repo, "dist", "workbook.js"));
const reader = require(path.join(repo, "dist", "workbookReadThread.js"));
const Formula = require(path.join(repo, "dist", "formula.js"));

const NS = 'xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"';

/** An .xlsx of `sheets` (each [name, sheetData XML]) and `names` (definedName XML). */
function book(sheets, names = "") {
  const files = {
    "[Content_Types].xml": strToU8(
      '<?xml version="1.0" encoding="UTF-8"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>' +
        sheets.map((_, i) => `<Override PartName="/xl/worksheets/sheet${i + 1}.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>`).join("") +
        "</Types>",
    ),
    "_rels/.rels": strToU8(
      '<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>',
    ),
    "xl/_rels/workbook.xml.rels": strToU8(
      '<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
        sheets.map((_, i) => `<Relationship Id="rId${i + 1}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet${i + 1}.xml"/>`).join("") +
        "</Relationships>",
    ),
    "xl/workbook.xml": strToU8(
      `<?xml version="1.0" encoding="UTF-8"?><workbook ${NS}><sheets>${sheets.map(([name], i) => `<sheet name="${name}" sheetId="${i + 1}" r:id="rId${i + 1}"/>`).join("")}</sheets>` +
        (names ? `<definedNames>${names}</definedNames>` : "") +
        "</workbook>",
    ),
  };
  sheets.forEach(([, data], i) => (files[`xl/worksheets/sheet${i + 1}.xml`] = strToU8(`<?xml version="1.0" encoding="UTF-8"?><worksheet ${NS}><sheetData>${data}</sheetData></worksheet>`)));
  return zipSync(files);
}

// ------------------------------------------------------------------ engine

/** An engine over one sheet "S" of `rows`, with `fc` as the file's stored results, as the grid makes it. */
function engineOver(rows, fc = {}, opts = {}) {
  const sheets = [{ name: "S", cells: rows, fc }];
  return Formula.createEngine(sheets, {
    fallback: (si, r, c, rw) => {
      const hit = sheets[si]?.fc?.[`${r}:${c}`];
      return hit && hit[0] === rw ? hit[1] : undefined;
    },
    ...opts,
  });
}
const shown = (e, r, c) => Formula.display(e.value(0, r, c));

test("IFERROR, IFNA, ISNUMBER, ISERROR and ISTEXT over a name show the stored result, not their own answer", () => {
  const rows = [["10", "=IFERROR(Rate*A1,0)", "=IFNA(Rate,0)", '=IF(ISNUMBER(Rate),Rate*A1,"none")', "=ISERROR(Rate)", "=ISTEXT(Label)"]];
  const fc = { "0:1": [rows[0][1], 2], "0:2": [rows[0][2], 0.2], "0:3": [rows[0][3], 2], "0:4": [rows[0][4], false], "0:5": [rows[0][5], true] };
  const e = engineOver(rows, fc);
  assert.deepEqual([1, 2, 3, 4, 5].map((c) => shown(e, 0, c)), ["2", "0.2", "2", "FALSE", "TRUE"]);
  for (const c of [1, 2, 3, 4, 5]) assert.equal(e.isStored(0, 0, c), true, `column ${c} is marked`);
});

test("an unknown function, text the engine cannot parse and a table reference: the stored result, also to the cells that read them", () => {
  const rows = [
    ["=IFERROR(NOSUCHFN(1),7)", "=Table1[Amount]", "=1+", "=IFERROR(B1*2,0)", "=IFERROR(C1*2,0)", "=ISERROR(NOSUCHFN(1))"],
  ];
  // B1 (a table reference) and C1 (cannot be parsed) store nothing; D1 and E1 read them.
  const fc = { "0:0": [rows[0][0], 3], "0:3": [rows[0][3], 10], "0:4": [rows[0][4], 12], "0:5": [rows[0][5], false] };
  const e = engineOver(rows, fc);
  assert.equal(shown(e, 0, 0), "3");
  assert.equal(shown(e, 0, 1), "#NAME?");
  assert.equal(shown(e, 0, 2), "#NAME?");
  assert.equal(shown(e, 0, 3), "10");
  assert.equal(shown(e, 0, 4), "12");
  assert.equal(shown(e, 0, 5), "FALSE");
  // No stored result: a visible #NAME?, not marked as stored.
  assert.equal(e.isStored(0, 0, 1), false);
  assert.equal(e.isStored(0, 0, 3), true);
});

test("a name spelled like a cell (TAX2023) is that cell without refNames, and cannot be worked out with them, with or without a sheet", () => {
  const rows = [["=TAX2023*2", "=IFERROR(TAX2023*2,9)"]];
  const fc = { "0:0": [rows[0][0], 0.4], "0:1": [rows[0][1], 0.4] };
  // Without the list, TAX2023 reads as the (empty) cell in column TAX: 0.
  assert.equal(shown(engineOver(rows, fc), 0, 0), "0");
  const e = engineOver(rows, fc, { refNames: ["TAX2023"] });
  assert.equal(shown(e, 0, 0), "0.4");
  assert.equal(shown(e, 0, 1), "0.4");
  // Any case, and with a sheet (a sheet's own name, S!TAX2023): a name. A $ makes it a cell.
  const e2 = engineOver([["=tax2023+1", "=$TAX$2023+1", "=S!TAX2023+1", "=S!$TAX$2023+1"]], {}, { refNames: ["TAX2023"] });
  assert.deepEqual([0, 1, 2, 3].map((c) => shown(e2, 0, c)), ["#NAME?", "1", "#NAME?", "1"]);
  const e3 = engineOver([["=S!TAX2023*2"]], { "0:0": ["=S!TAX2023*2", 0.4] }, { refNames: ["TAX2023"] });
  assert.equal(shown(e3, 0, 0), "0.4");
  // Written with a zero before the row, as the file's name has it: still the name.
  const e4 = engineOver([["=A01*2", "=a01*2"]], { "0:0": ["=A01*2", 0.4], "0:1": ["=a01*2", 0.4] }, { refNames: ["A01"] });
  assert.deepEqual([0, 1].map((c) => shown(e4, 0, c)), ["0.4", "0.4"]);
  // A name A0 claims =A00*2 too: both are row 0, which no sheet has.
  const e5 = engineOver([["=A00*2"]], { "0:0": ["=A00*2", 0.4] }, { refNames: ["A0"] });
  assert.equal(shown(e5, 0, 0), "0.4");
  // A row of 16 digits or more: the name and the reference are read the same way, so they still match.
  const long = "=A9007199254740993*2";
  const e6 = engineOver([[long]], { "0:0": [long, 0.4] }, { refNames: ["A9007199254740993"] });
  assert.equal(shown(e6, 0, 0), "0.4");
  assert.equal(e6.isStored(0, 0, 0), true);
  // A range is always cells, even between two such names: =SUM(TAX2023:TAX2024) is worked out over the
  // cells. Excel takes a name only alone, so a range of two cell-like names is a range of cells.
  const e7 = engineOver([["=SUM(TAX2023:TAX2024)"]], { "0:0": ["=SUM(TAX2023:TAX2024)", 7] }, { refNames: ["TAX2023", "TAX2024"] });
  assert.equal(shown(e7, 0, 0), "0");
  assert.equal(e7.isStored(0, 0, 0), false);
});

test("a cell that reads a cell the engine cannot work out uses that cell's stored result, or cannot be worked out either", () => {
  const rows = [
    ["10", "=Rate*A1", "=IFERROR(B1*2,0)", "=Rate*A1", "=IFERROR(D1*2,0)", "=D1*2"],
  ];
  // B1 stores 2: C1 works out 4 from it. D1 stores nothing: E1 shows its own stored 9, F1 (nothing stored) #NAME?.
  const fc = { "0:1": [rows[0][1], 2], "0:4": [rows[0][4], 9] };
  const e = engineOver(rows, fc);
  assert.equal(shown(e, 0, 2), "4");
  assert.equal(e.isStored(0, 0, 2), false, "C1 is worked out, from B1's stored result");
  assert.equal(shown(e, 0, 4), "9");
  assert.equal(shown(e, 0, 5), "#NAME?");
  // Read again in the other order (D1's value cached first): the same.
  const e2 = engineOver(rows, fc);
  assert.equal(shown(e2, 0, 3), "#NAME?");
  assert.equal(shown(e2, 0, 4), "9");
  assert.equal(shown(e2, 0, 2), "4");
});

test("a formula typed over a name has no stored result: #NAME?, and an ordinary error is still caught", () => {
  const stored = "=IFERROR(Rate*A1,0)";
  // The cell's text changed since the file stored its result.
  const e = engineOver([["10", "=IFERROR(Rate*A1,0)+0", '=IFERROR(1/0,"caught")', "=ISERROR(1/0)", "=IFNA(NA(),5)"]], { "0:1": [stored, 2] });
  assert.deepEqual([1, 2, 3, 4].map((c) => shown(e, 0, c)), ["#NAME?", "caught", "TRUE", "5"]);
  assert.equal(e.isStored(0, 0, 1), false);
});

test("a stored error is an error value: IFERROR in a cell that reads it catches it, as Excel would", () => {
  const rows = [["=Nope*2", '=IFERROR(A1,"x")']];
  const e = engineOver(rows, { "0:0": [rows[0][0], "#NAME?"] });
  assert.equal(shown(e, 0, 0), "#NAME?");
  assert.ok(e.value(0, 0, 0) instanceof Formula.XlErr);
  assert.equal(shown(e, 0, 1), "x");
});

test("ROW and COLUMN of a name, or of a name spelled like a cell, cannot be worked out: no function catches them", () => {
  const rows = [["10", "0.2", "=IFERROR(ROW(Data),0)", "=ISERROR(COLUMN(Rate))", "=ROW(TAX2023)", "=COLUMN(TAX2023)+0", "=ROW(Data)", "=IFERROR(ROW(),0)", "=ROW(A3)+COLUMN(C1)", "=COLUMN()"]];
  const fc = {};
  [1, false, 1, 2, 1, 1].forEach((v, i) => (fc[`0:${i + 2}`] = [rows[0][i + 2], v]));
  fc["0:9"] = ["=COLUMN()", 10];
  const e = engineOver(rows, fc, { refNames: ["TAX2023"] });
  assert.deepEqual([2, 3, 4, 5, 6, 7, 8, 9].map((c) => shown(e, 0, c)), ["1", "FALSE", "1", "2", "1", "1", "6", "10"]);
  // A reference is still worked out: ROW(A3)+COLUMN(C1) is 6.
  assert.equal(e.isStored(0, 0, 8), false);
});

test("ISBLANK of a name, and a stored result of null (an undefined one sent as JSON), are not values", () => {
  const rows = [["=ISBLANK(Rate)", "=Rate*2"]];
  const e = engineOver(rows, { "0:0": [rows[0][0], false], "0:1": [rows[0][1], null] });
  assert.equal(shown(e, 0, 0), "FALSE");
  assert.equal(e.isStored(0, 0, 0), true);
  assert.equal(shown(e, 0, 1), "#NAME?");
});

test("a function of two arguments meets the first one's error first, as Excel does", () => {
  const fns = ["ATAN2", "LOG", "CEILING", "FLOOR", "FIND", "SEARCH", "LEFT", "RIGHT", "REPT", "POWER", "MOD", "ROUND"];
  const e = engineOver([fns.map((f) => `=${f}(#N/A,#DIV/0!)`)]);
  assert.deepEqual(fns.map((_, c) => shown(e, 0, c)), fns.map(() => "#N/A"));
  // The reviewer's case: ATAN2's own error first, not a name's.
  const e2 = engineOver([["=ATAN2(#N/A,#NAME?)"]], { "0:0": ["=ATAN2(#N/A,#NAME?)", "#N/A"] });
  assert.equal(shown(e2, 0, 0), "#N/A");
});

// ------------------------------------------------------------------ saves

const v = (ref, x) => `<c r="${ref}"><v>${x}</v></c>`;
const f = (ref, text, cached, t) =>
  `<c r="${ref}"${t ? ` t="${t}"` : ""}><f>${text.replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;").replace(/"/g, "&quot;")}</f>${cached === undefined ? "" : `<v>${cached}</v>`}</c>`;
// The reviewer's cases (probe30): [cell, formula, stored result, cell type].
const CASES = [
  ["C1", "Rate*A1", 2],
  ["C2", "SUM(Data)", 60],
  ["C3", "A1*Tax", 2],
  ["C4", "Total", 60],
  ["C5", "Local*2", 40],
  ["C6", "IFERROR(Rate*A1,0)", 2],
  ["C7", 'IF(ISNUMBER(Rate),Rate*A1,"none")', 2],
  ["C8", "ROUND(Rate*A1,0)", 2],
  ["C9", "Nope*2", "#NAME?", "e"],
  ["C10", "Table1[Amount]", 5],
  ["C11", "SUM(Q3D)", 15],
  ["C12", "C1*2", 4],
  ["C13", "COUNTIF(Data,\">15\")", 2],
  ["C14", "ISERROR(Rate)", 0, "b"],
  ["C15", "TAX2023*2", 0.4],
  ["C16", "Ext*1", 7],
  ["C17", "Sum+1", 11],
  ["C18", 'IFERROR(VLOOKUP(20,Data,1,FALSE),"missing")', 20],
  ["C19", "IFERROR(SUM(Data)/COUNT(Data),0)", 20],
];
const NAMES = [
  `<definedName name="Rate">Sheet1!$B$1</definedName>`,
  `<definedName name="Data">Sheet1!$A$1:$A$3</definedName>`,
  `<definedName name="Tax">0.2</definedName>`,
  `<definedName name="Total">SUM(Sheet1!$A:$A)</definedName>`,
  `<definedName name="Local" localSheetId="0">Sheet1!$A$2</definedName>`,
  `<definedName name="Q3D">Sheet1:Sheet2!$A$1</definedName>`,
  `<definedName name="Ext">[1]Sheet1!$A$1</definedName>`,
  `<definedName name="TAX2023">Sheet1!$B$1</definedName>`,
  `<definedName name="Sum">Sheet1!$A$1</definedName>`,
].join("");
const NAMED = book(
  [
    [
      "Sheet1",
      CASES.map(([ref, text, cached, t], i) => {
        const r = i + 1;
        return `<row r="${r}">${r <= 3 ? v(`A${r}`, r * 10) : ""}${r === 1 ? v("B1", 0.2) : ""}${f(ref, text, cached, t)}</row>`;
      }).join(""),
    ],
    ["Sheet2", `<row r="1">${v("A1", 5)}</row>`],
  ],
  NAMES,
);
/** Every case's stored result, as a cell of the saved file reads it back: type and value. */
const STORED = CASES.map(([, , cached, t]) => (t === "e" ? "e:#NAME?" : t === "b" ? `b:${!!cached}` : `n:${cached}`));
const readNamed = () => {
  const m = reader.readWorkbook(NAMED, "xlsx");
  if (m.xlsx) m.xlsx.snapshot = wb.snapshotOf(m.sheets);
  return m;
};
/** Column C of Sheet1 of a saved file: "type:value" per case. */
const columnC = (bytes) => {
  const ws = XLSX.read(bytes, { type: "array", cellFormula: true }).Sheets.Sheet1;
  return CASES.map(([ref]) => (ws[ref] ? `${ws[ref].t}:${ws[ref].t === "e" ? ws[ref].w : ws[ref].v}` : "(empty)"));
};
const workbookXml = (bytes) => strFromU8(unzipSync(bytes)["xl/workbook.xml"]);
/** Rows 1 to 10 of 1 to 10 in A, and in B1 =SUM(A1:A10) with its stored 55. */
const TEN = Array.from({ length: 10 }, (_, i) => `<row r="${i + 1}"><c r="A${i + 1}"><v>${i + 1}</v></c>${i === 0 ? `<c r="B1"><f>SUM(A1:A10)</f><v>55</v></c>` : ""}</row>`).join("");

test("the host's engine shows the stored result for the reviewer's cases, a name spelled like a cell included", () => {
  const m = readNamed();
  const e = wb.engineOf(m);
  assert.deepEqual(
    CASES.map((_, i) => Formula.display(e.value(0, i, 2))),
    CASES.map(([, , cached, t]) => (t === "b" ? String(!!cached).toUpperCase() : String(cached))),
  );
});

test("Save (.xlsx patch): a new formula over a cell that uses a name works from its stored result", () => {
  const m = readNamed();
  m.sheets[0].cells[0][0] = "100";
  m.sheets[0].cells.push(["", "", "=C6+1"]);
  const out = wb.serializeModel(m).bytes;
  assert.deepEqual(columnC(out), STORED);
  assert.equal(XLSX.read(out, { type: "array" }).Sheets.Sheet1.C20.v, 3);
  assert.match(workbookXml(out), /<calcPr fullCalcOnLoad="1"\/>/);
});

test("Save (full rewrite): each formula over a name keeps its stored result and type, and Excel is asked to recalculate", () => {
  const m = readNamed();
  m.sheets[0].cells[0][0] = "100";
  m.xlsx = undefined;
  const out = wb.serializeModel(m).bytes;
  assert.deepEqual(columnC(out), STORED);
  assert.match(workbookXml(out), /<calcPr fullCalcOnLoad="1"\/><\/workbook>$/);
});

test("Save As .xlsm (a rewrite) asks Excel to recalculate too", () => {
  const out = wb.serializeModel(wb.retarget(readNamed(), "xlsm")).bytes;
  assert.deepEqual(columnC(out), STORED);
  assert.match(workbookXml(out), /<calcPr fullCalcOnLoad="1"\/><\/workbook>$/);
});

test("a name spelled like a cell in lower case (tax2023) is a name to the host's engine too", () => {
  const m = reader.readWorkbook(book([["S", `<row r="1">${v("A1", 0.2)}${f("B1", "tax2023*2", 0.4)}</row>`]], `<definedName name="tax2023">S!$A$1</definedName>`), "xlsx");
  assert.deepEqual(wb.refNamesOf(m), ["tax2023"]);
  assert.equal(Formula.display(wb.engineOf(m).value(0, 0, 1)), "0.4");
});

test("Save As .csv and .ods write the stored result of each formula over a name", () => {
  const csv = new TextDecoder().decode(wb.serializeModel(wb.retarget(readNamed(), "csv", 0)).bytes).split(/\r?\n/);
  assert.deepEqual(
    CASES.map((_, i) => csv[i].split(",")[2]),
    CASES.map(([, , cached, t]) => (t === "b" ? String(!!cached).toUpperCase() : String(cached))),
  );
  const ods = wb.serializeModel(wb.retarget(readNamed(), "ods"));
  const ws = XLSX.read(ods.bytes, { type: "array", cellFormula: true }).Sheets.Sheet1;
  // An .ods cell holds an error only as text (see applyFormulas): C9 says so in the save's notes.
  assert.deepEqual(
    CASES.map(([ref]) => `${ws[ref].t}:${ws[ref].v}`),
    STORED.map((s) => (s === "e:#NAME?" ? "s:#NAME?" : s.replace(/^b:(true|false)$/, (_, b) => `b:${b}`))),
  );
});

// ------------------------------------------------------------------ cut sheets

test("a cut sheet: =SUM(A1:A10) over 3 rows shown shows the 55 the file stores, marked, not 6", () => {
  const m = reader.readWorkbook(book([["S", TEN]]), "xlsx", { rows: 3 });
  assert.equal(m.sheets[0].cells.length, 3);
  const e = wb.engineOf(m);
  assert.equal(Formula.display(e.value(0, 0, 1)), "55");
  assert.equal(e.isStored(0, 0, 1), true);
});

test("a formula on a sheet shown whole that reads a cut sheet shows its stored result", () => {
  // "A" takes 1 of the 3 rows, so "B" shows 2 of its 10.
  const m = reader.readWorkbook(book([["A", `<row r="1"><c r="A1"><f>SUM(B!A1:A10)</f><v>55</v></c></row>`], ["B", TEN]]), "xlsx", { rows: 3 });
  assert.equal(m.sheets[0].truncated, undefined);
  assert.ok(m.sheets[1].truncated);
  const e = wb.engineOf(m);
  assert.equal(Formula.display(e.value(0, 0, 0)), "55");
  assert.equal(e.isStored(0, 0, 0), true);
});

// ------------------------------------------------------------------ grid

function bootGrid() {
  const ids = ["grid-wrap", "grid", "tabs", "filename", "status", "search", "matches", "matlabBtn", "fx", "fname", "addRow", "addCol", "delRow", "delCol", "notice"];
  const dom = installDom({ ids, tags: { search: "input", fx: "input", matlabBtn: "button" } });
  window.SheetFormula = Formula;
  loadTs("src/webview/grid.ts");
  const td = (r, c) => dom.document.getElementById("grid").querySelector(`td[data-row="${r}"][data-col="${c}"]`);
  return { dom, td };
}
const TITLE = "Stored result from the file; not recalculated here";

test("grid: a cell that shows its stored result is marked and says so; the cell-like names come with the init", async () => {
  const { dom, td } = bootGrid();
  const cells = [["10", "=IFERROR(Rate*A1,0)", "=TAX2023*2", "=A1*2", "=Rate*2+0"]];
  const fc = { "0:1": [cells[0][1], 2], "0:2": [cells[0][2], 0.4], "0:3": [cells[0][3], 20] };
  await dom.message({ type: "init", fileType: "xlsx", fileName: "t.xlsx", refNames: ["TAX2023"], sheets: [{ name: "S", editable: true, fc, cells }] });
  assert.deepEqual([1, 2, 3, 4].map((c) => td(0, c).textContent), ["2", "0.4", "20", "#NAME?"]);
  for (const c of [1, 2]) {
    assert.ok(td(0, c).classList.contains("stored"), `B${c} is marked`);
    assert.equal(td(0, c).title, TITLE);
  }
  // Worked out here, or nothing stored: no mark.
  for (const c of [0, 3, 4]) assert.ok(!td(0, c).classList.contains("stored"));
  assert.ok(!td(0, 3).title);
});

test("grid: a marked formula edited into one worked out here loses the mark and the title, and gets them back with the file's text", async () => {
  const { dom, td } = bootGrid();
  const grid = dom.document.getElementById("grid");
  /** Types `text` into the cell at r, c and presses Enter, as the user does. */
  const type = async (r, c, text) => {
    dom.fire(td(r, c), "mousedown", { button: 0, shiftKey: false });
    dom.fire(td(r, c), "mouseup", { button: 0 });
    dom.fire(td(r, c), "dblclick", {});
    const input = grid.querySelector("input");
    input.value = text;
    dom.fire(input, "keydown", { key: "Enter" });
    await flush();
  };
  const cells = [["10", "=Rate*A1"]];
  await dom.message({ type: "init", fileType: "xlsx", fileName: "t.xlsx", sheets: [{ name: "S", editable: true, fc: { "0:1": ["=Rate*A1", 2] }, cells }] });
  assert.ok(td(0, 1).classList.contains("stored"));
  await type(0, 1, "=A1*2");
  assert.equal(td(0, 1).textContent, "20");
  assert.ok(!td(0, 1).classList.contains("stored"), "the class goes");
  assert.ok(!td(0, 1).title, "and the title");
  await type(0, 1, "=Rate*A1");
  assert.equal(td(0, 1).textContent, "2");
  assert.ok(td(0, 1).classList.contains("stored"));
  assert.equal(td(0, 1).title, TITLE);
});

test("grid: cell updates that come while another cell is being typed in mark and unmark the cells they redraw in place", async () => {
  const { dom, td } = bootGrid();
  const grid = dom.document.getElementById("grid");
  const cells = [["10", "=Rate*A1", "x"]];
  await dom.message({ type: "init", fileType: "xlsx", fileName: "t.xlsx", sheets: [{ name: "S", editable: true, fc: { "0:1": ["=Rate*A1", 2] }, cells }] });
  assert.ok(td(0, 1).classList.contains("stored"));
  // C1 is being typed in, so the update redraws B1 in place.
  dom.fire(td(0, 2), "mousedown", { button: 0, shiftKey: false });
  dom.fire(td(0, 2), "mouseup", { button: 0 });
  dom.fire(td(0, 2), "dblclick", {});
  assert.ok(grid.querySelector("input"), "an editor is open");
  const b1 = td(0, 1);
  await dom.message({ type: "cells", sheet: 0, updates: [[0, 1, "=A1*3"]] });
  assert.equal(td(0, 1), b1, "the same element");
  assert.equal(b1.textContent, "30");
  assert.ok(!b1.classList.contains("stored"), "the class goes");
  assert.equal(b1.title, "", "and the title");
  // An undo puts B1's formula back as the file has it.
  await dom.message({ type: "cells", sheet: 0, updates: [[0, 1, "=Rate*A1"]] });
  assert.equal(b1.textContent, "2");
  assert.ok(b1.classList.contains("stored"));
  assert.equal(b1.title, TITLE);
});

test("grid: a stored result sent as null (an undefined one, through JSON) shows #NAME?, not 0", async () => {
  const { dom, td } = bootGrid();
  const sheets = JSON.parse(JSON.stringify([{ name: "S", editable: true, fc: { "0:0": ["=Rate*2", undefined] }, cells: [["=Rate*2"]] }]));
  assert.equal(sheets[0].fc["0:0"][1], null);
  await dom.message({ type: "init", fileType: "xlsx", fileName: "t.xlsx", sheets });
  assert.equal(td(0, 0).textContent, "#NAME?");
  assert.ok(!td(0, 0).classList.contains("stored"));
});

test("grid: a workbook with a cut sheet shows each formula's stored result, marked", async () => {
  const { dom, td } = bootGrid();
  const m = reader.readWorkbook(book([["S", TEN]]), "xlsx", { rows: 3 });
  const sheets = JSON.parse(JSON.stringify(m.sheets.map((s) => ({ name: s.name, editable: true, truncated: s.truncated, fc: s.fc, cells: s.cells }))));
  await dom.message({ type: "init", fileType: "xlsx", fileName: "t.xlsx", sheets });
  assert.equal(td(0, 1).textContent, "55");
  assert.ok(td(0, 1).classList.contains("stored"));
  assert.equal(td(0, 1).title, TITLE);
});

test("in the editor: the init carries the defined names spelled like a cell, and only those", async () => {
  const sheetEditor = require("./helpers/sheet-provider.js");
  sheetEditor.resetFake();
  const s = await sheetEditor.open(NAMED, "names.xlsx");
  await s.send({ type: "ready" });
  const init = s.posts.filter((p) => p.type === "init").pop();
  assert.deepEqual(init.refNames, ["TAX2023"]);
  s.close();
  // A workbook with no such name sends none.
  const plain = await sheetEditor.open(book([["S", TEN]]), "plain.xlsx");
  await plain.send({ type: "ready" });
  assert.equal(plain.posts.filter((p) => p.type === "init").pop().refNames, undefined);
  plain.close();
});

// ------------------------------------------------------------------ arrays

test("a range where one value belongs (an array formula: SUMPRODUCT((B1:B3>1)*1), SUM((..)*(..))) is not worked out: the stored result, marked", () => {
  const rows = [
    ["", "1", "=SUMPRODUCT((B1:B3>1)*1)", "=SUMPRODUCT(--(B1:B3>1))", "=SUM((B1:B3>1)*(B1:B3<9))", "=MATCH(1,(B1:B3=2)*1,0)", "=B1:B3*2", "=IFERROR(B1:B3*2,5)", "=ISERROR(B1:B3)"],
    ["", "2"],
    ["", "3"],
  ];
  const fc = {};
  for (let c = 2; c < rows[0].length; c++) fc[`0:${c}`] = [rows[0][c], 9208];
  const e = engineOver(rows, fc);
  for (let c = 2; c < rows[0].length; c++) {
    assert.equal(shown(e, 0, c), "9208", rows[0][c]);
    assert.equal(e.isStored(0, 0, c), true, rows[0][c]);
  }
  // Ranges where ranges belong are still worked out, and a one-cell range is that cell.
  // A one-cell reference where a range belongs is a range of that cell (it was #VALUE!).
  const forms = ["=SUMPRODUCT(A1:B1,A1:B1)", "=SUM(A1:B1)", '=COUNTIF(A1:B1,">1")', "=A1:A1*3", "=INDEX(A1:B1,2)", '=COUNTIF(B1,">1")', "=ROWS(A1)", "=SUMPRODUCT(B1,B1)", "=INDEX(B1,1)", "=MATCH(2,B1,0)", '=SUMIF(A1,">0",B1)'];
  const plain = engineOver([["1", "2", ...forms]], {});
  assert.deepEqual(forms.map((_, i) => shown(plain, 0, i + 2)), ["5", "3", "1", "3", "2", "1", "1", "4", "2", "1", "2"]);
  for (let i = 0; i < forms.length; i++) assert.equal(plain.isStored(0, 0, i + 2), false, forms[i]);
});

test("an array formula keeps the result the file stores in every save: in place, rewritten, .ods and .csv", () => {
  const ws = XLSX.utils.aoa_to_sheet([[1, 5, { t: "n", v: 9208, f: "SUMPRODUCT((B1:B3>1)*1)" }, { t: "n", v: 77, f: "SUM((B1:B3>1)*(B1:B3<9))" }], [2, 6], [3, 7]]);
  const book = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(book, ws, "Sheet1");
  const bytes = new Uint8Array(XLSX.write(book, { type: "array", bookType: "xlsx" }));
  const open = () => {
    const m = reader.readWorkbook(bytes, "xlsx");
    if (m.xlsx) m.xlsx.snapshot = wb.snapshotOf(m.sheets);
    return m;
  };
  const cachedC1D1 = (out) => {
    const s = XLSX.read(out, { type: "array", cellFormula: true }).Sheets.Sheet1;
    return [s.C1.v, s.D1.v];
  };
  // In place: an edit elsewhere; rewritten: a row inserted (a rebuild), so the results are written again.
  const edited = open();
  edited.sheets[0].cells[0][0] = "4";
  assert.deepEqual(cachedC1D1(wb.serializeModel(edited).bytes), [9208, 77]);
  const moved = open();
  moved.sheets[0].cells.push(["", "", "", "x"]);
  moved.sheets[0].shifts = 1;
  assert.deepEqual(cachedC1D1(wb.serializeModel(moved).bytes), [9208, 77]);
  assert.deepEqual(cachedC1D1(wb.serializeModel(wb.retarget(open(), "ods")).bytes), [9208, 77]);
  const csv = new TextDecoder().decode(wb.serializeModel(wb.retarget(open(), "csv", 0)).bytes).split(/\r?\n/)[0];
  assert.equal(csv, "1,5,9208,77");
});
