"use strict";
// Workbook cells through the save paths: dates in every time zone, the
// rewrite a row or column insert falls back to, and Save As .csv. Saved
// files are read back with SheetJS directly (cell types and number formats,
// not grid text).
const test = require("node:test");
const { readModel } = require("./helpers/read-model");
const assert = require("node:assert/strict");
const fs = require("fs");
const path = require("path");
const { execFileSync } = require("child_process");
const XLSX = require("xlsx");
const { unzipSync } = require("fflate");
const fx = require("./xlsx-fixtures.js");
const h = require("./helpers/sheet-provider.js");

test.after(h.cleanup);

const MAIN = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
const RELS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const PKG = "http://schemas.openxmlformats.org/package/2006/relationships";
const RT = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/";
const DECL = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n';

// Shared strings: plain, rich text with two runs, leading/trailing spaces, and text that looks like other types.
const SST = [
  "<si><t>Name</t></si>",
  '<si><r><rPr><b/></rPr><t>Bold</t></r><r><t xml:space="preserve"> and plain</t></r></si>',
  '<si><t xml:space="preserve">  padded  </t></si>',
  "<si><t>007</t></si>",
  "<si><t>12345678901234567890</t></si>",
  "<si><t>=not a formula</t></si>",
  "<si><t>TRUE</t></si>",
  "<si><t>1e5</t></si>",
  "<si><t>=A1 note</t></si>",
];

// Styles: 1 = m/d/yy h:mm (22), 2 = text (49), 3 = m/d/yyyy (14), 4 = h:mm (20), 5 = [h]:mm:ss (46), 6 = h:mm:ss (21).
const SHEET = `${DECL}<worksheet xmlns="${MAIN}" xmlns:r="${RELS}"><dimension ref="A1:E6"/><sheetData>
<row r="1"><c r="A1" t="s"><v>0</v></c><c r="B1" t="s"><v>1</v></c><c r="C1" t="s"><v>2</v></c></row>
<row r="2"><c r="A2" t="s" s="2"><v>3</v></c><c r="B2" t="s" s="2"><v>4</v></c><c r="C2" t="s"><v>5</v></c><c r="D2" s="3"><v>45000.99</v></c><c r="E2" t="s"><v>8</v></c></row>
<row r="3"><c r="A3" t="s"><v>6</v></c><c r="B3" t="s"><v>7</v></c><c r="C3" s="1"><v>45000.75</v></c><c r="D3" s="4"><v>0.75</v></c></row>
<row r="4"><c r="A4"><v>1</v></c><c r="B4"><f t="shared" ref="B4:B6" si="0">A4*10</f><v>10</v></c><c r="C4" s="3"><v>45000</v></c><c r="D4" t="e"><v>#N/A</v></c></row>
<row r="5"><c r="A5"><v>2</v></c><c r="B5"><f t="shared" si="0"/><v>20</v></c><c r="C5" s="3"><f>FAKEFN(A5)</f><v>45001</v></c></row>
<row r="6"><c r="A6"><v>3</v></c><c r="B6"><f t="shared" si="0"/><v>30</v></c><c r="C6" t="s"><v>1</v></c></row>
</sheetData></worksheet>`;

const STYLES = `${DECL}<styleSheet xmlns="${MAIN}"><fonts count="1"><font><sz val="11"/><name val="Calibri"/></font></fonts>
<fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills>
<borders count="1"><border/></borders><cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>
<cellXfs count="7"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>
<xf numFmtId="22" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/>
<xf numFmtId="49" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/>
<xf numFmtId="14" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/>
<xf numFmtId="20" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/>
<xf numFmtId="46" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/>
<xf numFmtId="21" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/></cellXfs></styleSheet>`;

function book({ second = false, date1904 = false, sheet = SHEET } = {}) {
  const sheets = second
    ? `<sheet name="Data" sheetId="1" r:id="rId1"/><sheet name="Other" sheetId="2" r:id="rId4"/>`
    : `<sheet name="Data" sheetId="1" r:id="rId1"/>`;
  const parts = {
    "[Content_Types].xml": `${DECL}<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>${second ? '<Override PartName="/xl/worksheets/sheet2.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>' : ""}<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/><Override PartName="/xl/sharedStrings.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml"/></Types>`,
    "_rels/.rels": `${DECL}<Relationships xmlns="${PKG}"><Relationship Id="rId1" Type="${RT}officeDocument" Target="xl/workbook.xml"/></Relationships>`,
    "xl/workbook.xml": `${DECL}<workbook xmlns="${MAIN}" xmlns:r="${RELS}">${date1904 ? '<workbookPr date1904="1"/>' : ""}<sheets>${sheets}</sheets><calcPr calcId="191029"/></workbook>`,
    "xl/_rels/workbook.xml.rels": `${DECL}<Relationships xmlns="${PKG}"><Relationship Id="rId1" Type="${RT}worksheet" Target="worksheets/sheet1.xml"/><Relationship Id="rId2" Type="${RT}styles" Target="styles.xml"/><Relationship Id="rId3" Type="${RT}sharedStrings" Target="sharedStrings.xml"/>${second ? `<Relationship Id="rId4" Type="${RT}worksheet" Target="worksheets/sheet2.xml"/>` : ""}</Relationships>`,
    "xl/worksheets/sheet1.xml": sheet,
    "xl/styles.xml": STYLES,
    "xl/sharedStrings.xml": `${DECL}<sst xmlns="${MAIN}" count="${SST.length + 1}" uniqueCount="${SST.length}">${SST.join("")}</sst>`,
  };
  if (second) {
    parts["xl/worksheets/sheet2.xml"] = `${DECL}<worksheet xmlns="${MAIN}"><sheetData><row r="1"><c r="A1" t="s"><v>0</v></c><c r="B1"><v>99</v></c></row></sheetData></worksheet>`;
  }
  return fx.packageOf(parts);
}

const sheetOf = (bytes, i = 0) => {
  const wb = XLSX.read(bytes, { type: "array", cellNF: true });
  return wb.Sheets[wb.SheetNames[i]];
};

const part = (bytes, name) => unzipSync(bytes, { filter: (f) => f.name === name })[name];

// ------------------------------------------------------------ the patch path (no rows or columns moved)

test("xlsx one edit: sharedStrings.xml is untouched and every other cell reads the same, rich text included", async () => {
  const bytes = book();
  const s = await h.open(bytes, "a.xlsx");
  await s.edit(0, 3, 0, "5"); // A4
  const out = await s.save();
  assert.ok(Buffer.from(part(out, "xl/sharedStrings.xml")).equals(Buffer.from(part(bytes, "xl/sharedStrings.xml"))));
  const a = sheetOf(bytes);
  const b = sheetOf(out);
  for (const ref of ["A1", "B1", "C1", "A2", "B2", "C2", "D2", "E2", "A3", "B3", "C3", "D3", "C4", "D4", "C6", "A5", "A6"]) {
    assert.equal(b[ref].t, a[ref].t, ref);
    assert.equal(b[ref].v, a[ref].v, ref);
  }
  assert.equal(b.B1.r === undefined ? "plain" : "rich", a.B1.r === undefined ? "plain" : "rich");
  assert.equal(b.B5.f, a.B5.f, "shared formula dependent kept");
  assert.equal(b.A4.v, 5);
});

test("xlsx: a second workbook opened in the same process does not disturb the first one's save", async () => {
  const first = await h.open(book(), "a.xlsx");
  const second = await h.open(fx.buildWorkbook(), "b.xlsx");
  await second.edit(0, 1, 0, "7");
  await second.save();
  await first.edit(0, 0, 0, "Renamed");
  const b = sheetOf(await first.save());
  assert.equal(b.A1.v, "Renamed");
  assert.equal(b.B1.v, "Bold and plain");
  assert.equal(b.A2.v, "007");
  assert.equal(b.C6.v, "Bold and plain");
});

test("xlsx: the never-edited cells of a reopened (hot-exit backup) workbook save unchanged", async () => {
  const s = await h.open(book(), "a.xlsx");
  await s.edit(0, 3, 0, "5");
  const restored = readModel(h.workbook.backupBytes(s.doc.model), "xlsx");
  const out = h.workbook.serializeModel(restored).bytes;
  assert.ok(Buffer.from(part(out, "xl/sharedStrings.xml")).equals(Buffer.from(part(book(), "xl/sharedStrings.xml"))));
  assert.equal(sheetOf(out).A4.v, 5);
  assert.equal(sheetOf(out).B1.v, "Bold and plain");
});

// ------------------------------------------------------------ dates and the time zone

// Pacific/Apia skipped 2011-12-30 when it moved across the date line.
const ZONES = ["Pacific/Apia", "Pacific/Auckland", "Pacific/Kiritimati", "Asia/Kolkata", "UTC", "America/St_Johns", "America/Los_Angeles", "Etc/GMT+12"];

/** Parse `bytes` as `type` in a child process running in time zone `tz`; returns what `pick` (source text) returns for the model. */
function underZone(tz, bytes, type, pick) {
  const file = path.join(h.tmp, `tz-${Math.random().toString(36).slice(2)}.${type}`);
  fs.writeFileSync(file, bytes);
  const script = `
    const wb = require(${JSON.stringify(path.join(__dirname, "..", "dist", "workbook.js"))});
    wb.parseModel(new Uint8Array(require("fs").readFileSync(${JSON.stringify(file)})), ${JSON.stringify(type)}).then((m) => {
      process.stdout.write(JSON.stringify((${pick})(m)));
    });
  `;
  return JSON.parse(execFileSync(process.execPath, ["-e", script], { env: { ...process.env, TZ: tz }, encoding: "utf8" }));
}

test("xlsx date cells read as the same day and time in every time zone", () => {
  const bytes = book();
  for (const tz of ZONES) {
    const got = underZone(tz, bytes, "xlsx", "(m) => { const c = m.sheets[0].cells; return [c[1][3], c[2][2], c[2][3], c[3][2], m.sheets[0].fc['4:2'][1]]; }");
    // 45000.99 as m/d/yyyy is the 15th (23:45, not shown); 45000.75 as m/d/yy h:mm is 18:00 that day;
    // 0.75 as h:mm is a time of day only; the cached result of a formula Sheet Editor cannot compute is a date too.
    assert.deepEqual(got, ["2023-03-15", "2023-03-15 18:00", "18:00", "2023-03-15", "2023-03-16"], `TZ=${tz}`);
  }
});

test("date and time texts at the edges: the 1900 leap-year day, rounding, elapsed time, seconds", () => {
  // [serial, style, expected]
  const cases = [
    [0, 3, "1900-01-00"],
    [1, 3, "1900-01-01"],
    [59, 3, "1900-02-28"],
    [60, 3, "1900-02-29"],
    [61, 3, "1900-03-01"],
    [40907, 3, "2011-12-30"],
    [2958465, 3, "9999-12-31"],
    [2958466, 3, "2958466"],
    [45000.999999, 3, "2023-03-15"],
    [45000.999999, 1, "2023-03-16 00:00"],
    [45000.5000116, 1, "2023-03-15 12:00:01"],
    [45000.5, 6, "12:00:00"],
    [1.5, 5, "36:00:00"],
    [0.75, 4, "18:00"],
  ];
  const row = cases.map(([v, st], i) => `<c r="${XLSX.utils.encode_col(i)}1" s="${st}"><v>${v}</v></c>`).join("");
  const bytes = book({ sheet: `${DECL}<worksheet xmlns="${MAIN}"><sheetData><row r="1">${row}</row></sheetData></worksheet>` });
  for (const tz of ZONES) {
    assert.deepEqual(underZone(tz, bytes, "xlsx", "(m) => m.sheets[0].cells[0]"), cases.map((c) => c[2]), `TZ=${tz}`);
  }
});

test("times whose format shows tenths or hundredths of a second keep them in the grid and in Save As .csv", async () => {
  const cells = [
    [(5 * 60 + 30.5) / 86400, "mm:ss.0", "00:05:30.5"],
    [1.25 + 0.25 / 86400, "[mm]:ss.00", "30:00:00.25"],
    [0.5 + 0.123 / 86400, "h:mm:ss.000", "12:00:00.123"],
    [59.96 / 86400, "mm:ss.0", "00:01:00.0"],
    [45000.75 + 1.5 / 86400, "yyyy-mm-dd hh:mm:ss.0", "2023-03-15 18:00:01.5"],
    [(5 * 60 + 30.5) / 86400, "mm:ss", "00:05:31"],
  ];
  const src = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(src, XLSX.utils.aoa_to_sheet([cells.map(([v, z]) => ({ t: "n", v, z }))]), "S");
  const bytes = new Uint8Array(XLSX.write(src, { type: "array", bookType: "xlsx" }));
  assert.deepEqual(readModel(bytes, "xlsx").sheets[0].cells[0], cells.map((c) => c[2]));
  const s = await h.open(bytes, "a.xlsx");
  assert.equal(Buffer.from(await s.saveAs("a.csv")).toString("utf8").split("\n")[0], cells.map((c) => c[2]).join(","));
});

test("dates in a 1904-based workbook read as the same day as in Excel", () => {
  // 43538 in the 1904 date system is 2023-03-15.
  const bytes = book({ date1904: true, sheet: SHEET.replace("<v>45000</v>", "<v>43538</v>") });
  for (const tz of ["Pacific/Auckland", "America/Los_Angeles"]) {
    assert.equal(underZone(tz, bytes, "xlsx", "(m) => m.sheets[0].cells[3][2]"), "2023-03-15", `TZ=${tz}`);
  }
});

test(".ods, .xls and .xlsb date cells read as the same day in every time zone", () => {
  const ws = XLSX.utils.aoa_to_sheet([[{ t: "n", v: 45000, z: "yyyy-mm-dd" }, { t: "n", v: 45000.75, z: "yyyy-mm-dd hh:mm" }]]);
  const wb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb, ws, "S");
  for (const type of ["ods", "xls", "xlsb"]) {
    const bytes = new Uint8Array(XLSX.write(wb, { type: "array", bookType: type }));
    for (const tz of ["Pacific/Auckland", "America/Los_Angeles"]) {
      assert.deepEqual(underZone(tz, bytes, type, "(m) => m.sheets[0].cells[0]"), ["2023-03-15", "2023-03-15 18:00"], `${type} TZ=${tz}`);
    }
  }
});

test("a date-formatted number no date can show reads as its number, not as a blank cell", () => {
  const bytes = book({ sheet: SHEET.replace("<v>45000</v>", "<v>-5</v>") });
  assert.equal(readModel(bytes, "xlsx").sheets[0].cells[3][2], "-5");
});

test("text in a date-formatted cell reads as its text", () => {
  const bytes = book({ sheet: SHEET.replace('<c r="C4" s="3"><v>45000</v></c>', '<c r="C4" s="3" t="s"><v>0</v></c>') });
  assert.equal(readModel(bytes, "xlsx").sheets[0].cells[3][2], "Name");
});

test("xlsx Save As .csv keeps the time of a date-time", async () => {
  const s = await h.open(book(), "a.xlsx");
  const csv = Buffer.from(await s.saveAs("a.csv")).toString("utf8");
  assert.equal(csv.split("\n")[2], "TRUE,1e5,2023-03-15 18:00,18:00,", `the date-time row was written as: ${csv.split("\n")[2]}`);
});

// ------------------------------------------------------------ the rewrite path (after a row insert)

/** Open `bytes`, run `ops` (webview messages) and save; returns the saved first sheet and the session. */
async function rewritten(ops = [{ type: "structural", sheet: 0, op: "addRow", index: 0 }], bytes = book(), name = "a.xlsx") {
  const s = await h.open(bytes, name);
  // The stub answers "Continue" to the formatting question.
  for (const op of ops) await s.send(op);
  return { ws: sheetOf(await s.save()), s };
}

test("xlsx rewrite after a row insert: text that looks like a number keeps its leading zeros", async () => {
  const { ws } = await rewritten();
  assert.equal(ws.A3.t, "s", `A3 ("007") was written as type ${ws.A3.t} value ${ws.A3.v}`);
  assert.equal(ws.A3.v, "007");
});

test("xlsx rewrite after a row insert: a 20-digit ID stored as text keeps every digit", async () => {
  const { ws } = await rewritten();
  assert.equal(ws.B3.t, "s");
  assert.equal(ws.B3.v, "12345678901234567890", `B3 became ${ws.B3.t}:${ws.B3.v}`);
});

test("xlsx rewrite after a row insert: text that starts with = stays text, not a formula", async () => {
  const { ws } = await rewritten();
  assert.equal(ws.C3.f, undefined, `C3 became the formula =${ws.C3.f} with value ${ws.C3.v}`);
  assert.equal(ws.C3.v, "=not a formula");
  // Text that reads like a reference is not moved with the rows either.
  assert.equal(ws.E3.f, undefined);
  assert.equal(ws.E3.v, "=A1 note");
});

test("xlsx rewrite after a row insert: the text TRUE and 1e5 stay text", async () => {
  const { ws } = await rewritten();
  assert.equal(ws.A4.t, "s", `A4 ("TRUE") became ${ws.A4.t}:${ws.A4.v}`);
  assert.equal(ws.A4.v, "TRUE");
  assert.equal(ws.B4.t, "s", `B4 ("1e5") became ${ws.B4.t}:${ws.B4.v}`);
  assert.equal(ws.B4.v, "1e5");
});

test("xlsx rewrite after a row insert: dates, date-times and times stay serial numbers with their number format", async () => {
  const { ws } = await rewritten();
  const before = sheetOf(book());
  // Each cell one row down from where it was: numFmt 22, 14, 20 and 14.
  const cells = { C4: ["C3", 45000.75], D3: ["D2", 45000.99], D4: ["D3", 0.75], C5: ["C4", 45000] };
  for (const [ref, [was, v]] of Object.entries(cells)) {
    assert.equal(ws[ref].t, "n", `${ref} became ${ws[ref].t}:${ws[ref].v}`);
    assert.equal(ws[ref].v, v, ref);
    assert.equal(ws[ref].z, before[was].z, ref);
  }
});

test("xlsx rewrite after a row insert: an error value stays an error", async () => {
  const { ws, s } = await rewritten();
  assert.equal(s.doc.model.sheets[0].cells[4][3], "#N/A", "the grid shows the error");
  assert.equal(ws.D5.t, "e", `D5 became ${ws.D5.t}:${ws.D5.v}`);
  assert.equal(ws.D5.w, "#N/A");
});

test("xlsx rewrite after a row insert: text with leading and trailing spaces and rich text keep their text", async () => {
  const { ws } = await rewritten();
  assert.equal(ws.C2.v, "  padded  ");
  assert.equal(ws.B2.v, "Bold and plain");
  assert.equal(ws.B7.f, "A7*10", "shared formula dependent moved with its row");
});

test("xlsx rewrite: cells the user edited are read as typed, cells cleared stay cleared", async () => {
  const { ws } = await rewritten([
    { type: "structural", sheet: 0, op: "addRow", index: 0 },
    { type: "editCell", sheet: 0, row: 2, col: 0, value: "008" }, // was "007"
    { type: "editCell", sheet: 0, row: 3, col: 0, value: "FALSE" }, // was the text TRUE
    { type: "editCell", sheet: 0, row: 4, col: 3, value: "" }, // was #N/A
    { type: "editCell", sheet: 0, row: 3, col: 2, value: "2023-03-15" }, // was a date-time
  ]);
  assert.deepEqual([ws.A3.t, ws.A3.v], ["n", 8]);
  assert.deepEqual([ws.A4.t, ws.A4.v], ["b", false]);
  assert.equal(ws.D5, undefined);
  assert.deepEqual([ws.C4.t, ws.C4.v], ["s", "2023-03-15"]);
});

test("xlsx rewrite after column and row moves, undo included: each kept cell follows its column and row", async () => {
  const { ws } = await rewritten([
    { type: "structural", sheet: 0, op: "delCol", index: 0 }, // A goes; B -> A
    { type: "structural", sheet: 0, op: "addRow", index: 1 }, // a row above row 2
    { type: "structural", sheet: 0, op: "addCol", index: 1 }, // a column before B
    { type: "structural", sheet: 0, op: "delRow", index: 0 }, // row 1 goes
  ]);
  // "12345678901234567890" was B2: column A deleted -> A2, a row inserted above -> A3, row 1 deleted -> A2.
  assert.deepEqual([ws.A2.t, ws.A2.v], ["s", "12345678901234567890"]);
  // "1e5" was B3 -> A3 -> A4 -> A3. "=not a formula" was C2 -> B2 -> B3 -> C3 -> C2.
  assert.deepEqual([ws.A3.t, ws.A3.v], ["s", "1e5"]);
  assert.deepEqual([ws.C2.t, ws.C2.v, ws.C2.f], ["s", "=not a formula", undefined]);
  // The date-time was C3 -> B3 -> B4 -> C4 -> C3.
  assert.deepEqual([ws.C3.t, ws.C3.v, ws.C3.z], ["n", 45000.75, "m/d/yy h:mm"]);
});

test("xlsx rewrite: an insert and its undo, then another insert, keep every cell's type", async () => {
  const s = await h.open(book(), "a.xlsx");
  await s.send({ type: "structural", sheet: 0, op: "addRow", index: 0 });
  s.undo();
  await s.send({ type: "structural", sheet: 0, op: "addCol", index: 0 });
  const ws = sheetOf(await s.save());
  assert.deepEqual([ws.B2.t, ws.B2.v], ["s", "007"]);
  assert.deepEqual([ws.D3.t, ws.D3.v], ["n", 45000.75]);
});

test("xlsx rewrite of a hot-exit backup taken after a row insert keeps every cell's type", async () => {
  const s = await h.open(book(), "a.xlsx");
  await s.send({ type: "structural", sheet: 0, op: "addRow", index: 0 });
  const restored = readModel(h.workbook.backupBytes(s.doc.model), "xlsx");
  const ws = sheetOf(h.workbook.serializeModel(restored).bytes);
  assert.deepEqual([ws.A3.t, ws.A3.v], ["s", "007"]);
  assert.deepEqual([ws.C4.t, ws.C4.v], ["n", 45000.75]);
  assert.deepEqual([ws.D5.t, ws.D5.w], ["e", "#N/A"]);
});

test("a 1904-based workbook rewritten after a row insert keeps its dates", async () => {
  const bytes = book({ date1904: true, sheet: SHEET.replace("<v>45000</v>", "<v>43538</v>") });
  const s = await h.open(bytes, "a.xlsx");
  await s.send({ type: "structural", sheet: 0, op: "addRow", index: 0 });
  const out = await s.save();
  const wb = XLSX.read(out, { type: "array", cellNF: true });
  assert.equal(wb.Workbook?.WBProps?.date1904, true);
  assert.equal(XLSX.SSF.format("yyyy-mm-dd", wb.Sheets.Data.C5.v, { date1904: true }), "2023-03-15");
});

test("Save As .xlsb, .xls and .ods keeps text that looks like a number, dates and errors", async () => {
  for (const type of ["xlsb", "xls", "ods"]) {
    h.fake.warnings.length = 0;
    const s = await h.open(book(), "a.xlsx");
    const ws = sheetOf(await s.saveAs(`b.${type}`));
    assert.deepEqual([ws.A2.t, ws.A2.v], ["s", "007"], type);
    assert.deepEqual([ws.B3.t, ws.B3.v], ["s", "1e5"], type);
    assert.deepEqual([ws.C3.t, ws.C3.v], ["n", 45000.75], type);
    assert.ok(XLSX.SSF.is_date(ws.C3.z), `${type} C3 keeps a date format, not ${ws.C3.z}`);
    if (type === "ods") {
      // .ods cannot hold an error value without a formula: it is written as its text, and the save says so.
      assert.deepEqual([ws.D4.t, ws.D4.v], ["s", "#N/A"], type);
      assert.ok(h.fake.warnings.some((w) => /D4/.test(w.message) && /error/.test(w.message)), "the save names the error cell");
    } else {
      assert.deepEqual([ws.D4.t, ws.D4.w], ["e", "#N/A"], type);
    }
  }
});

test("Save As .ods keeps every date and time a date or time, whatever its number format", async () => {
  // Excel's long and locale date styles start with a locale tag, which SheetJS's .ods writer cannot read.
  const formats = [
    "m/d/yyyy;@", "[$-409]m/d/yyyy", "[$-409]mmmm d, yyyy;@", "[$-F800]dddd\\,\\ mmmm\\ dd\\,\\ yyyy", "[$-x-sysdate]dddd, mmmm dd, yyyy",
    "[$-F400]h:mm:ss\\ AM/PM", "[$-409]h:mm AM/PM;@", "[$-x-systime]h:mm:ss AM/PM", "[Red]m/d/yyyy", "MM/DD/YYYY", "YYYY-MM-DD",
    "\\Q\\1 yyyy", "e/m/d", '[$-411]ggge"年"m"月"d"日"', '[DBNum1][$-804]yyyy"年"m"月"d"日"', "[<1]h:mm;d",
    "d-mmm-yy", "yyyy-mm-dd hh:mm:ss", "[h]:mm:ss", "h:mm", '"Day "d',
  ];
  const values = [45001, 45001.75, 0.5];
  const rows = formats.map((z) => values.map((v) => ({ t: "n", v, z })));
  const src = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(src, XLSX.utils.aoa_to_sheet(rows), "S");
  const s = await h.open(new Uint8Array(XLSX.write(src, { type: "array", bookType: "xlsx" })), "a.xlsx");
  const out = await s.saveAs("b.ods");
  const grid = s.doc.model.sheets[0].cells;
  const back = readModel(out, "ods").sheets[0].cells;
  const ws = sheetOf(out);
  formats.forEach((z, r) =>
    values.forEach((v, c) => {
      const cell = ws[XLSX.utils.encode_cell({ r, c })];
      assert.equal(back[r][c], grid[r][c], `${z} ${v}: the grid text`);
      assert.ok(XLSX.SSF.is_date(cell.z), `${z} ${v} is written with ${cell.z}, not a date format`);
      assert.ok(Math.abs(cell.v - v) < 1e-9, `${z} ${v} reads back as ${cell.v}`);
    }),
  );
  // The .ods reopened, edited and saved in place: its formats are now as SheetJS reads them from .ods.
  const again = await h.open(out, "b.ods");
  await again.edit(0, formats.length, 0, "1");
  const out2 = await again.save();
  const back2 = readModel(out2, "ods").sheets[0].cells;
  const ws2 = sheetOf(out2);
  formats.forEach((z, r) =>
    values.forEach((v, c) => {
      const cell = ws2[XLSX.utils.encode_cell({ r, c })];
      assert.equal(back2[r][c], grid[r][c], `${z} ${v}: the grid text after a second save`);
      assert.ok(XLSX.SSF.is_date(cell.z), `${z} ${v} is written with ${cell.z} after a second save`);
      assert.ok(Math.abs(cell.v - v) < 1e-9, `${z} ${v} reads back as ${cell.v} after a second save`);
    }),
  );
});

test("an .ods saved after an edit keeps its other cells' types", async () => {
  const src = XLSX.utils.aoa_to_sheet([[{ t: "s", v: "007" }, { t: "s", v: "TRUE" }, { t: "n", v: 45000, z: "yyyy-mm-dd" }, { t: "n", v: 1 }]]);
  const book2 = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(book2, src, "S");
  const s = await h.open(new Uint8Array(XLSX.write(book2, { type: "array", bookType: "ods" })), "a.ods");
  await s.edit(0, 0, 3, "2");
  const ws = sheetOf(await s.save());
  assert.deepEqual([ws.A1.t, ws.A1.v], ["s", "007"]);
  assert.deepEqual([ws.B1.t, ws.B1.v], ["s", "TRUE"]);
  assert.deepEqual([ws.C1.t, ws.C1.v], ["n", 45000]);
  assert.deepEqual([ws.D1.t, ws.D1.v], ["n", 2]);
});

test("Save As .csv writes text that starts with = as its text, not as a formula result, and says other programs may run it", async () => {
  h.fake.warnings.length = 0;
  const s = await h.open(book(), "a.xlsx");
  const csv = Buffer.from(await s.saveAs("a.csv")).toString("utf8");
  assert.equal(csv.split("\n")[1], "007,12345678901234567890,=not a formula,2023-03-15,=A1 note");
  // C5 =FAKEFN(A5) is written with its stored result, which a .csv keeps as a value: that has its own note (see stale-stored.test.js).
  const stale = /formula result\(s\) as the file stored them/;
  const notes = h.fake.warnings.filter((w) => !w.modal && /formula/.test(w.message) && !stale.test(w.message));
  assert.equal(notes.length, 1, "one note after the save");
  assert.match(notes[0].message, /C2, E2/);
  assert.match(notes[0].message, /may (read|run) them as formulas/);
  // Retyped as a value, a cell is not named; a CSV saved as CSV is not either.
  h.fake.warnings.length = 0;
  const t = await h.open(book(), "b.xlsx");
  await t.edit(0, 1, 2, "plain");
  await t.edit(0, 1, 4, "plain");
  await t.saveAs("b.csv");
  const c = await h.open(new TextEncoder().encode("=1+1,a\n"), "c.csv");
  await c.edit(0, 0, 1, "b");
  await c.saveAs("d.csv");
  assert.equal(h.fake.warnings.filter((w) => /formula/.test(w.message) && !stale.test(w.message)).length, 0);
});

test("Save As .tsv of a .csv, and .csv of a .tsv, says that text starting with = may run as a formula", async () => {
  for (const [from, to, text] of [["a.csv", "b.tsv", "=1+1,a,-x\n"], ["c.tsv", "d.csv", "=1+1\ta\t-x\n"]]) {
    h.fake.warnings.length = 0;
    const s = await h.open(new TextEncoder().encode(text), from);
    await s.saveAs(to);
    const notes = h.fake.warnings.filter((w) => !w.modal && /formula/.test(w.message));
    assert.equal(notes.length, 1, `${from} to ${to}: one note after the save`);
    assert.match(notes[0].message, /A1, C1/);
    assert.match(notes[0].message, /may run them as formulas/);
  }
});

test("Save As .csv names text that starts with a tab, a carriage return, or spaces before = + - @, and not numbers", async () => {
  const ws = XLSX.utils.aoa_to_sheet([["\tcmd", "\r=1", " =1+1", "  @SUM(A1)", " -A1", " -5", "-5", "+1e3", "x", " "]]);
  const wb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb, ws, "S");
  h.fake.warnings.length = 0;
  const s = await h.open(new Uint8Array(XLSX.write(wb, { type: "array", bookType: "xlsx" })), "lead.xlsx");
  await s.saveAs("lead.csv");
  const notes = h.fake.warnings.filter((w) => !w.modal && /formula/.test(w.message));
  assert.equal(notes.length, 1);
  assert.match(notes[0].message, /A1, B1, C1, D1, E1\b/);
  assert.doesNotMatch(notes[0].message, /F1|G1|H1|I1|J1/);
});

test("the note about text that starts with = is not hidden by an earlier note, and comes for each .csv written", async () => {
  h.fake.warnings.length = 0;
  const s = await h.open(book(), "a.xlsx");
  // Save As .ods first: its note says the error value D4 was saved as text.
  await s.saveAs("b.ods");
  await s.saveAs("c.csv");
  await s.saveAs("d.csv");
  const notes = h.fake.warnings.filter((w) => !w.modal).map((w) => w.message);
  assert.equal(notes.filter((m) => /D4/.test(m) && /error/.test(m)).length, 1, "the .ods note");
  assert.equal(notes.filter((m) => /starts with "="/.test(m)).length, 2, "one = note per .csv file");
});

test("a backup that does not say where rows moved is restored, and its rewrite says text may be saved as numbers", async () => {
  const s = await h.open(book(), "a.xlsx");
  await s.send({ type: "structural", sheet: 0, op: "addRow", index: 0 });
  // A backup as an older version wrote it: no "moves".
  const backup = h.workbook.backupBytes(s.doc.model);
  const view = new DataView(backup.buffer, backup.byteOffset, backup.byteLength);
  const length = view.getUint32(8, true);
  const json = JSON.parse(Buffer.from(backup.subarray(12, 12 + length)).toString("utf8"));
  for (const sheet of json.sheets) delete sheet.moves;
  const text = Buffer.from(JSON.stringify(json));
  const old = new Uint8Array(12 + text.length + backup.length - 12 - length);
  old.set(backup.subarray(0, 8));
  new DataView(old.buffer).setUint32(8, text.length, true);
  old.set(text, 12);
  old.set(backup.subarray(12 + length), 12 + text.length);
  const restored = readModel(old, "xlsx");
  const result = h.workbook.serializeModel(restored);
  assert.match(result.warning, /restored/);
  assert.equal(sheetOf(result.bytes).A1, undefined, "the inserted row is still there");
  // A second hot exit of the restored window still knows.
  const again = readModel(h.workbook.backupBytes(restored), "xlsx");
  assert.match(h.workbook.serializeModel(again).warning, /restored/);
});

// ------------------------------------------------------------ .ods/.xls/.xlsb backups hold the file as opened

test("an .ods, .xls or .xlsb backup holds the file as opened and the grid, and restores the same cells, results and marks", async () => {
  for (const type of ["ods", "xls", "xlsb"]) {
    const bytes = otherBook(type);
    const s = await h.open(bytes, `opened.${type}`);
    await s.edit(0, 0, 0, "007");
    await s.edit(0, 1, 0, "=A1*2");
    const backup = h.workbook.backupBytes(s.doc.model);
    assert.equal(Buffer.from(backup.subarray(0, 8)).toString("latin1"), "SEBKUP01", type);
    assert.ok(Buffer.from(backup.subarray(backup.length - bytes.length)).equals(Buffer.from(bytes)), `${type}: the file as opened`);
    const restored = readModel(backup, type);
    assert.deepEqual(restored.sheets.map((x) => x.cells), s.doc.model.sheets.map((x) => x.cells), type);
    const before = h.workbook.engineOf(s.doc.model), after = h.workbook.engineOf(restored);
    for (const [r, c] of [[0, 2], [1, 0]]) {
      const see = (e) => [require(path.join(__dirname, "..", "dist", "formula.js")).display(e.value(0, r, c)), e.isStored(0, r, c)];
      assert.deepEqual(see(after), see(before), `${type} ${r}:${c}`);
    }
    // A second hot exit of the restored window holds the same file.
    assert.ok(Buffer.from(h.workbook.backupParts(h.workbook.backupBytes(restored), type).packageBytes).equals(Buffer.from(bytes)), type);
    s.close();
  }
});

test("an .ods, .xls or .xlsb backup is restored through the editor with its edits unsaved", async () => {
  for (const type of ["ods", "xls", "xlsb"]) {
    const s = await h.open(otherBook(type), `restore.${type}`);
    await s.edit(0, 0, 1, "41");
    const dest = h.Uri.file(path.join(h.tmp, `restore-${type}.backup`));
    const backup = await s.provider.backupCustomDocument(s.doc, { destination: dest });
    s.close();
    const again = await h.open(undefined, `restore.${type}`, { file: s.file, backupId: backup.id });
    assert.equal(again.doc.model.sheets[0].cells[0][1], "41", type);
    assert.ok(Buffer.from(again.doc.model.opened.bytes).equals(Buffer.from(s.doc.model.opened.bytes)), type);
    // Its own copy of the file, not a view of the whole backup (grid JSON and all).
    assert.equal(again.doc.model.opened.bytes.buffer.byteLength, again.doc.model.opened.bytes.length, type);
    again.close();
    await backup.delete();
  }
});

test("taking an .ods, .xls or .xlsb backup works out no formula", () => {
  // The engine the provider's copy of the workbook module loads (see helpers/sheet-provider.js).
  const wb = h.workbook;
  const Formula = require(path.join(path.dirname(h.workbookFile), "formula.js"));
  const create = Formula.createEngine;
  let engines = 0;
  Formula.createEngine = (...args) => (engines++, create(...args));
  try {
    for (const type of ["ods", "xls", "xlsb"]) {
      const model = readModel(otherBook(type), type);
      model.sheets[0].cells[1] = ["=SUM(A1:C1)"];
      wb.backupBytes(model);
    }
    // The count sees the engine a save makes.
    wb.serializeModel(readModel(otherBook("ods"), "ods"));
  } finally {
    Formula.createEngine = create;
  }
  assert.equal(engines, 1, "one engine, the save's");
});

test("a backup after rows or columns move keeps each stored result with its formula: values and marks", async () => {
  // C2 and D2 are formulas the engine cannot work out (an intersection, an unknown function): they
  // show the file's results, 42 and 7, marked.
  const book = (type) => {
    const ws = XLSX.utils.aoa_to_sheet([["x", "y"], [1, 2, { t: "n", v: 42, f: "B3 B5" }, { t: "n", v: 7, f: "FOOBAR(A1)" }]]);
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, ws, "S");
    return new Uint8Array(XLSX.write(wb, { type: "array", bookType: type }));
  };
  const Formula = require(path.join(path.dirname(h.workbookFile), "formula.js"));
  const shown = (model) => {
    const e = h.workbook.engineOf(model);
    const out = [];
    model.sheets[0].cells.forEach((row, r) => row.forEach((raw, c) => {
      if (typeof raw === "string" && raw[0] === "=") out.push(`${r}:${c} ${raw} ${Formula.display(e.value(0, r, c))}${e.isStored(0, r, c) ? " stored" : ""}`);
    }));
    return out;
  };
  const moves = {
    "row inserted": { type: "structural", sheet: 0, op: "addRow", index: 0 },
    "column inserted": { type: "structural", sheet: 0, op: "addCol", index: 0 },
    "row deleted": { type: "structural", sheet: 0, op: "delRow", index: 0 },
  };
  for (const type of ["ods", "xlsx"]) {
    for (const [name, move] of Object.entries(moves)) {
      const s = await h.open(book(type), `moved.${type}`);
      await s.send(move);
      const live = shown(s.doc.model);
      assert.equal(live.filter((t) => t.endsWith(" stored")).length, 2, `${type} ${name}: ${live}`);
      assert.deepEqual(shown(readModel(h.workbook.backupBytes(s.doc.model), type)), live, `${type} ${name}`);
      s.close();
    }
  }
  // A backup whose stored results are not [formula, value] pairs is restored without them.
  const model = readModel(book("ods"), "ods");
  const parts = h.workbook.backupParts(h.workbook.backupBytes(model), "ods");
  parts.saved.sheets[0].fc = { "1:2": "B3 B5" };
  const restored = h.workbook.restoredBackup(readModel(book("ods"), "ods"), parts.saved);
  assert.deepEqual(restored.sheets[0].fc, readModel(book("ods"), "ods").sheets[0].fc);
});

test("a cut sheet stays cut through an .ods backup, and a backup written as a plain .ods still opens", () => {
  const model = readModel(otherBook("ods"), "ods");
  model.sheets[0].truncated = "Shows 1 row of 9.";
  const restored = readModel(h.workbook.backupBytes(model), "ods");
  assert.equal(restored.sheets[0].truncated, "Shows 1 row of 9.");
  // Before 0.5.6 an .ods backed up as a normal save, with no SEBKUP01 prefix.
  const plain = readModel(otherBook("ods"), "ods");
  plain.sheets[0].cells[0][0] = "5";
  const old = h.workbook.serializeModel(plain).bytes;
  assert.equal(h.workbook.backupParts(old, "ods"), undefined);
  assert.equal(readModel(old, "ods").sheets[0].cells[0][0], "5");
});

// ------------------------------------------------------------ Save As .csv/.tsv writes one sheet

test("xlsx Save As .csv of a two-sheet workbook asks first, then writes the sheet on screen", async () => {
  h.fake.warnings.length = 0;
  const s = await h.open(book({ second: true }), "a.xlsx");
  await s.send({ type: "activeSheet", sheet: 1 });
  const csv = Buffer.from(await s.saveAs("a.csv")).toString("utf8");
  assert.equal(csv, "Name,99\n");
  const asked = h.fake.warnings.filter((w) => w.modal);
  assert.equal(asked.length, 1, "one question before the save");
  assert.match(asked[0].message, /"Other"/);
  assert.match(asked[0].message, /"Data"/);
});

test("xlsx Save As .tsv of a two-sheet workbook writes the first sheet when it is the one on screen", async () => {
  const s = await h.open(book({ second: true }), "a.xlsx");
  const tsv = Buffer.from(await s.saveAs("a.tsv")).toString("utf8");
  assert.equal(tsv.split("\n")[0], "Name\tBold and plain\t  padded  \t\t");
  assert.doesNotMatch(tsv, /99/);
});

test("xlsx Save As .csv answered No writes nothing", async () => {
  const s = await h.open(book({ second: true }), "a.xlsx");
  h.fake.answers.push(undefined);
  await assert.rejects(s.saveAs("no.csv"), /cancelled/);
  assert.equal(fs.readdirSync(h.tmp).some((f) => f.endsWith("-no.csv")), false);
});

test("xlsx Save As .csv still asks about the other sheets after a row insert was accepted", async () => {
  h.fake.warnings.length = 0;
  const s = await h.open(book({ second: true }), "a.xlsx");
  await s.send({ type: "structural", sheet: 0, op: "addRow", index: 0 });
  await s.saveAs("a.csv");
  assert.equal(h.fake.warnings.filter((w) => w.modal).length, 2, "the insert, then the sheets");
});

test("xlsx Save As .csv of a one-sheet workbook does not ask", async () => {
  h.fake.warnings.length = 0;
  const s = await h.open(book(), "a.xlsx");
  await s.saveAs("a.csv");
  assert.equal(h.fake.warnings.filter((w) => w.modal).length, 0);
});

/** A .mat (Level 5) file of 2-D variables: [name, class, rows, cols, column-major doubles]. */
function matFile(vars) {
  const el = (type, payload) => {
    const out = Buffer.alloc(8 + payload.length + ((8 - (payload.length % 8)) % 8));
    out.writeUInt32LE(type, 0);
    out.writeUInt32LE(payload.length, 4);
    payload.copy(out, 8);
    return out;
  };
  const head = Buffer.alloc(128, 32);
  head.write("MATLAB 5.0 MAT-file, test");
  head.set([0, 1, 73, 77], 124);
  const parts = [head];
  for (const [name, cls, rows, cols, values] of vars) {
    const flags = Buffer.alloc(8);
    flags.writeUInt32LE(cls, 0);
    const dims = Buffer.alloc(8);
    dims.writeInt32LE(rows, 0);
    dims.writeInt32LE(cols, 4);
    const data = Buffer.alloc(values.length * 8);
    values.forEach((v, i) => data.writeDoubleLE(v, i * 8));
    parts.push(el(14, Buffer.concat([el(6, flags), el(5, dims), el(1, Buffer.from(name)), el(9, data)])));
  }
  return new Uint8Array(Buffer.concat(parts));
}

test(".mat Save As .csv with two variables asks first, then writes the variable on screen", async () => {
  h.fake.warnings.length = 0;
  const s = await h.open(matFile([["A", 6, 1, 2, [1, 2]], ["B", 6, 1, 2, [3, 4]]]), "v.mat");
  await s.send({ type: "activeSheet", sheet: 1 });
  const csv = Buffer.from(await s.saveAs("v.csv")).toString("utf8");
  assert.equal(csv, "3,4\n");
  const asked = h.fake.warnings.filter((w) => w.modal);
  assert.equal(asked.length, 1);
  assert.match(asked[0].message, /variable/);
  assert.match(asked[0].message, /"A"/);
});

test(".mat Save As .csv of a read-only variable is refused, not written as its note", async () => {
  // Class 1 is a cell array, which the grid shows read-only.
  const s = await h.open(matFile([["A", 6, 1, 2, [1, 2]], ["C", 1, 1, 1, [5]]]), "v.mat");
  await s.send({ type: "activeSheet", sheet: 1 });
  await assert.rejects(s.saveAs("ro.csv"), /"C"/);
  assert.equal(fs.readdirSync(h.tmp).some((f) => f.endsWith("-ro.csv")), false);
});

// ------------------------------------------------------------ what the rewrite warning says

test("the row-insert question says what a rewrite keeps and what it drops", async () => {
  h.fake.warnings.length = 0;
  const s = await h.open(book(), "a.xlsx");
  await s.send({ type: "structural", sheet: 0, op: "addRow", index: 0 });
  const [asked] = h.fake.warnings.filter((w) => w.modal);
  // Each was checked by rewriting a workbook that had it.
  for (const kept of [/values/, /dates/, /formulas/, /defined names/]) assert.match(asked.message, kept);
  const lost = [/number formats/, /column widths/, /merged cells/, /hidden .*sheets/, /autofilters/, /comments/, /hyperlinks/, /charts/, /macros/, /Array formulas/];
  for (const what of lost) assert.match(asked.message, what);
  assert.match(asked.message, /keeps only/);
  assert.doesNotMatch(asked.message, /drop its formatting, tables/);
});

test("Save As .ods does not say defined names are kept, since only .xlsx and .xlsm get them", async () => {
  h.fake.warnings.length = 0;
  const s = await h.open(book(), "a.xlsx");
  await s.saveAs("b.ods");
  const [asked] = h.fake.warnings.filter((w) => w.modal);
  assert.match(asked.message, /\.ods/);
  assert.match(asked.message, /defined names/);
  assert.doesNotMatch(asked.message, /keeps[^.]*defined names/);
});

// ------------------------------------------------------------ files that are always rebuilt

/** An .ods, .xls or .xlsb of one sheet with a formula. */
function otherBook(type) {
  const ws = XLSX.utils.aoa_to_sheet([[1, 2, { t: "n", v: 3, f: "A1+B1" }]]);
  const wb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb, ws, "S");
  return new Uint8Array(XLSX.write(wb, { type: "array", bookType: type }));
}

test("saving an .ods, .xls or .xlsb in place asks first, once, and says what the rebuild drops", async () => {
  for (const type of ["ods", "xls", "xlsb"]) {
    h.fake.warnings.length = 0;
    const s = await h.open(otherBook(type), `a.${type}`);
    await s.edit(0, 0, 0, "5");
    await s.save();
    await s.edit(0, 0, 0, "6");
    await s.save();
    const asked = h.fake.warnings.filter((w) => w.modal);
    assert.equal(asked.length, 1, type);
    assert.match(asked[0].message, new RegExp(`\\.${type}`), type);
    assert.match(asked[0].message, /keeps only/, type);
    if (type !== "ods") assert.match(asked[0].message, /Formulas are saved as their last values/, type);
  }
});

test("saving an .ods in place answered No leaves the file as it was", async () => {
  const bytes = otherBook("ods");
  const s = await h.open(bytes, "a.ods");
  await s.edit(0, 0, 0, "5");
  h.fake.answers.push(undefined);
  await assert.rejects(s.save(), /cancelled/);
  assert.ok(Buffer.from(fs.readFileSync(s.file)).equals(Buffer.from(bytes)));
});

test("Save As .xlsx from an .xls asks first; from a .csv it does not", async () => {
  h.fake.warnings.length = 0;
  const s = await h.open(otherBook("xls"), "a.xls");
  await s.saveAs("b.xlsx");
  assert.equal(h.fake.warnings.filter((w) => w.modal).length, 1);
  h.fake.warnings.length = 0;
  const c = await h.open(new TextEncoder().encode("a,b\n1,2\n"), "a.csv");
  await c.saveAs("c.xlsx");
  await c.saveAs("c.ods");
  const m = await h.open(matFile([["A", 6, 1, 2, [1, 2]]]), "v.mat");
  await m.saveAs("v.xls");
  assert.equal(h.fake.warnings.filter((w) => w.modal).length, 0);
});

test("a rebuilt workbook reads back as the grid it was saved from", async () => {
  const cases = [
    ["a.xlsx", [{ type: "structural", sheet: 0, op: "addRow", index: 0 }]],
    ["b.xlsb", []],
    ["b.xls", []],
    ["b.ods", []],
  ];
  for (const [name, ops] of cases) {
    const s = await h.open(book(), "a.xlsx");
    for (const op of ops) await s.send(op);
    const type = name.split(".")[1];
    const bytes = type === "xlsx" ? await s.save() : await s.saveAs(name);
    const grid = s.doc.model.sheets[0].cells.map((row) => row.slice());
    // In .ods the error value D4 is saved as its text, which is what the grid shows.
    const back = readModel(bytes, type).sheets[0].cells;
    // .xlsb and .xls hold formulas as their values.
    const want = type === "xlsb" || type === "xls" ? grid.map((row, r) => row.map((v, c) => (v.startsWith("=") && s.doc.model.sheets[0].fc?.[`${r}:${c}`] ? back[r][c] : v))) : grid;
    assert.deepEqual(back, want, name);
    if (type === "xlsb" || type === "xls") assert.deepEqual([back[4][1], back[4][2]], ["20", "2023-03-16"], `${name} formula values`);
  }
});

// ------------------------------------------------------------ formulas over error values

// A1 and B1 hold error values; C1:F1 are formulas over them, with Excel's own results.
const ERR_SHEET = `${DECL}<worksheet xmlns="${MAIN}"><sheetData><row r="1"><c r="A1" t="e"><v>#N/A</v></c><c r="B1" t="e"><v>#DIV/0!</v></c><c r="C1"><f>IFERROR(B1,0)</f><v>0</v></c><c r="D1" t="b"><f>ISNA(A1)</f><v>1</v></c><c r="E1" t="b"><f>ISERROR(B1)</f><v>1</v></c><c r="F1"><f>IFNA(A1,7)</f><v>7</v></c></row><row r="2"><c r="A2"><v>1</v></c></row></sheetData></worksheet>`;

test("formulas over error values: a rewrite after a row insert saves Excel's results", async () => {
  const { ws } = await rewritten([{ type: "structural", sheet: 0, op: "addRow", index: 1 }], book({ sheet: ERR_SHEET }));
  assert.deepEqual([ws.A1.t, ws.A1.v, ws.B1.t, ws.B1.v], ["e", 42, "e", 7]);
  assert.deepEqual([ws.C1.t, ws.C1.v], ["n", 0], "IFERROR(B1,0)");
  assert.deepEqual([ws.D1.t, ws.D1.v], ["b", true], "ISNA(A1)");
  assert.deepEqual([ws.E1.t, ws.E1.v], ["b", true], "ISERROR(B1)");
  assert.deepEqual([ws.F1.t, ws.F1.v], ["n", 7], "IFNA(A1,7)");
});

test("formulas over error values: a formula typed in a patched save reads the error, and an edited error cell is its text", async () => {
  const s = await h.open(book({ sheet: ERR_SHEET }), "a.xlsx");
  await s.edit(0, 1, 1, "=IFNA(A1,5)");
  await s.edit(0, 1, 2, "=ISERR(B1)");
  let ws = sheetOf(await s.save());
  assert.deepEqual([ws.B2.t, ws.B2.v], ["n", 5]);
  assert.deepEqual([ws.C2.t, ws.C2.v], ["b", true]);
  // B1 retyped: the formula reads the new text, not the error B1 was opened with.
  await s.edit(0, 0, 1, "3");
  await s.send({ type: "structural", sheet: 0, op: "addRow", index: 1 });
  ws = sheetOf(await s.save());
  assert.deepEqual([ws.C1.t, ws.C1.v], ["n", 3], "IFERROR(B1,0) over a retyped B1");
});

test("formulas over error values: Save As .csv writes Excel's results", async () => {
  const s = await h.open(book({ sheet: ERR_SHEET }), "a.xlsx");
  const csv = Buffer.from(await s.saveAs("a.csv")).toString("utf8");
  assert.equal(csv.split("\n")[0], "#N/A,#DIV/0!,0,TRUE,TRUE,7");
});

// ------------------------------------------------------------ formulas over dates

// In book(): D2 is 45000.99 shown as m/d/yyyy (a time the format hides), C3 45000.75 as m/d/yy h:mm, D3 0.75 as h:mm, C4 45000 as m/d/yyyy.
async function datesWithFormulas(bytes = book()) {
  const s = await h.open(bytes, "a.xlsx");
  await s.edit(0, 6, 0, "=C4+1");
  await s.edit(0, 6, 1, "=D2+1");
  await s.edit(0, 6, 2, "=C3*24");
  await s.edit(0, 6, 3, "=D3*24");
  await s.edit(0, 6, 4, "=YEAR(C4)*10000+MONTH(C4)*100+DAY(C4)");
  await s.edit(0, 6, 5, '=TEXT(C4,"yyyy-mm-dd")');
  await s.edit(0, 6, 6, "=C4-DATE(2023,3,14)");
  return s;
}

test("formulas over dates read the date's serial number: patched save, rewrite and Save As", async () => {
  const s = await datesWithFormulas();
  const want = [45001, 45001.99, 45000.75 * 24, 18, 20230315, "2023-03-15", 1];
  const row = (ws) => want.map((_, c) => ws[XLSX.utils.encode_cell({ r: 6, c })]?.v);
  const close = (got, label) => got.forEach((v, c) => (typeof want[c] === "number" ? assert.ok(Math.abs(v - want[c]) < 1e-6, `${label} col ${c}: ${v}`) : assert.equal(v, want[c], `${label} col ${c}`)));
  close(row(sheetOf(await s.save())), "patch");
  for (const type of ["xls", "xlsb", "ods"]) close(row(sheetOf(await s.saveAs(`b.${type}`))), type);
  await s.send({ type: "structural", sheet: 0, op: "addRow", index: 0 });
  const ws = sheetOf(await s.save());
  close(want.map((_, c) => ws[XLSX.utils.encode_cell({ r: 7, c })]?.v), "rewrite");
  const csv = Buffer.from(await s.saveAs("c.csv")).toString("utf8").split("\n")[7];
  assert.equal(csv, "45001,45001.99,1080018,18,20230315,2023-03-15,1");
});

test("formulas over dates in a 1904-based workbook count days from 1904", async () => {
  // 43538 in the 1904 date system is 2023-03-15.
  const s = await datesWithFormulas(book({ date1904: true, sheet: SHEET.replace("<v>45000</v>", "<v>43538</v>") }));
  const ws = sheetOf(await s.save());
  assert.deepEqual([ws.A7.v, ws.E7.v, ws.F7.v, ws.G7.v], [43539, 20230315, "2023-03-15", 1]);
});

test("a rebuild keeps the date format of a formula cell over a date", async () => {
  // A1 is a date; B1 =A1+1 and C1 =A1*1 are shown as dates (m/d/yyyy), D1 =A1+1 as a number.
  const sheet = `${DECL}<worksheet xmlns="${MAIN}"><sheetData><row r="1"><c r="A1" s="3"><v>45000</v></c><c r="B1" s="3"><f>A1+1</f><v>45001</v></c><c r="C1" s="3"><f>A1*1</f><v>45000</v></c><c r="D1"><f>A1+1</f><v>45001</v></c></row></sheetData></worksheet>`;
  const s = await h.open(book({ sheet }), "a.xlsx");
  // C1 retyped as a plain number: it is written from its text, as any edited value.
  await s.edit(0, 0, 2, "7");
  await s.send({ type: "structural", sheet: 0, op: "addRow", index: 0 });
  const check = (ws, label) => {
    assert.deepEqual([ws.B2.t, ws.B2.v], ["n", 45001], label);
    assert.ok(XLSX.SSF.is_date(ws.B2.z), `${label}: B2 keeps a date format, not ${ws.B2.z}`);
    assert.ok(!XLSX.SSF.is_date(ws.C2.z ?? "General"), `${label}: C2 was retyped as a number`);
    assert.ok(!XLSX.SSF.is_date(ws.D2.z ?? "General"), `${label}: D2 had no date format`);
  };
  check(sheetOf(await s.save()), "xlsx rewrite");
  for (const type of ["xls", "xlsb", "ods"]) check(sheetOf(await s.saveAs(`b.${type}`)), type);
});

test("a formula cell shown as a date is written to Save As .csv as a date, as the grid shows it", async () => {
  // B1 =A1 and C1 =A1+0.75 are formatted as dates; D1 =A1 is not, so it shows the serial, as Excel does.
  const sheet = `${DECL}<worksheet xmlns="${MAIN}"><sheetData><row r="1"><c r="A1" s="3"><v>45000</v></c><c r="B1" s="3"><f>A1</f><v>45000</v></c><c r="C1" s="1"><f>A1+0.75</f><v>45000.75</v></c><c r="D1"><f>A1</f><v>45000</v></c><c r="E1" s="3"><f>"x"</f><v>x</v></c></row></sheetData></worksheet>`;
  const s = await h.open(book({ sheet }), "a.xlsx");
  assert.equal(Buffer.from(await s.saveAs("a.csv")).toString("utf8").split("\n")[0], "2023-03-15,2023-03-15,2023-03-15 18:00,45000,x");
});

test("Save As .ods keeps a formula whose result is an error, with the error as its text", async () => {
  h.fake.warnings.length = 0;
  const s = await h.open(book({ second: true }), "a.xlsx");
  await s.send({ type: "structural", sheet: 0, op: "addRow", index: 0 });
  // D5 holds the kept #N/A after the insert. G1 reads it; H1 makes its own error; I1 reads another sheet.
  await s.edit(0, 0, 6, "=D5");
  await s.edit(0, 0, 7, "=1/0");
  await s.edit(0, 0, 8, "=Other!A1/0");
  const out = await s.saveAs("b.ods");
  const ws = sheetOf(out);
  assert.equal(ws.I1?.f, "Other!A1/0");
  assert.ok(ws.G1, "G1 is in the file");
  assert.ok(ws.H1, "H1 is in the file");
  assert.equal(ws.G1.f, "D5");
  assert.equal(ws.H1.f, "1/0");
  assert.equal(ws.G1.w ?? ws.G1.v, "#N/A");
  assert.equal(ws.H1.w ?? ws.H1.v, "#DIV/0!");
  // Reopened, the grid shows the errors again.
  const back = readModel(out, "ods").sheets[0].cells;
  assert.equal(back[0][6], "=D5");
  assert.equal(back[0][7], "=1/0");
  // The note names the formula cells apart from the error values, and says error tests read text when reopened.
  const notes = h.fake.warnings.filter((w) => !w.modal).map((w) => w.message);
  const note = notes.find((m) => /G1/.test(m));
  assert.ok(note, `a note names G1: ${notes.join(" | ")}`);
  assert.match(note, /formula/);
  assert.match(note, /Data!G1, Data!H1/);
  assert.match(note, /ISERROR|IFERROR/);
  assert.doesNotMatch(note, /error value\(s\) as text: [^.]*G1/, "G1 is not counted as an error value");
});

test("an .ods saved in place after an unrelated edit keeps its formulas that give errors", async () => {
  const ws0 = XLSX.utils.aoa_to_sheet([[0, { t: "n", v: 0, f: "1/A1" }, { t: "n", v: 0, f: "VLOOKUP(9,A1:A1,1,FALSE)" }, 5]]);
  const wb0 = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb0, ws0, "S");
  const s = await h.open(new Uint8Array(XLSX.write(wb0, { type: "array", bookType: "ods" })), "a.ods");
  await s.edit(0, 0, 3, "6");
  const ws = sheetOf(await s.save());
  assert.equal(ws.B1?.f, "1/A1");
  assert.equal(ws.C1?.f, "VLOOKUP(9,A1:A1,1,FALSE)");
  assert.equal(ws.D1.v, 6);
});

test("Save As .csv names cells whose text other programs may run: formula results and text starting with +, - or @", async () => {
  h.fake.warnings.length = 0;
  const ws = XLSX.utils.aoa_to_sheet([
    [
      { t: "s", v: "+A1" },
      { t: "s", v: "@SUM(1)" },
      { t: "s", v: "-A1" },
      { t: "n", v: -5 },
      { t: "s", v: "=1+1", f: '"=1+1"' },
      { t: "s", v: "-" },
      { t: "s", v: "+1.5e3" },
    ],
  ]);
  const wb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb, ws, "S");
  const s = await h.open(new Uint8Array(XLSX.write(wb, { type: "array", bookType: "xlsx" })), "a.xlsx");
  const csv = Buffer.from(await s.saveAs("a.csv")).toString("utf8");
  assert.equal(csv.split("\n")[0], "+A1,@SUM(1),-A1,-5,=1+1,-,+1.5e3");
  const notes = h.fake.warnings.filter((w) => !w.modal && /formula/.test(w.message));
  assert.equal(notes.length, 1);
  assert.match(notes[0].message, /A1, B1, C1, E1\b/);
  assert.doesNotMatch(notes[0].message, /D1|F1|G1/);
});

test("Save As .xlsx keeps a carriage return inside a cell", async () => {
  const s = await h.open(new TextEncoder().encode('"a\r\nb",c\n'), "a.csv");
  await s.edit(0, 0, 1, "x\ry");
  const out = await s.saveAs("b.xlsx");
  assert.equal(sheetOf(out).B1.v, "x\ry");
  // SheetJS's reader turns CR LF into LF, so the CR LF is checked in the XML, where Excel reads it.
  const xml = Object.entries(unzipSync(out))
    .filter(([k]) => /sharedStrings|sheet1\.xml/.test(k))
    .map(([, v]) => Buffer.from(v).toString("utf8"))
    .join("");
  assert.ok(xml.includes("a_x000D_\nb"), xml);
});

test("Save As a workbook from a .csv names the cells whose text is stored as a number or TRUE/FALSE that reads otherwise", async () => {
  for (const type of ["xlsx", "ods", "xls"]) {
    h.fake.warnings.length = 0;
    const s = await h.open(new TextEncoder().encode("007, 9,1e3,true,5,x,1.5,TRUE\n"), "a.csv");
    const ws = sheetOf(await s.saveAs(`b.${type}`));
    assert.deepEqual([ws.A1.v, ws.E1.v, ws.F1.v], [7, 5, "x"], type);
    const notes = h.fake.warnings.filter((w) => !w.modal && /007/.test(w.message));
    assert.equal(notes.length, 1, `${type}: ${h.fake.warnings.map((w) => w.message).join(" | ")}`);
    assert.match(notes[0].message, /A1 \("007" as 7\), B1 \(" 9" as 9\), C1 \("1e3" as 1000\), D1 \("true" as TRUE\)/, type);
    assert.doesNotMatch(notes[0].message, /E1|F1|G1|H1/, type);
  }
});

test("a true/false cell shows and saves to .csv as TRUE/FALSE, as a formula's true/false does", async () => {
  const ws = XLSX.utils.aoa_to_sheet([[true, false, { t: "b", v: false, f: "1>2" }]]);
  const wb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb, ws, "S");
  const s = await h.open(new Uint8Array(XLSX.write(wb, { type: "array", bookType: "xlsx" })), "a.xlsx");
  assert.deepEqual(s.doc.model.sheets[0].cells[0].slice(0, 2), ["TRUE", "FALSE"]);
  assert.equal(Buffer.from(await s.saveAs("a.csv")).toString(), "TRUE,FALSE,FALSE\n");
  // Saved again as a workbook, they are still true/false.
  await s.send({ type: "structural", sheet: 0, op: "addRow", index: 0 });
  const back = sheetOf(await s.save());
  assert.deepEqual([back.A2.t, back.A2.v, back.B2.t, back.B2.v], ["b", true, "b", false]);
});

test("Save As .ods keeps the fractions of a second an elapsed-seconds format shows", async () => {
  const value = 0.5 + 1.5 / 86400;
  const src = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(src, XLSX.utils.aoa_to_sheet([[{ t: "n", v: value, z: "[ss].0" }, { t: "n", v: value, z: "[h]:mm:ss.00" }]]), "S");
  const s = await h.open(new Uint8Array(XLSX.write(src, { type: "array", bookType: "xlsx" })), "a.xlsx");
  const grid = s.doc.model.sheets[0].cells[0];
  const out = await s.saveAs("b.ods");
  assert.deepEqual(readModel(out, "ods").sheets[0].cells[0], grid);
  const ws = sheetOf(out);
  assert.ok(Math.abs(ws.A1.v - value) < 1e-9);
});

test("a date format with conditions shows each value by the section its condition picks", async () => {
  const z = "[<1]h:mm;m/d/yyyy";
  const src = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(src, XLSX.utils.aoa_to_sheet([[{ t: "n", v: 0.25, z }, { t: "n", v: 45000, z }]]), "S");
  const s = await h.open(new Uint8Array(XLSX.write(src, { type: "array", bookType: "xlsx" })), "a.xlsx");
  assert.deepEqual(s.doc.model.sheets[0].cells[0], ["06:00", "2023-03-15"]);
  assert.equal(Buffer.from(await s.saveAs("a.csv")).toString(), "06:00,2023-03-15\n");
});

test("the .ods error note names a new error cell on a later save", async () => {
  const src = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(src, XLSX.utils.aoa_to_sheet([[1, 2]]), "S");
  const s = await h.open(new Uint8Array(XLSX.write(src, { type: "array", bookType: "ods" })), "a.ods");
  await s.edit(0, 1, 0, "=1/0");
  h.fake.warnings.length = 0;
  await s.save();
  assert.ok(h.fake.warnings.some((w) => !w.modal && /A2/.test(w.message)), "A2 named");
  await s.edit(0, 2, 1, "=NA()");
  h.fake.warnings.length = 0;
  await s.save();
  const notes = h.fake.warnings.filter((w) => !w.modal && /error/.test(w.message));
  assert.equal(notes.length, 1, "a note for B3");
  assert.match(notes[0].message, /B3/);
  assert.doesNotMatch(notes[0].message, /A2/);
});

test("the note about CSV text saved as numbers names a new cell on a later save to the same file", async () => {
  const s = await h.open(new TextEncoder().encode("007,x\n"), "a.csv");
  const target = s.doc.uri.constructor.file(path.join(h.tmp, `${Math.random().toString(36).slice(2)}-b.xlsx`));
  h.fake.warnings.length = 0;
  await s.provider.saveCustomDocumentAs(s.doc, target);
  assert.ok(h.fake.warnings.some((w) => /A1/.test(w.message) && /007/.test(w.message)));
  await s.edit(0, 0, 1, "1.50");
  h.fake.warnings.length = 0;
  await s.provider.saveCustomDocumentAs(s.doc, target);
  const notes = h.fake.warnings.filter((w) => /1\.50/.test(w.message));
  assert.equal(notes.length, 1);
  assert.match(notes[0].message, /B1/);
});

test("a date format with conditions shows the same text in the grid, in a .csv and in an .ods read back", async () => {
  const cases = [
    ["[>=45000]yyyy-mm-dd;\"early\"", [44000, 46000]],
    ["[=0]\"none\";yyyy-mm-dd", [0, 45000]],
    ["[<1]h:mm;m/d/yyyy", [0.25, 45000]],
  ];
  const rows = cases.map(([z, values]) => values.map((v) => ({ t: "n", v, z })));
  const src = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(src, XLSX.utils.aoa_to_sheet(rows), "S");
  const s = await h.open(new Uint8Array(XLSX.write(src, { type: "array", bookType: "xlsx" })), "a.xlsx");
  const grid = s.doc.model.sheets[0].cells;
  const csv = Buffer.from(await s.saveAs("a.csv")).toString().trimEnd().split("\n").map((l) => l.split(","));
  const ods = readModel(await s.saveAs("a.ods"), "ods").sheets[0].cells;
  cases.forEach(([z, values], r) =>
    values.forEach((v, c) => {
      assert.equal(csv[r][c], grid[r][c], `${z} ${v}: .csv`);
      assert.equal(ods[r][c], grid[r][c], `${z} ${v}: .ods`);
      assert.ok(/^\d{4}-\d\d-\d\d|^\d\d:\d\d/.test(grid[r][c]), `${z} ${v} shows ${grid[r][c]}, a date or time`);
    }),
  );
});

test("True and tRuE typed into a workbook are saved as the true/false the formulas computed with", async () => {
  const src = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(src, XLSX.utils.aoa_to_sheet([[1]]), "S");
  for (const rebuild of [false, true]) {
    const s = await h.open(new Uint8Array(XLSX.write(src, { type: "array", bookType: "xlsx" })), "a.xlsx");
    await s.edit(0, 0, 1, "True");
    await s.edit(0, 0, 2, "tRuE");
    await s.edit(0, 0, 3, "=AND(B1,C1)");
    if (rebuild) await s.send({ type: "structural", sheet: 0, op: "addRow", index: 5 });
    const ws = sheetOf(await s.save());
    assert.deepEqual([ws.B1.t, ws.B1.v, ws.C1.t, ws.C1.v], ["b", true, "b", true], `rebuild ${rebuild}`);
    assert.equal(ws.D1.v, true, `rebuild ${rebuild}`);
  }
});

test("Save As .csv says the true/false cells are written as TRUE and FALSE", async () => {
  const ws = XLSX.utils.aoa_to_sheet([[true, { t: "s", v: "TRUE" }, 1]]);
  const wb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb, ws, "S");
  const s = await h.open(new Uint8Array(XLSX.write(wb, { type: "array", bookType: "xlsx" })), "a.xlsx");
  h.fake.warnings.length = 0;
  assert.equal(Buffer.from(await s.saveAs("a.csv")).toString(), "TRUE,TRUE,1\n");
  const notes = h.fake.warnings.filter((w) => !w.modal && /TRUE and FALSE/.test(w.message));
  assert.equal(notes.length, 1, h.fake.warnings.map((w) => w.message).join(" | "));
  assert.match(notes[0].message, /A1/);
  assert.doesNotMatch(notes[0].message, /B1/);
});

// ---- text the SheetJS readers and writers change: CR in .xlsx, _xHHHH_, U+FEFF and controls in .ods

const xmlOf = (bytes, re) =>
  Object.entries(unzipSync(bytes))
    .filter(([k]) => re.test(k))
    .map(([, v]) => Buffer.from(v).toString("utf8"))
    .join("");

test("an .xlsx cell with CR LF reads with its CR, so a later rebuild keeps it", async () => {
  const s = await h.open(new TextEncoder().encode('"a\r\nb",x\n'), "a.csv");
  const xlsx = await s.saveAs("b.xlsx");
  const t = await h.open(xlsx, "b.xlsx");
  assert.equal(t.doc.model.sheets[0].cells[0][0], "a\r\nb");
  // A patch save of another cell keeps it, and so does a rebuild.
  await t.edit(0, 0, 1, "y");
  assert.match(xmlOf(await t.save(), /sheet1\.xml|sharedStrings/), /a(_x000D_|&#13;)\nb/);
  await t.send({ type: "structural", sheet: 0, op: "addRow", index: 0 });
  assert.match(xmlOf(await t.save(), /sheet1\.xml|sharedStrings/), /a_x000D_\nb/);
  // The same from a shared string.
  const wb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet([["p_x000D_\nq", "r&s"]]), "S");
  const sst = new Uint8Array(XLSX.write(wb, { type: "array", bookType: "xlsx", bookSST: true }));
  assert.match(xmlOf(sst, /sharedStrings/), /p_x000D_\nq/);
  const u = await h.open(sst, "c.xlsx");
  assert.deepEqual(u.doc.model.sheets[0].cells[0], ["p\r\nq", "r&s"]);
});

test("an .ods cell with _x0041_, U+FEFF or a no-break space at its ends reads and saves as it is", async () => {
  const values = ["_x0041_", "﻿x", " y ", "a_x000d_b"];
  const wb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet([values]), "S");
  const ods = new Uint8Array(XLSX.write(wb, { type: "array", bookType: "ods" }));
  const s = await h.open(ods, "a.ods");
  assert.deepEqual(s.doc.model.sheets[0].cells[0], values);
  await s.edit(0, 1, 0, "z");
  const out = await s.save();
  assert.deepEqual(readModel(out, "ods").sheets[0].cells[0], values);
  const xml = xmlOf(out, /content\.xml/);
  for (const v of values) assert.ok(xml.includes(v), `${JSON.stringify(v)} in content.xml`);
});

test("Save As .ods asks before a cell's CR or control character is lost, and names the cell", async () => {
  const s = await h.open(new TextEncoder().encode('"a\rb",ok,"c\u0001d"\n'), "a.csv");
  const out = path.join(h.tmp, `${Math.random().toString(36).slice(2)}-b.ods`);
  h.fake.warnings.length = 0;
  h.fake.answers.push(undefined);
  await assert.rejects(s.provider.saveCustomDocumentAs(s.doc, s.doc.uri.constructor.file(out)), /cancel/i);
  assert.equal(fs.existsSync(out), false, "nothing written on No");
  const asked = h.fake.warnings.filter((w) => w.modal);
  assert.equal(asked.length, 1);
  assert.match(asked[0].message, /A1, (CSV!)?C1/);
});

test("a rebuild says so when an .xlsx cell's carriage return could not be read", async () => {
  const sheet = `${DECL}<worksheet xmlns="${MAIN}"><sheetData><row r="1"><c r="1A" t="inlineStr"><is><t>a_x000D_\nb</t></is></c></row></sheetData></worksheet>`;
  const s = await h.open(book({ sheet }), "a.xlsx");
  h.fake.warnings.length = 0;
  await s.saveAs("b.xlsb");
  // The rebuild question, then one about the line breaks.
  const asked = h.fake.warnings.filter((w) => w.modal && /carriage return/.test(w.message));
  assert.equal(asked.length, 1, h.fake.warnings.map((w) => w.message).join(" | "));
});

test("the .ods text fix-up leaves sheet names and formats alone, and keeps _xHHHH_ in a formula's text", async () => {
  const ws = XLSX.utils.aoa_to_sheet([[{ t: "n", v: 1234.5, z: '#,##0.00 "kr"' }, { t: "s", v: "", f: 'CONCATENATE("a b","_x0041_")' }]]);
  const wb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb, ws, "My Sheet_x0041_");
  const model = readModel(new Uint8Array(XLSX.write(wb, { type: "array", bookType: "ods" })), "ods");
  assert.equal(model.sheets[0].name, "My Sheet_x0041_");
  assert.equal(model.sheets[0].cells[0][1], '=CONCATENATE("a b","_x0041_")');
});

test("two shared strings that differ only in a CR each read as they are", async () => {
  // Shared strings 0-n are the book's own; two more: one with CR LF, one with LF only, and a rich-text one with CR.
  const extra = [`<si><t xml:space="preserve">p_x000D_\nq</t></si>`, `<si><t xml:space="preserve">p\nq</t></si>`, `<si><r><t>r&#13;</t></r><r><t xml:space="preserve">\ns</t></r><rPh sb="0" eb="1"><t>x</t></rPh></si>`];
  const n = SST.length;
  const sheet = `${DECL}<worksheet xmlns="${MAIN}"><sheetData><row r="1"><c r="A1" t="s"><v>${n}</v></c><c r="B1" t="s"><v>${n + 1}</v></c><c r="C1" t="s"><v>${n + 2}</v></c></row></sheetData></worksheet>`;
  SST.push(...extra);
  try {
    const s = await h.open(book({ sheet }), "a.xlsx");
    assert.deepEqual(s.doc.model.sheets[0].cells[0], ["p\r\nq", "p\nq", "r\r\ns"]);
  } finally {
    SST.length = n;
  }
});

// ---- text that reads like Excel's _xHHHH_ escapes, through .ods and .xlsx

function escapeLikeStrings(count, seed0) {
  let seed = seed0;
  const rand = (n) => {
    seed = (seed + 0x6d2b79f5) | 0;
    let t = Math.imul(seed ^ (seed >>> 15), 1 | seed);
    t = (t + Math.imul(t ^ (t >>> 7), 61 | t)) ^ t;
    return ((t ^ (t >>> 14)) >>> 0) % n;
  };
  const bits = ["_", "x", "X", "0", "4", "1", "5", "F", "f", "A", "b", "d", "_x", "_X", "_x005F_", "_x005f_", "_x0041_", "_x000d_", "_X0041_", "00"];
  const out = ["_X0041_", "_x005F_x0041_", "_x005f_x0041_", "_x0041_x0042_", "__x0041__", "_x000d_", "_x005F_x005F_x0041_"];
  while (out.length < count) {
    let s = "";
    for (let i = 0, n = 1 + rand(8); i < n; i++) s += bits[rand(bits.length)];
    // Text that saves as a number ("01", "0x41") is a question of its own.
    if (!Number.isNaN(Number(s))) continue;
    out.push(s);
  }
  return out;
}

function escapeFuzz(targets, then, seed) {
  const wb = h.workbook;
  const values = escapeLikeStrings(600, seed);
  const rows = [];
  for (let i = 0; i < values.length; i += 6) rows.push(values.slice(i, i + 6));
  const csv = rows.map((r) => r.map((v) => `"${v}"`).join(",")).join("\n") + "\n";
  const model = readModel(new TextEncoder().encode(csv), "csv");
  assert.deepEqual(model.sheets[0].cells, rows);
  for (const target of targets) {
    const back = readModel(wb.serializeModel(wb.retarget(model, target)).bytes, target);
    back.sheets[0].cells.forEach((row, r) => row.forEach((v, c) => assert.equal(v, rows[r][c], `${target} ${JSON.stringify(rows[r][c])}`)));
    // And on from there.
    for (const next of then) {
      const again = readModel(wb.serializeModel(wb.retarget(back, next)).bytes, next);
      again.sheets[0].cells.forEach((row, r) => row.forEach((v, c) => assert.equal(v, rows[r][c], `${target} -> ${next} ${JSON.stringify(rows[r][c])}`)));
    }
  }
}

test("text like _x0041_, in any case and run together, reads back as written from an .ods", () => {
  escapeFuzz(["ods"], ["ods", "csv"], 777);
});

test("text like _x0041_, in any case and run together, reads back as written from an .xlsx", () => {
  escapeFuzz(["xlsx", "xlsb", "xls", "ods"], ["xlsx"], 778);
  // An .ods an earlier version wrote a CR into holds the text _x000d_, which stays that text in an .xlsx.
  const wb = h.workbook;
  const ods = readModel(wb.serializeModel(wb.retarget(readModel(new TextEncoder().encode('"a\rb"\n'), "csv"), "ods")).bytes, "ods");
  assert.equal(ods.sheets[0].cells[0][0], "a_x000d_b");
  assert.equal(readModel(wb.serializeModel(wb.retarget(ods, "xlsx")).bytes, "xlsx").sheets[0].cells[0][0], "a_x000d_b");
});

test("text like _x0041_ typed into an .xlsx and saved in place reads back as typed", async () => {
  const values = escapeLikeStrings(60, 4242);
  const src = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(src, XLSX.utils.aoa_to_sheet([[1]]), "S");
  const s = await h.open(new Uint8Array(XLSX.write(src, { type: "array", bookType: "xlsx" })), "a.xlsx");
  for (let i = 0; i < values.length; i++) await s.edit(0, i, 0, values[i]);
  const back = readModel(await s.save(), "xlsx");
  values.forEach((v, i) => assert.equal(back.sheets[0].cells[i][0], v, JSON.stringify(v)));
});

test("a CR in an .xlsx string inside CDATA or in a cell without a reference reads with its CR", async () => {
  const n = SST.length;
  SST.push(`<si><t xml:space="preserve"><![CDATA[g]]>_x000D_\nh</t></si>`, `<si><t><![CDATA[<c r="Z9">]]></t></si>`);
  try {
    const sheet = `${DECL}<worksheet xmlns="${MAIN}"><sheetData><!-- a note --><row r="1"><c r="A1" t="s"><v>${n}</v></c><c t="inlineStr"><is><t xml:space="preserve">i_x000D_\nj</t></is></c></row><row><c t="s"><v>${n + 1}</v></c><c t="s"><v>${n}</v></c></row></sheetData></worksheet>`;
    const s = await h.open(book({ sheet }), "a.xlsx");
    assert.deepEqual(s.doc.model.sheets[0].cells.slice(0, 2), [["g\r\nh", "i\r\nj"], ['<c r="Z9">', "g\r\nh"]]);
    await s.send({ type: "structural", sheet: 0, op: "addRow", index: 0 });
    h.fake.warnings.length = 0;
    const back = readModel(await s.save(), "xlsx");
    assert.deepEqual(back.sheets[0].cells.slice(1, 3), [["g\r\nh", "i\r\nj"], ['<c r="Z9">', "g\r\nh"]]);
  } finally {
    SST.length = n;
  }
});

test("a save that would drop a CR the reader could not place asks first, and No writes nothing", async () => {
  // A cell reference no reader understands: the cell's CR LF cannot be placed.
  const sheet = `${DECL}<worksheet xmlns="${MAIN}"><sheetData><row r="1"><c r="A1"><v>1</v></c><c r="1B" t="inlineStr"><is><t xml:space="preserve">k_x000D_\nl</t></is></c></row></sheetData></worksheet>`;
  const s = await h.open(book({ sheet }), "a.xlsx");
  const before = fs.readFileSync(s.file);
  await s.send({ type: "structural", sheet: 0, op: "addRow", index: 0 });
  h.fake.warnings.length = 0;
  h.fake.answers.push(undefined);
  await assert.rejects(s.provider.saveCustomDocument(s.doc), /cancel/i);
  assert.deepEqual(fs.readFileSync(s.file), before, "nothing written on No");
  const asked = h.fake.warnings.filter((w) => w.modal);
  assert.equal(asked.length, 1, h.fake.warnings.map((w) => w.message).join(" | "));
  assert.match(asked[0].message, /carriage return/);
});

test("a CR written as _X000D_, in capitals, reads as a CR in shared and inline strings", async () => {
  const n = SST.length;
  SST.push(`<si><t xml:space="preserve">g_X000D_\nh</t></si>`);
  try {
    const sheet = `${DECL}<worksheet xmlns="${MAIN}"><sheetData><row r="1"><c r="A1" t="s"><v>${n}</v></c><c r="B1" t="inlineStr"><is><t xml:space="preserve">i_X000d_\nj</t></is></c></row></sheetData></worksheet>`;
    const s = await h.open(book({ sheet }), "a.xlsx");
    assert.deepEqual(s.doc.model.sheets[0].cells[0], ["g\r\nh", "i\r\nj"]);
  } finally {
    SST.length = n;
  }
});

test("text like X&amp;x or 0000&#95; reads back as written from a rebuilt .xlsx, save after save", () => {
  const wb = h.workbook;
  const values = ["X&amp;x", "0000&#95;", "a&lt;b&gt;", "&#x41;", "_x0041_&amp;", "&amp;amp;", "&quot;q&apos;"];
  let model = readModel(new TextEncoder().encode(values.map((v) => `"${v}"`).join(",") + "\n"), "csv");
  for (const via of ["xlsx", "xls", "xlsx", "xlsb", "xlsx", "xlsx"]) {
    model = readModel(wb.serializeModel(wb.retarget(model, via)).bytes, via);
    assert.deepEqual(model.sheets[0].cells[0], values, `via ${via}`);
  }
});

test("a formula's text like _x0041_ reads back as written from an .xlsx, patched or rebuilt", async () => {
  const formulas = ['="_x0041_"', '="_X0041_"&"_x005F_x0042_"', '=LEN("_x0041_x0042_")'];
  const src = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(src, XLSX.utils.aoa_to_sheet([[1], [2], [3]]), "S");
  const s = await h.open(new Uint8Array(XLSX.write(src, { type: "array", bookType: "xlsx" })), "a.xlsx");
  for (let i = 0; i < formulas.length; i++) await s.edit(0, i, 1, formulas[i]);
  const patched = readModel(await s.save(), "xlsx");
  assert.deepEqual(patched.sheets[0].cells.map((r) => r[1]), formulas, "patched");
  await s.send({ type: "structural", sheet: 0, op: "addRow", index: 0 });
  const rebuilt = readModel(await s.save(), "xlsx");
  assert.deepEqual(rebuilt.sheets[0].cells.slice(1).map((r) => r[1]), formulas, "rebuilt");
});

test("a formula whose text decodes to a lone surrogate opens, and saves again patched and rebuilt", async () => {
  // Excel decodes _xD83D_ in a formula's string; the formula then holds half of a surrogate pair.
  const sheet = `${DECL}<worksheet xmlns="${MAIN}"><sheetData><row r="1"><c r="A1"><v>1</v></c><c r="B1" t="str"><f>"a_xD83D_b"</f><v>a</v></c></row><row r="2"><c r="A2"><v>2</v></c></row></sheetData></worksheet>`;
  const s = await h.open(book({ sheet }), "a.xlsx");
  const f = s.doc.model.sheets[0].cells[0][1];
  await s.edit(0, 1, 0, "3");
  const patched = readModel(await s.save(), "xlsx");
  assert.equal(patched.sheets[0].cells[0][1], f, "patched");
  await s.send({ type: "structural", sheet: 0, op: "addRow", index: 0 });
  const rebuilt = readModel(await s.save(), "xlsx");
  assert.equal(rebuilt.sheets[0].cells[1][1], f, "rebuilt");
});
