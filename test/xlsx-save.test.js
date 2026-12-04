"use strict";
// Workbook cells through the save paths: dates in every time zone, the
// rewrite a row or column insert falls back to, and Save As .csv. Saved
// files are read back with SheetJS directly (cell types and number formats,
// not grid text).
const test = require("node:test");
const assert = require("node:assert/strict");
const fs = require("fs");
const path = require("path");
const { execFileSync } = require("child_process");
const XLSX = require("xlsx");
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
];

// Styles: 1 = m/d/yy h:mm (22), 2 = text (49), 3 = m/d/yyyy (14), 4 = h:mm (20), 5 = [h]:mm:ss (46), 6 = h:mm:ss (21).
const SHEET = `${DECL}<worksheet xmlns="${MAIN}" xmlns:r="${RELS}"><dimension ref="A1:D6"/><sheetData>
<row r="1"><c r="A1" t="s"><v>0</v></c><c r="B1" t="s"><v>1</v></c><c r="C1" t="s"><v>2</v></c></row>
<row r="2"><c r="A2" t="s" s="2"><v>3</v></c><c r="B2" t="s" s="2"><v>4</v></c><c r="C2" t="s"><v>5</v></c><c r="D2" s="3"><v>45000.99</v></c></row>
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

// ------------------------------------------------------------ dates and the time zone

// Pacific/Apia skipped 2011-12-30 when it moved across the date line.
const ZONES = ["Pacific/Apia", "Pacific/Auckland", "Pacific/Kiritimati", "Asia/Kolkata", "UTC", "America/St_Johns", "America/Los_Angeles", "Etc/GMT+12"];

/** Parse `bytes` as `type` in a child process running in time zone `tz`; returns what `pick` (source text) returns for the model. */
function underZone(tz, bytes, type, pick) {
  const file = path.join(h.tmp, `tz-${Math.random().toString(36).slice(2)}.${type}`);
  fs.writeFileSync(file, bytes);
  const script = `
    const wb = require(${JSON.stringify(path.join(__dirname, "..", "dist", "workbook.js"))});
    const m = wb.parseModel(new Uint8Array(require("fs").readFileSync(${JSON.stringify(file)})), ${JSON.stringify(type)});
    process.stdout.write(JSON.stringify((${pick})(m)));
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
  assert.equal(h.workbook.parseModel(bytes, "xlsx").sheets[0].cells[3][2], "-5");
});

test("text in a date-formatted cell reads as its text", () => {
  const bytes = book({ sheet: SHEET.replace('<c r="C4" s="3"><v>45000</v></c>', '<c r="C4" s="3" t="s"><v>0</v></c>') });
  assert.equal(h.workbook.parseModel(bytes, "xlsx").sheets[0].cells[3][2], "Name");
});

test("xlsx Save As .csv keeps the time of a date-time", async () => {
  const s = await h.open(book(), "a.xlsx");
  const csv = Buffer.from(await s.saveAs("a.csv")).toString("utf8");
  assert.equal(csv.split("\n")[2], "TRUE,1e5,2023-03-15 18:00,18:00", `the date-time row was written as: ${csv.split("\n")[2]}`);
});
