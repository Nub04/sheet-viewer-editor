// More of the bounds on what a workbook file can make the reader send (0.5.6, review round 1):
// the weight of a formula cell against the cells, one build per sheet, the bounds wired to
// limits.ts, other workbook types, every bound named, the kept values in the grid's count,
// backups of a cut workbook, and Save As .csv from a cut workbook. Small bounds are passed in.
const test = require("node:test");
const assert = require("node:assert/strict");
const path = require("path");
const { zipSync, strToU8 } = require("fflate");
const { loadTs } = require("./helpers/bundle");

const repo = path.join(__dirname, "..");
const wb = require(path.join(repo, "dist", "workbook.js"));
const reader = require(path.join(repo, "dist", "workbookReadThread.js"));

const NS = 'xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"';
const NOTE = " Formulas that read cells not shown show results worked out from the cells shown, which may differ from the file's.";

/** An .xlsx of `sheets` (each [name, sheetData XML]) and `names` (definedName XML). */
function book(sheets, names = "") {
  const files = {
    "[Content_Types].xml": strToU8(
      '<?xml version="1.0" encoding="UTF-8"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>' +
        sheets
          .map(
            (_, i) =>
              `<Override PartName="/xl/worksheets/sheet${i + 1}.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>`,
          )
          .join("") +
        "</Types>",
    ),
    "_rels/.rels": strToU8(
      '<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>',
    ),
    "xl/_rels/workbook.xml.rels": strToU8(
      '<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
        sheets
          .map(
            (_, i) =>
              `<Relationship Id="rId${i + 1}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet${i + 1}.xml"/>`,
          )
          .join("") +
        "</Relationships>",
    ),
    "xl/workbook.xml": strToU8(
      `<?xml version="1.0" encoding="UTF-8"?><workbook ${NS}><sheets>${sheets.map(([name], i) => `<sheet name="${name}" sheetId="${i + 1}" r:id="rId${i + 1}"/>`).join("")}</sheets>` +
        (names ? `<definedNames>${names}</definedNames>` : "") +
        "</workbook>",
    ),
  };
  sheets.forEach(
    ([, data], i) =>
      (files[`xl/worksheets/sheet${i + 1}.xml`] = strToU8(`<?xml version="1.0" encoding="UTF-8"?><worksheet ${NS}><sheetData>${data}</sheetData></worksheet>`)),
  );
  return zipSync(files);
}

const text = (ref, t) => `<c r="${ref}" t="inlineStr"><is><t>${t}</t></is></c>`;
/** Rows 1 to `n`, each a number in A and the formula `formula(r)` in B. */
const formulaRows = (n, formula) =>
  Array.from(
    { length: n },
    (_, i) => `<row r="${i + 1}"><c r="A${i + 1}"><v>${i + 1}</v></c><c r="B${i + 1}"><f>${formula(i + 1)}</f><v>${2 * (i + 1)}</v></c></row>`,
  ).join("");

test("formula weight: each formula cell counts 12 cells against the workbook's cells, so formulas and short cells together stay within the cell bound", () => {
  const bytes = book([
    ["Calc", formulaRows(5, (r) => `A${r}*2`)],
    ["After", `<row r="1"><c r="A1"><v>1</v></c><c r="B1"><v>2</v></c><c r="C1"><v>3</v></c><c r="D1"><v>4</v></c><c r="E1"><v>5</v></c></row>`],
  ]);
  // A row of a number and a formula counts 2 + 11 = 13 cells: two rows fit in 30, the third passes.
  const model = reader.readWorkbook(bytes, "xlsx", { cells: 30 });
  const [calc, after] = model.sheets;
  assert.equal(calc.cells.length, 2);
  assert.equal(
    calc.truncated,
    "This sheet is too large to edit here: only the first 2 of 5 rows are shown, because its formulas pass what the grid holds for all the sheets of a workbook: at most 1,048,576 formulas, 100,000,000 characters of formula text, and 30 cells with each formula cell counted as 12. The workbook is read-only, so the rows not shown stay in the file.",
  );
  // 26 of the 30 are taken: the next sheet gets 4 cells, and says the formula cells counted as 12.
  assert.equal(after.cells.length, 1);
  assert.equal(after.cells[0].length, 4);
  assert.match(after.truncated, /counting each formula cell as 12\./);
  // Within the bound nothing is cut: five rows count 65, the next sheet 5.
  assert.deepEqual(
    reader.readWorkbook(bytes, "xlsx", { cells: 70 }).sheets.map((s) => s.truncated),
    [undefined, undefined],
  );
});

test("once the formulas are spent, each later sheet with a formula is built once, with no rows, not built whole and then again", () => {
  const filler = Array.from(
    { length: 200 },
    (_, i) => `<row r="${i + 2}">${Array.from({ length: 10 }, (_, c) => `<c r="${String.fromCharCode(65 + c)}${i + 2}"><v>${c}</v></c>`).join("")}</row>`,
  ).join("");
  const bytes = book(Array.from({ length: 30 }, (_, i) => [`S${i}`, `<row r="1"><c r="A1"><f>1+1</f><v>2</v></c></row>${filler}`]));
  const before = { ...reader.readCounts };
  const model = reader.readWorkbook(bytes, "xlsx", { formulas: 1 });
  assert.equal(reader.readCounts.grids - before.grids, 30, "one grid built for each sheet");
  // The first sheet shows all 201 rows (only its first row holds a formula); every later one shows none and builds none.
  assert.equal(model.sheets[0].cells.length, 201);
  assert.deepEqual(
    model.sheets.slice(1).map((s) => s.cells.length),
    Array(29).fill(0),
  );
  assert.equal(reader.readCounts.cells - before.cells, 201 * 10, "no cells built for the sheets not shown");
});

test("the formulas of a tall, sparse sheet are counted over the rows it holds, not over every row its range declares", () => {
  // Each later sheet: a formula in A1 and a value in the last row, 1,048,576 rows declared, two held.
  const later = `<row r="1"><c r="A1"><f>1+1</f><v>2</v></c></row><row r="1048576"><c r="A1048576"><v>1</v></c></row>`;
  const bytes = book([["First", `<row r="1"><c r="A1"><f>1+1</f><v>2</v></c></row>`], ...Array.from({ length: 20 }, (_, i) => [`L${i}`, later])]);
  const before = reader.readCounts.formulaRows;
  const model = reader.readWorkbook(bytes, "xlsx", { formulas: 1 });
  const walked = reader.readCounts.formulaRows - before;
  assert.equal(walked, 1 + 20 * 2, "each row held is visited once, and no other");
  assert.deepEqual(
    model.sheets.map((s) => s.cells.length),
    [1, ...Array(20).fill(0)],
  );
});

test("formulas cut where a tall sheet's empty rows pass the weighted cells: at the same row as a walk over every row", () => {
  // A formula in each of rows 1 to 10, three columns wide, then a value at row 100. The empty rows
  // after row 10 reach the cells left at a row the reader works out, as a walk over them would.
  const rows = Array.from({ length: 10 }, (_, i) => `<row r="${i + 1}"><c r="A${i + 1}"><v>1</v></c><c r="B${i + 1}"><f>A${i + 1}*2</f><v>2</v></c><c r="C${i + 1}"><v>3</v></c></row>`).join("");
  const bytes = book([["S", `${rows}<row r="100"><c r="A100"><v>9</v></c></row>`]]);
  // Each row is 3 cells, each formula 11 more: after 10 rows, 30 + 110 = 140 taken. With 200 cells,
  // the empty rows reach 200 at row index floor((200 - 110) / 3) = 30: rows 1 to 30 are shown.
  const model = reader.readWorkbook(bytes, "xlsx", { cells: 200 });
  assert.equal(model.sheets[0].cells.length, 30);
  assert.match(model.sheets[0].truncated, /only the first 30 of 100 rows are shown/);
});

test("a later sheet cut at its first row by the weighted cells says cells, not formulas", () => {
  const plain = Array.from({ length: 5 }, (_, r) => `<row r="${r + 1}">${Array.from({ length: 5 }, (_, c) => `<c r="${String.fromCharCode(65 + c)}${r + 1}"><v>${c}</v></c>`).join("")}</row>`).join("");
  const bytes = book([
    ["Plain", plain],
    ["Calc", `<row r="1"><c r="A1"><v>1</v></c><c r="B1"><f>A1*2</f><v>2</v></c></row>`],
  ]);
  const model = reader.readWorkbook(bytes, "xlsx", { cells: 30 });
  assert.deepEqual(model.sheets[1].cells, []);
  assert.match(model.sheets[1].truncated, /, and its first row does not fit in the cells the sheets before this one leave\./);
  assert.equal(
    wb.readOnlyReason(model),
    `This workbook is read-only: its sheet "Calc" is not shown, because its first row does not fit in the cells the sheets before it leave of what the grid holds, and a save would drop it.${NOTE}`,
  );
});

const fx = (ref, text) => `<c r="${ref}"><f>${text}</f><v>1</v></c>`;
const vx = (ref, v) => `<c r="${ref}"><v>${v}</v></c>`;
/** 20 rows of a number and the formula "A{r}*2" (4 or 5 characters). */
const twenty = formulaRows(20, (r) => `A${r}*2`);
/** What a read shows of each sheet: rows x width : formula results : cut or not. */
const shape = (m) => m.sheets.map((s) => `${s.cells.length}x${s.cells[0]?.length ?? 0}:${Object.keys(s.fc ?? {}).length}:${s.truncated ? "cut" : "-"}`).join(" ");

test("a row 0 (SheetJS's key -1) is not a row of the grid: its formulas neither lift nor take the formula bounds", () => {
  const row0 = (n, text) => `<row r="0">${Array.from({ length: n }, (_, c) => fx(`${String.fromCharCode(67 + c)}0`, text)).join("")}</row>`;
  // Formulas: 4 in row 0 under a bound of 3; the 20 rows below are cut at 3, as without row 0.
  const formulas = reader.readWorkbook(book([["S", row0(4, "1+1") + twenty]]), "xlsx", { formulas: 3 });
  assert.equal(formulas.sheets[0].cells.length, 3);
  assert.equal(formulas.xlsx.formulas[0].size, 3);
  assert.ok(wb.readOnlyReason(formulas));
  // Characters: 21 in row 0 under a bound of 20; cut at 5 rows, as without it.
  const chars = reader.readWorkbook(book([["S", row0(1, "1+1+1+1+1+1+1+1+1+1+1") + twenty]]), "xlsx", { formulaChars: 20 });
  assert.equal(chars.sheets[0].cells.length, 5);
  assert.ok(wb.readOnlyReason(chars));
  // Weighted cells: 10 formulas in row 0 under 100 cells; cut at 4 rows (row 0's cells still widen the grid, see gridSize).
  const cells = reader.readWorkbook(book([["S", row0(10, "1+1") + twenty]]), "xlsx", { cells: 100 });
  assert.equal(cells.sheets[0].cells.length, 4);
  assert.ok(cells.sheets[0].truncated);
  // And the other way: 5 rows of a formula and 2 in row 0 under a bound of 6 open whole.
  const whole = reader.readWorkbook(book([["S", `<row r="0">${fx("A0", "1+1")}${fx("B0", "1+1")}</row>` + formulaRows(5, (r) => `A${r}*2`)]]), "xlsx", { formulas: 6 });
  assert.equal(whole.sheets[0].cells.length, 5);
  assert.equal(whole.sheets[0].truncated, undefined);
  // A column key of -1 is not a column of the grid either: two formula cells written r="a2" (SheetJS
  // puts them at column key "-1") in row 2 of 12 do not take the formula bound, so 3 rows show, not 2.
  const twelve = formulaRows(12, (r) => `A${r}*2`).replace('<row r="2">', `<row r="2">${fx("a2", "1+1")}${fx("a2", "1+1")}`);
  const columnKey = reader.readWorkbook(book([["S", twelve]]), "xlsx", { formulas: 3 });
  assert.equal(columnKey.sheets[0].cells.length, 3);
  assert.equal(columnKey.xlsx.formulas[0].size, 3);
});

test("formulas below the rows the row bound leaves are not counted against the formula bound", () => {
  const ten = Array.from({ length: 10 }, (_, i) => `<row r="${i + 1}">${fx("A" + (i + 1), "1+1")}</row>`).join("");
  assert.equal(shape(reader.readWorkbook(book([["S", ten]]), "xlsx", { rows: 3, formulas: 5 })), "3x1:3:cut");
});

test("formulas in columns past the width the cells leave are not counted against the formula bound", () => {
  const m = reader.readWorkbook(
    book([
      ["One", `<row r="1">${vx("A1", 1)}${vx("B1", 2)}${vx("C1", 3)}</row>`],
      ["Two", `<row r="1">${vx("A1", 1)}${vx("B1", 1)}${vx("C1", 1)}${vx("D1", 1)}${fx("E1", "1+1")}${fx("F1", "1+1")}</row><row r="2">${vx("A2", 1)}</row>`],
    ]),
    "xlsx",
    { cells: 7, formulas: 1 },
  );
  // The second sheet shows its first 4 columns, which hold no formula: nothing is cut by formulas.
  assert.match(m.sheets[1].truncated, /only the first 1 rows and 4 columns of 2 by 6 are shown/);
  assert.doesNotMatch(m.sheets[1].truncated, /formula/);
  assert.equal(Object.keys(m.sheets[1].fc ?? {}).length, 0);
});

test("shared formulas in columns past the width the cells leave are not counted either", () => {
  // E1 holds a shared formula over E1:G1, with F1 and G1 its dependents; under 7 cells the second sheet shows A1:D1.
  const shared = `<c r="E1"><f t="shared" ref="E1:G1" si="0">A1+1</f><v>1</v></c><c r="F1"><f t="shared" si="0"/><v>1</v></c><c r="G1"><f t="shared" si="0"/><v>1</v></c>`;
  const m = reader.readWorkbook(
    book([
      ["One", `<row r="1">${vx("A1", 1)}${vx("B1", 2)}${vx("C1", 3)}</row>`],
      ["Two", `<row r="1">${vx("A1", 1)}${vx("B1", 1)}${vx("C1", 1)}${vx("D1", 1)}${shared}</row><row r="2">${vx("A2", 1)}</row>`],
    ]),
    "xlsx",
    { cells: 7 },
  );
  assert.equal(shape(m), "1x3:0:- 1x4:0:cut");
  assert.match(m.sheets[1].truncated, /only the first 1 rows and 4 columns of 2 by 7 are shown/);
  assert.doesNotMatch(m.sheets[1].truncated, /formula/);
});

test("shared formulas in rows 1 to 5 and plain ones in rows 6 to 10 are counted in row order", () => {
  const shared = Array.from({ length: 5 }, (_, i) => `<row r="${i + 1}">${vx("A" + (i + 1), i)}${i === 0 ? `<c r="B1"><f t="shared" ref="B1:B5" si="0">A1*2</f><v>0</v></c>` : `<c r="B${i + 1}"><f t="shared" si="0"/><v>0</v></c>`}</row>`).join("");
  const plain = Array.from({ length: 5 }, (_, i) => `<row r="${i + 6}">${vx("A" + (i + 6), i)}${fx("B" + (i + 6), `A${i + 6}*3`)}</row>`).join("");
  const m = reader.readWorkbook(book([["S", shared + plain]]), "xlsx", { formulas: 3 });
  assert.equal(m.sheets[0].cells.length, 3);
  assert.equal(m.xlsx.formulas[0].size, 3);
});

test("empty rows before a later formula row pass the weighted cells at the row they reach, not at that formula row", () => {
  const ten = Array.from({ length: 10 }, (_, i) => `<row r="${i + 1}">${vx("A" + (i + 1), 1)}${fx("B" + (i + 1), `A${i + 1}*2`)}${vx("C" + (i + 1), 3)}</row>`).join("");
  // 30 cells and 110 for the formulas by row 10; the empty rows reach 200 at row 30, before row 41.
  const m = reader.readWorkbook(book([["S", ten + `<row r="41">${fx("A41", "1+1")}</row><row r="100">${vx("A100", 1)}</row>`]]), "xlsx", { cells: 200 });
  assert.equal(m.sheets[0].cells.length, 30);
});

test("a later sheet cut at its first row by the characters of formula text says so", () => {
  const m = reader.readWorkbook(book([["One", `<row r="1">${fx("A1", "1+1+1+1")}</row>`], ["Two", `<row r="1">${fx("A1", "1+1+1")}</row>`]]), "xlsx", { formulaChars: 10 });
  assert.match(m.sheets[1].truncated, /, and its first row does not fit in the characters of formula text the sheets before this one leave\./);
  assert.match(wb.readOnlyReason(m), /its sheet "Two" is not shown, because its first row does not fit in the characters of formula text the sheets before it leave of what the grid holds/);
});

test("the read bounds are the numbers of limits.ts, each wired to its own constant", () => {
  const limits = loadTs("src/sheet/limits.ts");
  assert.deepEqual(
    { ...reader.READ_BOUNDS },
    {
      cells: limits.MAX_WORKBOOK_CELLS,
      rows: limits.MAX_WORKBOOK_ROWS,
      formulas: limits.MAX_WORKBOOK_FORMULAS,
      formulaChars: limits.MAX_FORMULA_CHARS,
      names: limits.MAX_DEFINED_NAMES,
      postChars: limits.MAX_POST_CHARS,
    },
  );
  assert.equal(limits.FORMULA_CELL_WEIGHT, 12);
});

test("formulas are cut the same way in an .ods, an .xls and an .xlsb", () => {
  const XLSX = require("xlsx");
  const ws = { "!ref": "A1:B5" };
  for (let r = 1; r <= 5; r++) {
    ws[`A${r}`] = { t: "n", v: r };
    ws[`B${r}`] = { t: "n", v: r * 2, f: `A${r}*2` };
  }
  const ods = new Uint8Array(XLSX.write({ SheetNames: ["S"], Sheets: { S: ws } }, { type: "buffer", bookType: "ods" }));
  const books = require("./helpers/hostile-books");
  for (const [type, bytes] of [
    ["ods", ods],
    ["xls", books.xlsShared(4)],
    ["xlsb", books.xlsbShared(4)],
  ]) {
    const model = reader.readWorkbook(bytes, type, { formulas: 3 });
    assert.equal(model.sheets[0].cells.length, 3, type);
    assert.match(model.sheets[0].truncated, /^This sheet is too large to edit here: only the first 3 of 5 rows are shown, because its formulas pass/, type);
    assert.equal(Object.keys(model.sheets[0].fc).length, 3, type);
  }
});

test("every bound passed is named: a cut sheet and cut names together", () => {
  const names = Array.from({ length: 4 }, (_, i) => `<definedName name="n${i}">Calc!$A$${i + 1}</definedName>`).join("");
  const model = reader.readWorkbook(book([["Calc", formulaRows(5, (r) => `A${r}*2`)]], names), "xlsx", { formulas: 3, names: 2 });
  assert.equal(
    wb.readOnlyReason(model),
    `This workbook is read-only: its sheet "Calc" is too large to edit here. Only part of it is shown, and a save would drop the rest. It also has 4 defined names, more than the 2 the editor keeps, and a save would drop the rest.${NOTE}`,
  );
});

test("the reader's count of the grid's message includes the kept values the editor sends with the cells (kv)", () => {
  // 200 text cells that read like numbers: the editor sends each also in kv, as row, column and null.
  const cells = Array.from({ length: 200 }, (_, i) => `<row r="${i + 1}">${text(`A${i + 1}`, "007")}</row>`).join("");
  const bytes = book([["S", cells]]);
  const model = reader.readWorkbook(bytes, "xlsx");
  const withoutKept = JSON.stringify({
    sheets: model.sheets.map((s) => ({
      name: s.name,
      cells: s.cells,
      editable: s.editable,
      fc: s.fc,
    })),
  }).length;
  const kv = wb.keptValues(model.sheets[0]).kv;
  assert.equal(kv.length, 600);
  // Over the bound only with kv counted.
  assert.deepEqual(
    wb.readerAnswer(
      {
        reply: reader.replyFor(bytes, "xlsx", 256, {
          postChars: withoutKept + 50,
        }),
      },
      256,
    ),
    { limit: "grid" },
  );
  assert.ok(
    wb.readerAnswer(
      {
        reply: reader.replyFor(bytes, "xlsx", 256, {
          postChars: withoutKept + JSON.stringify(kv).length + 50,
        }),
      },
      256,
    ).sent,
  );
});

/** `model` as the host holds it after a read, with its opened copy for a save. */
function opened(model) {
  if (model.xlsx) model.xlsx.snapshot = wb.snapshotOf(model.sheets);
  return model;
}

test("a backup records what was cut: restored under bounds that would not cut it, the workbook stays read-only with what the backup holds", () => {
  const bytes = book([["Data", formulaRows(5, (r) => `A${r}*2`)]]);
  const cut = opened(reader.readWorkbook(bytes, "xlsx", { formulas: 3 }));
  const parts = wb.backupParts(wb.backupBytes(cut), "xlsx");
  const restored = wb.restoredBackup(opened(reader.readWorkbook(parts.packageBytes, "xlsx")), parts.saved);
  assert.equal(restored.sheets[0].cells.length, 3);
  assert.equal(restored.sheets[0].truncated, cut.sheets[0].truncated);
  assert.match(wb.readOnlyReason(restored) ?? "(editable)", /^This workbook is read-only: its sheet "Data" is too large to edit here\./);
  assert.throws(() => wb.serializeModel(restored), {
    message: /^Sheet Editor cannot save this workbook: the sheet "Data" is larger than the grid holds/,
  });
});

/** Restores the backup of `model` onto a read of its package under `bounds`. */
function restoreUnder(model, bounds) {
  const parts = wb.backupParts(wb.backupBytes(model), "xlsx");
  return wb.restoredBackup(opened(reader.readWorkbook(parts.packageBytes, "xlsx", bounds)), parts.saved);
}
const REFUSED = { name: "BackupRefused", message: /^Sheet Editor cannot restore the unsaved changes to this workbook: they were made under other limits than this version's, which show 3 rows by 2 columns of the sheet "Data", and .+ The changes are still in VS Code's backup, and the version of Sheet Editor they were made with can open them\. This version cannot open the file with them; opening it here without them means discarding that backup, which loses the changes\.$/ };

test("a backup of a sheet whole (an older build) with an edit in a row a read that cuts it does not show: refused, not cut down", () => {
  const whole = opened(reader.readWorkbook(book([["Data", formulaRows(5, (r) => `A${r}*2`)]]), "xlsx"));
  whole.sheets[0].cells[0][0] = "shown edit";
  whole.sheets[0].cells[4][0] = "edit not shown";
  assert.throws(() => restoreUnder(whole, { formulas: 3 }), { ...REFUSED, message: /and it holds rows or columns this version does not show, which would be dropped\./ });
  assert.throws(() => restoreUnder(whole, { formulas: 3 }), REFUSED);
});

test("a backup of a sheet whole with a column inserted, or a row inserted at the top: refused, so no column or row of the file is lost", () => {
  const col = opened(reader.readWorkbook(book([["Data", formulaRows(5, (r) => `A${r}*2`)]]), "xlsx"));
  for (const row of col.sheets[0].cells) row.splice(0, 0, "");
  col.sheets[0].moves = [{ axis: "col", at: 0, insert: true }];
  col.sheets[0].shifts = 1;
  assert.throws(() => restoreUnder(col, { formulas: 3 }), { name: "BackupRefused" });
  const top = opened(reader.readWorkbook(book([["Data", formulaRows(5, (r) => `A${r}*2`)]]), "xlsx"));
  top.sheets[0].cells.splice(0, 0, ["top", ""]);
  top.sheets[0].moves = [{ axis: "row", at: 0, insert: true }];
  top.sheets[0].shifts = 1;
  assert.throws(() => restoreUnder(top, { formulas: 3 }), { name: "BackupRefused" });
});

test("a backup of a sheet whole whose rows were deleted down to what a read that cuts it shows: refused, as its rows are not the file's first rows", () => {
  const m = opened(reader.readWorkbook(book([["Data", formulaRows(5, (r) => `A${r}*2`)]]), "xlsx"));
  m.sheets[0].cells.splice(0, 2);
  m.sheets[0].moves = [
    { axis: "row", at: 0, insert: false },
    { axis: "row", at: 0, insert: false },
  ];
  m.sheets[0].shifts = 2;
  assert.throws(() => restoreUnder(m, { formulas: 3 }), { ...REFUSED, message: /and rows or columns were inserted, moved or deleted in it, which this version cannot keep on a sheet it shows only in part\./ });
});

test("a backup that recorded a cut of 3 rows, restored where the read cuts more (2 rows): refused, not shown under a notice of 2 rows", () => {
  const cut = opened(reader.readWorkbook(book([["Data", formulaRows(5, (r) => `A${r}*2`)]]), "xlsx", { formulas: 3 }));
  assert.equal(cut.sheets[0].cells.length, 3);
  assert.throws(() => restoreUnder(cut, { formulas: 2 }), { name: "BackupRefused", message: /which show 2 rows by 2 columns of the sheet "Data", and it holds rows or columns this version does not show/ });
});

test("a backup that recorded a cut of 3 rows, restored where the read cuts fewer (4 rows): its 3 rows under its own notice, with no formula result or kept cell of the read's 4th row", () => {
  // Row 4 holds a text cell the read keeps (see KeptCells) and a formula with its cached result.
  const rows = formulaRows(5, (r) => `A${r}*2`).replace('<c r="A4"><v>4</v></c>', '<c r="A4" t="inlineStr"><is><t>007</t></is></c>');
  const bytes = book([["Data", rows]]);
  const cut = opened(reader.readWorkbook(bytes, "xlsx", { formulas: 3 }));
  const more = opened(reader.readWorkbook(bytes, "xlsx", { formulas: 4 }));
  assert.ok(more.sheets[0].kept, "the read under the higher bound keeps the text in row 4");
  assert.ok(Object.keys(more.sheets[0].fc).some((k) => k.startsWith("3:")), "and has the formula result of row 4");
  const restored = restoreUnder(cut, { formulas: 4 });
  assert.equal(restored.sheets[0].cells.length, 3);
  assert.equal(restored.sheets[0].truncated, cut.sheets[0].truncated);
  assert.equal(restored.sheets[0].kept, undefined);
  assert.deepEqual(Object.keys(restored.sheets[0].fc).sort(), ["0:1", "1:1", "2:1"]);
});

test("a backup that fits in what a read that cuts the sheet shows, with nothing moved, restores as it is", () => {
  const cut = opened(reader.readWorkbook(book([["Data", formulaRows(5, (r) => `A${r}*2`)]]), "xlsx", { formulas: 3 }));
  const restored = restoreUnder(cut, { formulas: 3 });
  assert.deepEqual(restored.sheets[0].cells, cut.sheets[0].cells);
  assert.equal(restored.sheets[0].truncated, cut.sheets[0].truncated);
});

/** Two sheets; under 6 cells the read shows the second as its first row's first 3 columns, under 19 as all 5. */
const narrowing = () => {
  const row1 = `<c r="A1"><v>0</v></c><c r="B1"><v>1</v></c><c r="C1"><v>2</v></c><c r="D1"><f>A1+1</f><v>1</v></c><c r="E1" t="inlineStr"><is><t>007</t></is></c>`;
  return book([
    ["One", `<row r="1"><c r="A1"><v>1</v></c><c r="B1"><v>2</v></c><c r="C1"><v>3</v></c></row>`],
    ["Two", `<row r="1">${row1}</row><row r="2"><c r="A2"><v>9</v></c></row><row r="3"><c r="A3"><v>9</v></c></row>`],
  ]);
};

test("a backup that recorded a cut narrowing the sheet, restored where the read shows the same rows wider: its own notice, and nothing of the read outside its grid", () => {
  const bytes = narrowing();
  const narrow = opened(reader.readWorkbook(bytes, "xlsx", { cells: 6 }));
  const wide = opened(reader.readWorkbook(bytes, "xlsx", { cells: 19 }));
  // The same one row: 3 columns under 6 cells, 5 under 19, with a formula result at 0:3 and a kept text at E1.
  assert.deepEqual(narrow.sheets[1].cells, [["0", "1", "2"]]);
  assert.deepEqual(wide.sheets[1].cells, [["0", "1", "2", "=A1+1", "007"]]);
  assert.deepEqual(Object.keys(wide.sheets[1].fc), ["0:3"]);
  assert.ok(wide.sheets[1].kept);
  const restored = restoreUnder(narrow, { cells: 19 }).sheets[1];
  assert.deepEqual(restored.cells, [["0", "1", "2"]]);
  assert.equal(restored.truncated, narrow.sheets[1].truncated);
  assert.match(restored.truncated, /only the first 1 rows and 3 columns of 3 by 5 are shown/);
  assert.deepEqual(Object.keys(restored.fc ?? {}), []);
  assert.equal(restored.kept, undefined);
});

test("a backup with columns the read does not show is refused, and so are one that counts shifts with no moves logged and one with a recorded cut and a column deleted", () => {
  const whole = opened(reader.readWorkbook(book([["Data", formulaRows(5, (r) => `A${r}*2`)]]), "xlsx"));
  // One column more than the read shows, in rows it shows.
  const wider = opened(reader.readWorkbook(book([["Data", formulaRows(5, (r) => `A${r}*2`)]]), "xlsx", { formulas: 3 }));
  for (const row of wider.sheets[0].cells) row.push("");
  assert.throws(() => restoreUnder(wider, { formulas: 3 }), { ...REFUSED, message: /and it holds rows or columns this version does not show, which would be dropped\./ });
  // Shifts counted, no moves logged, rows cut down to what the read shows.
  whole.sheets[0].cells.length = 3;
  whole.sheets[0].shifts = 2;
  assert.throws(() => restoreUnder(whole, { formulas: 3 }), { ...REFUSED, message: /and rows or columns were inserted, moved or deleted in it, which this version cannot keep on a sheet it shows only in part\./ });
  // A backup that recorded a cut, with its last column deleted (a move logged, 1 shift), restored
  // under the same bounds: refused too, though it fits in the grid the read shows. The read shows 1 row.
  const cut = opened(reader.readWorkbook(narrowing(), "xlsx", { cells: 6 }));
  const two = cut.sheets[1];
  assert.deepEqual(two.cells, [["0", "1", "2"]]);
  assert.ok(two.truncated);
  for (const row of two.cells) row.pop();
  two.moves = [{ axis: "col", at: 2, insert: false }];
  two.shifts = 1;
  assert.throws(() => restoreUnder(cut, { cells: 6 }), {
    name: "BackupRefused",
    message: /^Sheet Editor cannot restore the unsaved changes to this workbook: they were made under other limits than this version's, which show 1 row by 3 columns of the sheet "Two", and rows or columns were inserted, moved or deleted in it, which this version cannot keep on a sheet it shows only in part\. /,
  });
});

test("a refused backup names a sheet the read does not show as not shown, and says the file cannot be opened here with the changes", () => {
  const m = opened(reader.readWorkbook(book([["Data", formulaRows(5, (r) => `A${r}*2`)]]), "xlsx"));
  m.sheets[0].cells[4][0] = "edited";
  assert.throws(() => restoreUnder(m, { formulas: 0 }), {
    name: "BackupRefused",
    message: /^Sheet Editor cannot restore the unsaved changes to this workbook: they were made under other limits than this version's, which do not show the sheet "Data", and .+ This version cannot open the file with them; opening it here without them means discarding that backup, which loses the changes\.$/,
  });
});

test("a backup whose names pass the names bound keeps the first 100,000 of them and records how many it had", () => {
  const model = opened(reader.readWorkbook(book([["S", `<row r="1"><c r="A1"><v>1</v></c></row>`]]), "xlsx"));
  const parts = wb.backupParts(wb.backupBytes(model), "xlsx");
  const saved = { ...parts.saved, names: Array.from({ length: 100_001 }, (_, i) => ({ Name: `n${i}`, Ref: "S!$A$1" })) };
  const restored = wb.restoredBackup(opened(reader.readWorkbook(parts.packageBytes, "xlsx")), saved);
  assert.equal(restored.names.length, 100_000);
  assert.equal(restored.names[99_999].Name, "n99999");
  assert.equal(restored.namesCut, 100_001);
  assert.match(wb.readOnlyReason(restored) ?? "(editable)", /it has 100,001 defined names, more than the 100,000 the editor keeps/);
});

test("a backup records cut names: restored onto a read that keeps them all, the workbook stays read-only and keeps the backup's names", () => {
  const names = Array.from({ length: 4 }, (_, i) => `<definedName name="n${i}">S!$A$${i + 1}</definedName>`).join("");
  const bytes = book([["S", `<row r="1"><c r="A1"><v>1</v></c></row>`]], names);
  const cut = opened(reader.readWorkbook(bytes, "xlsx", { names: 2 }));
  const parts = wb.backupParts(wb.backupBytes(cut), "xlsx");
  const restored = wb.restoredBackup(opened(reader.readWorkbook(parts.packageBytes, "xlsx")), parts.saved);
  assert.deepEqual(
    restored.names.map((n) => n.Name),
    ["n0", "n1"],
  );
  assert.equal(restored.namesCut, 4);
  assert.match(wb.readOnlyReason(restored) ?? "(editable)", /it has 4 defined names, more than the 2 the editor keeps/);
});

test("Save As .csv of a sheet shown whole, in a workbook with a cut sheet, writes the results the file stores, not ones worked out from the rows shown", () => {
  const data = Array.from({ length: 5 }, (_, i) => `<row r="${i + 1}"><c r="A${i + 1}"><v>${i + 1}</v></c></row>`).join("");
  const sum = (v) => `<row r="1"><c r="A1"><f>SUM(Data!A1:A5)</f>${v}</c></row>`;
  // The rows bound cuts Data (the second sheet) to its first 3 rows.
  const model = reader.readWorkbook(
    book([
      ["Sum", sum("<v>15</v>")],
      ["Data", data],
    ]),
    "xlsx",
    { rows: 4 },
  );
  assert.equal(model.sheets[1].cells.length, 3);
  const csv = Buffer.from(wb.serializeModel(wb.retarget(model, "csv", 0)).bytes).toString("utf8");
  assert.equal(csv.trim(), "15");
  // A formula with no stored result (here one changed from the file's, as an undo of an earlier
  // edit can leave it; the reader keeps no formula the file stores no value for) cannot be
  // written truthfully: refused.
  const unstored = reader.readWorkbook(
    book([
      ["Sum", sum("<v>15</v>")],
      ["Data", data],
    ]),
    "xlsx",
    { rows: 4 },
  );
  unstored.sheets[0].cells[0][0] = "=SUM(Data!A1:A3)";
  assert.throws(() => wb.serializeModel(wb.retarget(unstored, "csv", 0)), {
    message:
      'Sheet Editor cannot save the sheet "Sum" as .csv: another sheet of this workbook is too large and only part of it is shown, so formulas cannot be worked out here, and the file stores no result for the formula in A1.',
  });
  // The grid says the results it shows may differ from the file's.
  assert.ok(wb.readOnlyReason(model).endsWith(NOTE));
});

test("a sheet whose first row alone passes the formulas bound says so, even when a sheet without formulas comes before it", () => {
  const bytes = book([
    ["Plain", `<row r="1"><c r="A1"><v>1</v></c></row>`],
    ["Calc", formulaRows(5, (r) => `A${r}*2`)],
  ]);
  const model = reader.readWorkbook(bytes, "xlsx", { formulas: 0 });
  assert.equal(model.sheets[1].cells.length, 0);
  assert.match(model.sheets[1].truncated, /^This sheet is not shown: the formulas of its first row alone pass what the grid holds/);
  assert.equal(
    wb.readOnlyReason(model),
    `This workbook is read-only: its sheet "Calc" is not shown, because its first row alone passes what the grid holds, and a save would drop it.${NOTE}`,
  );
});

test("in the editor, at the real bounds: a workbook with a cut sheet and more names than the editor keeps says both when it opens", async () => {
  const sheetEditor = require("./helpers/sheet-provider.js");
  sheetEditor.resetFake();
  const names = Array.from({ length: 100001 }, (_, i) => `<definedName name="n${i}">A!$A$${(i % 1000) + 1}</definedName>`).join("");
  // Two sheets of 1,048,576 rows take the 2,097,152 rows the grid holds: the third is cut.
  const last = `<row r="1048576"><c r="A1048576"><v>1</v></c></row>`;
  const s = await sheetEditor.open(
    book(
      [
        ["A", last],
        ["B", last],
        ["C", `<row r="1"><c r="A1"><v>1</v></c></row>`],
      ],
      names,
    ),
    "both.xlsx",
  );
  // The helper's file name has a prefix: the message is read after it.
  const warnings = sheetEditor.fake.warnings.map((w) => w.message.replace(/^"[^"]*"/, '"both.xlsx"'));
  assert.equal(warnings.length, 2, warnings.join("\n"));
  assert.match(warnings[0], /^"both\.xlsx", sheet "C": This sheet is not shown/);
  assert.equal(warnings[1], '"both.xlsx": It has 100,001 defined names, more than the 100,000 the editor keeps, so a save would drop the rest as well.');
  await s.send({ type: "ready" });
  const init = s.posts.filter((m) => m.type === "init").pop();
  assert.match(
    init.readOnly,
    /^This workbook is read-only: its sheet "C" is not shown, .* It also has 100,001 defined names, more than the 100,000 the editor keeps, and a save would drop the rest\./,
  );
  s.close();
});

test("in the editor, at the real bounds: a backup refused on restore says why in an error message, and the open fails so VS Code keeps the backup", async () => {
  const sheetEditor = require("./helpers/sheet-provider.js");
  sheetEditor.resetFake();
  const fs = require("fs");
  const last = `<row r="1048576"><c r="A1048576"><v>1</v></c></row>`;
  const bytes = book([
    ["A", last],
    ["B", last],
    ["C", `<row r="1"><c r="A1"><v>1</v></c></row>`],
  ]);
  // A backup made under other limits, with an edit in sheet C, which the real read does not show.
  const model = opened(reader.readWorkbook(bytes, "xlsx", { rows: 3 }));
  for (const sheet of model.sheets) {
    sheet.truncated = undefined;
    sheet.cells = [[""]];
  }
  model.sheets[2].cells = [["edited"]];
  const backup = path.join(sheetEditor.tmp, "refused.backup");
  fs.writeFileSync(backup, wb.backupBytes(model));
  await assert.rejects(sheetEditor.open(bytes, "refused.xlsx", { backupId: "file://" + backup }), { name: "BackupRefused" });
  assert.equal(sheetEditor.fake.errors.length, 1, sheetEditor.fake.errors.join("\n"));
  assert.match(
    sheetEditor.fake.errors[0],
    /^"[^"]*refused\.xlsx": Sheet Editor cannot restore the unsaved changes to this workbook: they were made under other limits than this version's, which do not show the sheet "C", and it holds rows or columns this version does not show, which would be dropped\./,
  );
  sheetEditor.resetFake();
});

test("kept values (kv): in row-major order, whatever order the kept lists hold, and where a row move put them", () => {
  const err = (ref, e) => `<c r="${ref}" t="e"><v>${e}</v></c>`;
  const rows = `<row r="1">${text("A1", "007")}${err("B1", "#N/A")}${text("C1", "x")}</row><row r="2">${err("A2", "#DIV/0!")}${text("B2", "1.5")}</row><row r="3">${text("C3", "TRUE")}</row>`;
  const read = () => reader.readWorkbook(book([["S", rows]]), "xlsx").sheets[0];
  const want = (dr) => ({
    kv: [0 + dr, 0, NaN, 0 + dr, 1, 42, 1 + dr, 0, 7, 1 + dr, 1, NaN, 2 + dr, 2, NaN],
    texts: ["007", "#N/A", "#DIV/0!", "1.5", "TRUE"],
  });
  assert.deepEqual(wb.keptValues(read()), want(0));
  // Lists not in order (a reader would not send them so; the host sorts them).
  const shuffled = read();
  shuffled.kept.textAt = shuffled.kept.textAt.slice().reverse();
  shuffled.kept.text = shuffled.kept.text.slice().reverse();
  assert.deepEqual(wb.keptValues(shuffled), want(0));
  // A row inserted above: every kept cell one row down.
  const moved = read();
  moved.cells.unshift(["", "", ""]);
  moved.moves = [{ axis: "row", at: 0, insert: true }];
  moved.shifts = 1;
  assert.deepEqual(wb.keptValues(moved), want(1));
  // An edited cell is no longer kept.
  const edited = read();
  edited.cells[0][1] = "changed";
  assert.deepEqual(wb.keptValues(edited).texts, ["007", "#DIV/0!", "1.5", "TRUE"]);
});
