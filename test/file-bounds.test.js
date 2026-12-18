// The bounds on what a workbook file can make the reader send to the extension host (0.5.6):
// rows for all the sheets, formulas and their text, defined names, and the size of the grid's
// message, each counted in the reader. A file past a bound opens cut and read-only, and says
// which bound it passed; past the grid's message bound it is refused before anything is sent.
// The bounds are passed in small here, so the files stay small; limits.ts holds the real ones.
const test = require("node:test");
const assert = require("node:assert/strict");
const fs = require("fs");
const path = require("path");
const { zipSync, strToU8 } = require("fflate");
const { loadTs } = require("./helpers/bundle");

const repo = path.join(__dirname, "..");
const wb = require(path.join(repo, "dist", "workbook.js"));
const reader = require(path.join(repo, "dist", "workbookReadThread.js"));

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

const NOTE = " Formulas that read cells not shown show results worked out from the cells shown, which may differ from the file's.";
const text = (ref, t) => `<c r="${ref}" t="inlineStr"><is><t>${t}</t></is></c>`;
/** Rows 1 to `n`, each a number in A and the formula `formula(r)` in B. */
const formulaRows = (n, formula) => Array.from({ length: n }, (_, i) => `<row r="${i + 1}"><c r="A${i + 1}"><v>${i + 1}</v></c><c r="B${i + 1}"><f>${formula(i + 1)}</f><v>0</v></c></row>`).join("");

test("rows: all the sheets of a workbook show at most the row bound together; the sheet that passes it shows its first rows, the ones after none, and the workbook is read-only", () => {
  const bytes = book([
    ["First", `<row r="8">${text("A8", "eight")}</row>`],
    ["Second", `<row r="1">${text("A1", "one")}</row><row r="5">${text("A5", "five")}</row>`],
    ["Third", `<row r="1">${text("A1", "one")}</row>`],
  ]);
  const model = reader.readWorkbook(bytes, "xlsx", { rows: 10 });
  const [first, second, third] = model.sheets;
  assert.equal(first.cells.length, 8);
  assert.equal(first.truncated, undefined);
  assert.equal(second.cells.length, 2);
  assert.deepEqual(second.cells, [["one"], [""]]);
  assert.equal(
    second.truncated,
    "This sheet is too large to edit here: only the first 2 of 5 rows are shown, because the grid holds at most 10 rows for all the sheets of a workbook, and the sheets before this one take 8. The workbook is read-only, so the rows not shown stay in the file.",
  );
  assert.deepEqual(third.cells, []);
  assert.equal(
    third.truncated,
    "This sheet is not shown: it holds 1 row, and the grid holds at most 10 rows for all the sheets of a workbook, which the sheets before this one take. The workbook is read-only, so this sheet stays in the file as it is.",
  );
  assert.match(wb.readOnlyReason(model), /^This workbook is read-only: its sheet "Second" is too large to edit here\./);
  assert.throws(() => wb.serializeModel(model), { message: /^Sheet Editor cannot save this workbook: the sheet "Second" is larger than the grid holds/ });
  // The first cut sheet shows nothing: the reason names rows, not cells.
  const none = reader.readWorkbook(bytes, "xlsx", { rows: 8 });
  assert.equal(
    wb.readOnlyReason(none),
    `This workbook is read-only: its sheet "Second" is not shown, because the sheets before it take all the rows the grid holds, and a save would drop it.${NOTE}`,
  );
  // At the bound exactly, nothing is cut.
  const exact = reader.readWorkbook(bytes, "xlsx", { rows: 14 });
  assert.deepEqual(exact.sheets.map((s) => [s.cells.length, s.truncated]), [[8, undefined], [5, undefined], [1, undefined]]);
  assert.equal(wb.readOnlyReason(exact), undefined);
});

test("formulas: the sheet whose formulas pass the bound shows the rows before the one that passes it, and says formulas are why", () => {
  const bytes = book([
    ["Calc", formulaRows(5, (r) => `A${r}*2`)],
    ["More", `<row r="1"><c r="A1"><f>1+1</f><v>2</v></c></row><row r="2">${text("A2", "x")}</row>`],
    ["Plain", `<row r="1">${text("A1", "plain")}</row>`],
  ]);
  const model = reader.readWorkbook(bytes, "xlsx", { formulas: 3 });
  const [calc, more, plain] = model.sheets;
  assert.equal(calc.cells.length, 3);
  assert.equal(Object.keys(calc.fc).length, 3);
  assert.equal(model.xlsx.formulas[0].size, 3);
  assert.equal(
    calc.truncated,
    "This sheet is too large to edit here: only the first 3 of 5 rows are shown, because its formulas pass what the grid holds for all the sheets of a workbook: at most 3 formulas, 100,000,000 characters of formula text, and 20,000,000 cells with each formula cell counted as 12. The workbook is read-only, so the rows not shown stay in the file.",
  );
  assert.deepEqual(more.cells, []);
  assert.equal(
    more.truncated,
    "This sheet is not shown: its formulas pass what the grid holds for all the sheets of a workbook: at most 3 formulas, 100,000,000 characters of formula text, and 20,000,000 cells with each formula cell counted as 12, and its first row does not fit in the formulas the sheets before this one leave. The workbook is read-only, so this sheet stays in the file as it is.",
  );
  // A sheet with no formulas is not cut by them.
  assert.deepEqual(plain.cells, [["plain"]]);
  assert.equal(plain.truncated, undefined);
  assert.match(wb.readOnlyReason(model), /^This workbook is read-only: its sheet "Calc" is too large to edit here\./);
  // Cut at its first row, the first sheet says that row alone passes the bound: no sheet before it took any.
  const none = reader.readWorkbook(bytes, "xlsx", { formulas: 0 });
  assert.equal(
    none.sheets[0].truncated,
    "This sheet is not shown: the formulas of its first row alone pass what the grid holds for all the sheets of a workbook: at most 0 formulas, 100,000,000 characters of formula text, and 20,000,000 cells with each formula cell counted as 12. The workbook is read-only, so this sheet stays in the file as it is.",
  );
  assert.equal(
    wb.readOnlyReason(none),
    `This workbook is read-only: its sheet "Calc" is not shown, because its first row alone passes what the grid holds, and a save would drop it.${NOTE}`,
  );
  // A later sheet cut at its first row: the sheets before it took the formulas.
  assert.equal(
    wb.readOnlyReason(model.sheets[0].truncated && { ...model, sheets: [{ ...calc, truncated: undefined }, more, plain] }),
    `This workbook is read-only: its sheet "More" is not shown, because its first row does not fit in the formulas the sheets before it leave of what the grid holds, and a save would drop it.${NOTE}`,
  );
  // At the bound exactly (five formulas and one more), nothing is cut.
  const exact = reader.readWorkbook(bytes, "xlsx", { formulas: 6 });
  assert.deepEqual(exact.sheets.map((s) => s.truncated), [undefined, undefined, undefined]);
});

test("formula text: the characters of all the formulas count against their own bound, so a few long formulas are cut as many short ones are", () => {
  // Each formula is 8 characters: two fit in 20, the third passes.
  const bytes = book([["Long", formulaRows(5, (r) => `A${r}+A${r}+A${r}`.slice(0, 8).padEnd(8, "1"))]]);
  const model = reader.readWorkbook(bytes, "xlsx", { formulaChars: 20 });
  const [sheet] = model.sheets;
  assert.equal(sheet.cells.length, 2);
  assert.equal(
    sheet.truncated,
    "This sheet is too large to edit here: only the first 2 of 5 rows are shown, because its formulas pass what the grid holds for all the sheets of a workbook: at most 1,048,576 formulas, 20 characters of formula text, and 20,000,000 cells with each formula cell counted as 12. The workbook is read-only, so the rows not shown stay in the file.",
  );
  assert.equal(reader.readWorkbook(bytes, "xlsx", { formulaChars: 40 }).sheets[0].truncated, undefined);
});

test("defined names: past the bound the first ones are kept, the workbook is read-only and says why, and a save is refused", () => {
  const names = Array.from({ length: 4 }, (_, i) => `<definedName name="n${i}">S!$A$${i + 1}</definedName>`).join("");
  const bytes = book([["S", `<row r="1"><c r="A1"><v>1</v></c></row>`]], names);
  const model = reader.readWorkbook(bytes, "xlsx", { names: 2 });
  assert.deepEqual(model.names.map((n) => n.Name), ["n0", "n1"]);
  assert.equal(model.namesCut, 4);
  const why = "This workbook is read-only: it has 4 defined names, more than the 2 the editor keeps, and a save would drop the rest.";
  assert.equal(wb.readOnlyReason(model), why);
  assert.throws(() => wb.serializeModel(model), { message: "Sheet Editor cannot save this workbook: it has 4 defined names, more than the 2 the editor keeps, so a save would drop the rest. The file was left unchanged." });
  assert.throws(() => wb.serializeModel(wb.retarget(model, "ods")), { message: /it has 4 defined names/ });
  // One sheet as .csv holds no names: that is not refused.
  assert.equal(typeof wb.serializeModel(wb.retarget(model, "csv", 0)), "object");
  // The count crosses to the host with the model, and the host checks it.
  const ans = wb.readerAnswer({ reply: reader.replyFor(bytes, "xlsx", 256, { names: 2 }) }, 256);
  const back = wb.receivedModel(ans.sent, bytes);
  assert.equal(back.namesCut, 4);
  assert.equal(wb.readOnlyReason(back), why);
  const v8 = require("v8");
  const sent = v8.deserialize(reader.replyFor(bytes, "xlsx", 256, { names: 2 }));
  sent.model.namesCut = "4";
  assert.match(wb.readerAnswer({ reply: v8.serialize(sent) }, 256).error ?? "", /names/);
  // Within the bound: no count, not read-only.
  const all = reader.readWorkbook(bytes, "xlsx", { names: 4 });
  assert.equal(all.names.length, 4);
  assert.equal(all.namesCut, undefined);
  assert.equal(wb.readOnlyReason(all), undefined);
});

test("the grid's message: the reader counts it, and a file whose grid would pass the bound is refused before its model is sent", () => {
  const cells = Array.from({ length: 10 }, (_, i) => `<row r="${i + 1}">${text(`A${i + 1}`, "x".repeat(100))}</row>`).join("");
  const bytes = book([["S", cells]]);
  // About 1,050 characters of cells: over a bound of 1,000, under one of 2,000.
  assert.deepEqual(wb.readerAnswer({ reply: reader.replyFor(bytes, "xlsx", 256, { postChars: 1000 }) }, 256), { limit: "grid" });
  assert.ok(wb.readerAnswer({ reply: reader.replyFor(bytes, "xlsx", 256, { postChars: 2000 }) }, 256).sent);
});

test("the grid's message, at the real bound: 9,000 cells of one 32,000-character text are refused in the reader, and the host is told as for its own check", async () => {
  // 288,000,000 characters of grid for a 42 KB file, past MAX_POST_CHARS (1 KB under 256 MB).
  const sst = `<sst ${NS}><si><t>${"x".repeat(32000)}</t></si></sst>`;
  const rows = Array.from({ length: 9000 }, (_, i) => `<row r="${i + 1}"><c r="A${i + 1}" t="s"><v>0</v></c></row>`).join("");
  const plain = book([["S", rows]]);
  const files = require("fflate").unzipSync(plain);
  files["xl/sharedStrings.xml"] = strToU8(sst);
  files["[Content_Types].xml"] = strToU8(
    require("fflate").strFromU8(files["[Content_Types].xml"]).replace("</Types>", '<Override PartName="/xl/sharedStrings.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml"/></Types>'),
  );
  files["xl/_rels/workbook.xml.rels"] = strToU8(
    require("fflate")
      .strFromU8(files["xl/_rels/workbook.xml.rels"])
      .replace("</Relationships>", '<Relationship Id="rIdS" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/sharedStrings" Target="sharedStrings.xml"/></Relationships>'),
  );
  const bytes = zipSync(files);
  assert.ok(bytes.length < 128 * 1024, `${bytes.length} bytes`);
  await assert.rejects(wb.parseModel(bytes, "xlsx", { name: "long.xlsx" }), (err) => {
    assert.equal(err.name, "ReadRefused");
    assert.equal(err.limit, "grid");
    assert.equal(err.message, 'Sheet Editor cannot open "long.xlsx": it is too large to show here (its grid would take more than 256 MB of text to send to the editor). The file is unchanged.');
    return true;
  });
});

test("the bounds are the numbers limits.ts and the readme state", () => {
  const limits = loadTs("src/sheet/limits.ts");
  assert.equal(limits.MAX_WORKBOOK_ROWS, 2097152);
  assert.equal(limits.MAX_WORKBOOK_FORMULAS, 1048576);
  assert.equal(limits.MAX_FORMULA_CHARS, 100000000);
  assert.equal(limits.MAX_DEFINED_NAMES, 100000);
  const readme = fs.readFileSync(path.join(repo, "README.md"), "utf8");
  for (const n of ["2,097,152 rows", "1,048,576 formulas", "100,000,000 characters of formula text", "100,000 defined names"]) assert.ok(readme.includes(n), `the readme states ${n}`);
});

test("in the editor, at the real bound: a workbook of 100,001 defined names opens read-only, says why once, and Save leaves the file as it was", async () => {
  const sheetEditor = require("./helpers/sheet-provider.js");
  sheetEditor.resetFake();
  const names = Array.from({ length: 100001 }, (_, i) => `<definedName name="n${i}">S!$A$${(i % 1000) + 1}</definedName>`).join("");
  const s = await sheetEditor.open(book([["S", `<row r="1"><c r="A1"><v>1</v></c></row>`]], names), "names.xlsx");
  const why = "This workbook is read-only: it has 100,001 defined names, more than the 100,000 the editor keeps, and a save would drop the rest.";
  assert.deepEqual(sheetEditor.fake.warnings.map((w) => w.message.replace(/^"[^"]*": /, "")), [why]);
  await s.send({ type: "ready" });
  const init = s.posts.filter((m) => m.type === "init").pop();
  assert.equal(init.readOnly, why);
  await s.send({ type: "editCell", sheet: 0, row: 0, col: 0, value: "edited" });
  assert.equal(s.doc.model.sheets[0].cells[0][0], "1");
  s.close();
});
