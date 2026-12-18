"use strict";
// A save that writes every formula's value (a rebuild, Save As another type, Save As .csv) works out
// the formulas the user did not type within a budget of cell reads (saveLimits.valueReads), in a fixed
// order: past it, each is written with the result the file stored, and the save says how many. The
// same file and edits always give the same bytes. The formulas the user typed are always worked out.
const test = require("node:test");
const assert = require("node:assert/strict");
const path = require("path");
const XLSX = require("xlsx");

const repo = path.join(__dirname, "..");
const wb = require(path.join(repo, "dist", "workbook.js"));
const reader = require(path.join(repo, "dist", "workbookReadThread.js"));

const N = 400;
const word = (r) => "w" + ((r * 31) % 997);

/**
 * An .xlsx of N rows: A a word, C = COUNTIF(A$1:A$N,"*"&A&"*") (a wildcard: no index answers it)
 * stored as 999, so a result written as stored tells itself apart; D in the last row a formula with no stored result.
 */
function model() {
  const cells = {};
  for (let r = 1; r <= N; r++) {
    cells[`A${r}`] = { t: "s", v: word(r) };
    cells[`C${r}`] = { t: "n", v: 999, f: `COUNTIF(A$1:A$${N},"*"&A${r}&"*")` };
  }
  cells[`D${N}`] = { t: "n", v: 5, f: `COUNTIF(A$1:A$${N},"w1*")` };
  const ws = { ...cells, "!ref": `A1:D${N}` };
  const book = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(book, ws, "S");
  const bytes = new Uint8Array(XLSX.write(book, { type: "array", bookType: "xlsx" }));
  const m = wb.receivedModel(wb.sentModel(reader.readWorkbook(bytes, "xlsx")), bytes);
  // As in a file whose writer stored no result for it.
  delete m.sheets[0].fc[`${N - 1}:3`];
  return m;
}

/** C and the last D of the first sheet of `bytes` (a workbook), as values (D: [value, formula]). */
function columns(bytes) {
  const s = XLSX.read(bytes, { cellFormula: true }).Sheets[XLSX.read(bytes).SheetNames[0]];
  const c = [];
  for (let r = 1; r <= N; r++) c.push(s[`C${r}`]?.v);
  const d = s[`D${N}`];
  return { c, d: d && [d.v, d.f] };
}

function withBudget(reads, f) {
  const was = wb.saveLimits.valueReads;
  wb.saveLimits.valueReads = reads;
  try {
    return f();
  } finally {
    wb.saveLimits.valueReads = was;
  }
}

test("Save As .ods past the budget: the stored results, counted in the note, the same bytes each time", () => {
  withBudget(20000, () => {
    const runs = [0, 1].map(() => {
      const out = wb.serializeModel(wb.retarget(model(), "ods"));
      return { ...columns(out.bytes), note: out.staleWarning ?? "", bytes: out.bytes };
    });
    const { c, d, note } = runs[0];
    const worked = c.filter((v) => v !== 999).length;
    assert.ok(worked > 10 && worked < N - 10, `${worked} worked out`);
    // Worked out in order: the first ones, then stored results only.
    assert.ok(c.slice(0, worked).every((v) => v !== 999) && c.slice(worked).every((v) => v === 999));
    assert.equal(note.split(". ")[0], `Sheet Editor stopped working out formulas for this save after 20,000 cell reads: it saved ${N - worked} formula result(s) as the file stored them, and saved 1 formula(s) with no stored result as the formula with an empty text result`);
    // Not named as formulas the grid cannot work out: it can, past the budget.
    assert.doesNotMatch(note, /cannot work those formulas out/);
    // The last D has no stored result: its formula, with an empty result.
    assert.match(d[1], /COUNTIF/);
    assert.equal(d[0], "");
    assert.deepEqual(runs[1].bytes, runs[0].bytes);
    assert.deepEqual(runs[1].c, c);
    assert.equal(runs[1].note, note);
  });
});

test("a formula the user typed is worked out past the others' budget; one the file had is not", () => {
  withBudget(20000, () => {
    const m = model();
    m.sheets[0].cells[N - 1][2] = `=COUNTIF(A$1:A$${N},"w1*")`;
    const { c, d } = columns(wb.serializeModel(wb.retarget(m, "ods")).bytes);
    assert.equal(c[N - 2], 999);
    assert.equal(c[N - 1], Array.from({ length: N }, (_, r) => word(r + 1)).filter((w) => w.startsWith("w1")).length);
    assert.equal(d[0], "");
  });
});

test("Save As .csv past the budget: stored results, and an empty cell for a formula with none; the same bytes each time", () => {
  withBudget(20000, () => {
    const saves = [0, 1].map(() => wb.serializeModel(wb.retarget(model(), "csv")));
    assert.deepEqual(saves[0].bytes, saves[1].bytes);
    const rows = new TextDecoder().decode(saves[0].bytes).trim().split(/\r?\n/).map((l) => l.split(","));
    const worked = rows.filter((r) => r[2] !== "999").length;
    assert.ok(worked > 10 && worked < N - 10, `${worked}`);
    assert.equal(rows[N - 1][3], "");
    assert.match(saves[0].staleWarning ?? "", /stopped working out formulas for this save after 20,000 cell reads: it saved \d+ formula result\(s\) as the file stored them, and saved 1 formula\(s\) with no stored result as empty cells\. A \.csv file keeps no formula/);
  });
});

test("within the budget every formula is worked out, and no note counts any", () => {
  const out = wb.serializeModel(wb.retarget(model(), "ods"));
  const { c, d } = columns(out.bytes);
  assert.ok(c.every((v) => v !== 999));
  assert.equal(d[0], Array.from({ length: N }, (_, r) => word(r + 1)).filter((w) => w.startsWith("w1")).length);
  assert.doesNotMatch(out.staleWarning ?? "", /stopped working out formulas/);
});

/** The XML of cell `ref` in the first sheet of an .xlsx. */
function cellXml(bytes, ref) {
  const zip = XLSX.CFB.read(Buffer.from(bytes), { type: "buffer" });
  const xml = XLSX.CFB.find(zip, zip.FullPaths.find((p) => /worksheets\/sheet1\.xml$/.test(p))).content.toString();
  return new RegExp(`<c r="${ref}"[^>]*?(/>|>.*?</c>)`).exec(xml)?.[0];
}

test("a typed formula that reads more than the budget is saved as its formula with an empty text result, in place and rebuilt, and counted", () => {
  withBudget(2000, () => {
    // E1 reads every count, and each count reads the whole column: far more than 2,000 cells.
    const m = model();
    m.sheets[0].cells[0][4] = `=SUM(C1:C${N})`;
    const inPlace = wb.serializeModel(m);
    assert.equal(cellXml(inPlace.bytes, "E1"), `<c r="E1" t="str"><f>SUM(C1:C${N})</f><v></v></c>`);
    assert.match(inPlace.staleWarning ?? "", /after 2,000 cell reads: it saved 1 formula\(s\) with no stored result as the formula with an empty text result\./);
    const rebuilt = wb.serializeModel(wb.retarget(m, "ods"));
    assert.match(rebuilt.staleWarning ?? "", /saved \d+ formula result\(s\) as the file stored them, and saved 2 formula\(s\) with no stored result/);
    // Within the budget, it is worked out as before.
    wb.saveLimits.valueReads = 20_000_000;
    assert.match(cellXml(wb.serializeModel(m).bytes, "E1"), /<v>\d+<\/v>/);
  });
});
