"use strict";
// An in-place .xlsx save names the formulas it leaves as they were whose stored result may be out of
// date. Finding which of them show their stored result used to work every formula out: a column of
// 10,000 ranks (COUNTIF(B$1:B$10000,">"&B1)) took 6 s to save, 20,000 took 26 s. Now a formula that
// reads no formula cell, and whose text the engine works out, is not worked out at all, and the
// rest are worked out within a budget: past it, they are counted as not checked, never named.
const test = require("node:test");
const assert = require("node:assert/strict");
const path = require("path");
const XLSX = require("xlsx");

const repo = path.join(__dirname, "..");
const wb = require(path.join(repo, "dist", "workbook.js"));
const reader = require(path.join(repo, "dist", "workbookReadThread.js"));
const Formula = require(path.join(repo, "dist", "formula.js"));

/** The bytes of an .xlsx of one sheet "S" of `cells` (SheetJS cell objects by address). */
function xlsx(cells, ref) {
  const ws = { ...cells, "!ref": ref };
  const book = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(book, ws, "S");
  return new Uint8Array(XLSX.write(book, { type: "array", bookType: "xlsx" }));
}

/** The model of `bytes` as the host holds it once read. */
function opened(bytes) {
  const m = reader.readWorkbook(bytes, "xlsx");
  return wb.receivedModel(wb.sentModel(m), bytes);
}

/**
 * n rows: B a number (or, computed, =A*2 over A), C the rank of B among them all, as Excel stores it.
 * With wild, C counts B with a wildcard criterion instead (a number never matches one), which no
 * index answers: each formula reads the whole column, as a rank did before the sorted index.
 */
function ranks(n, computed = false, wild = false) {
  const cells = {};
  const nums = Array.from({ length: n }, (_, r) => ((r + 1) * 7919) % 100003);
  const sorted = nums.slice().sort((a, b) => a - b);
  for (let r = 1; r <= n; r++) {
    const x = nums[r - 1];
    if (computed) {
      cells[`A${r}`] = { t: "n", v: x / 2 };
      cells[`B${r}`] = { t: "n", v: x, f: `A${r}*2` };
    } else cells[`B${r}`] = { t: "n", v: x };
    let lo = 0;
    for (let hi = n; lo < hi; ) {
      const m = (lo + hi) >> 1;
      if (sorted[m] <= x) lo = m + 1;
      else hi = m;
    }
    cells[`C${r}`] = wild ? { t: "n", v: 0, f: `COUNTIF(B$1:B$${n},"*"&B${r})` } : { t: "n", v: n - lo, f: `COUNTIF(B$1:B$${n},">"&B${r})` };
  }
  return opened(xlsx(cells, `A1:E${n}`));
}

/** The formula cells of `model` the save leaves as they were, each with a stored result. */
function leftOf(model) {
  const out = [];
  model.sheets.forEach((s, si) => {
    for (const key in s.fc ?? {}) {
      const [r, c] = key.split(":").map(Number);
      if (s.cells[r][c] === model.xlsx.snapshot[si][r]?.[c]) out.push([si, r, c]);
    }
  });
  return out;
}

/** An engine of `model` that counts what it is asked to work out. */
function counted(model) {
  const e = wb.engineOf(model);
  const asked = { storedWithin: 0, isStored: 0, value: 0 };
  return {
    asked,
    engine: {
      ...e,
      storedWithin: (...a) => (asked.storedWithin++, e.storedWithin(...a)),
      isStored: (...a) => (asked.isStored++, e.isStored(...a)),
      value: (...a) => (asked.value++, e.value(...a)),
    },
  };
}

test("in place, a column of 10,000 ranks over numbers saves in well under a second, edited anywhere, and names nothing", () => {
  const model = ranks(10000);
  for (const [r, c, text] of [[0, 4, "x"], [0, 1, "12345"]]) {
    model.sheets[0].cells[r][c] = text;
    const t0 = Date.now();
    const out = wb.serializeModel(model);
    const ms = Date.now() - t0;
    // It took 6 s here when every formula was worked out.
    assert.ok(ms < 3000, `${ms} ms`);
    assert.equal(out.staleWarning, undefined);
  }
});

test("a formula that reads no formula cell, and whose text the engine works out, is not worked out to find it is not stale", () => {
  const model = ranks(500);
  model.sheets[0].cells[0][1] = "12345";
  const { asked, engine } = counted(model);
  const found = wb.staleLeft(model, engine, [], leftOf(model));
  assert.deepEqual(found, { stale: [], unchecked: [] });
  assert.deepEqual(asked, { storedWithin: 0, isStored: 0, value: 0 });
  assert.equal(engine.stats().reads, 0);
});

test("over a computed column: an edit nothing reads works nothing out; one every rank reads is worked out within the budget", () => {
  // Unrelated: no formula reads E1, so none is worked out.
  const unrelated = ranks(1000, true);
  unrelated.sheets[0].cells[0][4] = "x";
  const a = counted(unrelated);
  assert.deepEqual(wb.staleLeft(unrelated, a.engine, [], leftOf(unrelated)), { stale: [], unchecked: [] });
  assert.equal(a.asked.storedWithin, 0);
  // B1 (read by every rank): each is worked out (1,000 cells read each), none shows a stored result.
  // (The clock is set far off here, so a slow machine does not stop it: the cells read decide.)
  const edited = ranks(1000, true);
  edited.sheets[0].cells[0][1] = "12345";
  assert.deepEqual(wb.staleLeft(edited, counted(edited).engine, [], leftOf(edited), undefined, 60000), { stale: [], unchecked: [] });
  // With a budget of 20,000 cells, about 20 wildcard counts are worked out: the rest are counted, not named.
  const small = ranks(1000, true, true);
  small.sheets[0].cells[0][1] = "12345";
  const s = counted(small);
  const found = wb.staleLeft(small, s.engine, [], leftOf(small), 20000, 60000);
  assert.deepEqual(found.stale, []);
  assert.ok(found.unchecked.length > 900 && found.unchecked.length < 1000, `${found.unchecked.length} unchecked`);
  assert.ok(s.engine.stats().reads <= 20001, `${s.engine.stats().reads} cells read`);
  // Once spent, nothing more is worked out: one call says so.
  assert.equal(s.asked.storedWithin, 1000 - found.unchecked.length + 1);
  // Through the save (4,000,000 cells, about 1,330 of 3,000 ranks): the note counts the rest and says why.
  const saved = ranks(3000, true, true);
  saved.sheets[0].cells[0][1] = "12345";
  const note = wb.serializeModel(saved).staleWarning ?? "";
  assert.match(note, /^Sheet Editor saved \d+ formula result\(s\) as the file stored them without checking whether they are out of date: it stops after 20,000,000 steps through the cells formulas read, and after working out 4,000,000 cells or for 500 ms/);
  assert.ok(Number(/saved (\d+)/.exec(note)[1]) >= 1600, note);
});

test("a stored result that reads a changed cell is named when the budget allows, and counted when it does not", () => {
  const model = opened(
    xlsx(
      {
        A1: { t: "n", v: 1 },
        B1: { t: "n", v: 7, f: "FOOBAR(A1)" },
        C1: { t: "n", v: 2, f: "A1*2" },
        D1: { t: "n", v: 5, f: "FOOBAR(C1)" },
        E1: { t: "n", v: 3, f: "SUM(A1:A3)" },
      },
      "A1:F3",
    ),
  );
  model.sheets[0].cells[0][0] = "10";
  const left = leftOf(model);
  assert.deepEqual(wb.staleLeft(model, wb.engineOf(model), [], left), { stale: [[0, 0, 1], [0, 0, 3]], unchecked: [] });
  const none = wb.staleLeft(model, wb.engineOf(model), [], left, 0);
  assert.deepEqual(none.stale, []);
  assert.deepEqual(none.unchecked.sort(), [[0, 0, 1], [0, 0, 3]]);
  // Through the save: the note names B1 and D1.
  const out = wb.serializeModel(model);
  assert.match(out.staleWarning ?? "", /B1 and 1 more/);
});

test("8,000 running sums, worked out here, and one stored result: a walk that runs out leaves out what does not show a stored result", () => {
  // B reads the B cells above it, so every B may show a stored result: the first walk runs out of
  // steps; the B cells are then worked out (each a running sum) and the walk follows C alone.
  const n = 8000;
  const cells = {};
  for (let r = 1; r <= n; r++) {
    cells[`A${r}`] = { t: "n", v: 1 };
    cells[`B${r}`] = { t: "n", v: r, f: r === 1 ? "A1" : `SUM(B$1:B${r - 1})+A${r}` };
  }
  cells[`C${n}`] = { t: "n", v: 7, f: "FOOBAR(A1)" };
  const bytes = xlsx(cells, `A1:D${n}`);
  const unrelated = opened(bytes);
  unrelated.sheets[0].cells[0][3] = "x";
  assert.deepEqual(wb.staleLeft(unrelated, wb.engineOf(unrelated), [], leftOf(unrelated), undefined, 60000), { stale: [], unchecked: [] });
  const read = opened(bytes);
  read.sheets[0].cells[0][0] = "5";
  assert.deepEqual(wb.staleLeft(read, wb.engineOf(read), [], leftOf(read), undefined, 60000).stale, [[0, n - 1, 2]]);
});

test("growing ranges (COUNTIF(B$1:B9,\">\"&B9)) over a computed column: an edit in the last row works out the one count that reads it", () => {
  const n = 3000;
  const cells = [];
  for (let r = 1; r <= n; r++) cells.push([String((r * 7919) % 100003), `=A${r}*2`, `=COUNTIF(B$1:B${r},">"&B${r})`, ""]);
  const fc = {};
  cells.forEach((row, r) => row.forEach((t, c) => { if (Formula.isFormula(t)) fc[`${r}:${c}`] = [t, 1]; }));
  const model = { fileType: "xlsx", sheets: [{ name: "S", cells, editable: true, fc }], openedCells: [cells.map((row) => row.slice())] };
  const left = [];
  cells.forEach((row, r) => row.forEach((t, c) => { if (Formula.isFormula(t)) left.push([0, r, c]); }));
  cells[n - 1][0] = "7";
  const { asked, engine } = counted(model);
  // Walked back from each count, the ranges hold 4,500,000 formula cells, and worked out, the counts
  // read as many: past both limits, most were counted as not checked.
  assert.deepEqual(wb.staleLeft(model, engine, [], left.filter(([, r, c]) => !(r === n - 1 && c === 1)), undefined, 60000), { stale: [], unchecked: [] });
  assert.equal(asked.storedWithin, 1);
  // Edited in the first row, every count reads it.
  cells[n - 1][0] = model.openedCells[0][n - 1][0];
  cells[0][0] = "7";
  const all = wb.staleLeft(model, wb.engineOf(model), [], left.slice(2), 1000000, 60000);
  assert.equal(all.stale.length, 0);
  assert.ok(all.unchecked.length > 1000, `${all.unchecked.length}`);
});

// ------------------------------------------------------------------ the prefilter never misses one

/** Every formula cell of `model`: where isStored is true, mayShowStored must be. */
function misses(model) {
  const e = wb.engineOf(model);
  const may = wb.mayShowStored(model, e);
  const out = [];
  model.sheets.forEach((s, si) =>
    s.cells.forEach((row, r) =>
      row.forEach((t, c) => {
        if (Formula.isFormula(t) && e.isStored(si, r, c) && !may([si, r, c])) out.push(`${s.name}!${Formula.numToCol(c)}${r + 1} ${t}`);
      }),
    ),
  );
  return out;
}

/** A model of `sheets` ({ name, cells }), each formula with a stored result of 9208. */
function modelOf(sheets) {
  return {
    fileType: "xlsx",
    sheets: sheets.map(({ name, cells }) => {
      const fc = {};
      cells.forEach((row, r) => row.forEach((t, c) => { if (Formula.isFormula(t)) fc[`${r}:${c}`] = [t, 9208]; }));
      return { name, cells, editable: true, fc };
    }),
  };
}

test("each reason a formula shows its stored result is one the prefilter tells, over plain cells", () => {
  let deepTree = "=A1";
  for (let i = 0; i < 450; i++) deepTree = `=SUM(${deepTree.slice(1)},1)`;
  const forms = [
    "=FOOBAR(A1)",
    '=COUNTIF("x",A1)',
    "=SUMPRODUCT(1)",
    "=INDEX(5,1)",
    "=ROWS(1+1)",
    "=MATCH(1,2,0)",
    "=myName+1",
    '=INDIRECT("A1")',
    "=OFFSET(A1,0,0)",
    `=TEXT(A1,"0.${"0".repeat(101)}")`,
    "=TEXT(A1,B1)",
    "=" + "(".repeat(130) + "1" + ")".repeat(130),
    deepTree,
    "=ROW(1)",
    "=ROW()",
    "=COLUMN()",
    "=COLUMN(1+1)",
    "=SUM(A1,,",
    "=Table1[Amount]",
    "=SUMPRODUCT((A1:A3>1)*1)",
    "=SUMPRODUCT(--(A1:A3>1))",
    "=SUM((A1:A3>1)*(A1:A3<9))",
    "=MATCH(1,(A1:A3=2)*1,0)",
    "=A1:A3*2",
    "=IFERROR(A1:A3*2,5)",
    "=ISERROR(A1:A3)",
    "=IF(B1,A1:A3,1)",
    "=SUM(IFERROR(A1:A3,1))",
    "=CHOOSE(1,A1:A3)",
    "=INDEX(A1:A3,1)+A1:A2",
    "=INDEX(A1:A3,0)",
    "=SUM(INDEX(A1:B3,1,0))",
    "=INDEX(A1:B3,2)",
    "=INDEX(A1:A3,B1)",
    '=COUNTIF(A1:A3,A1:A2)',
    "=LARGE(A1:A3,A1:A2)",
  ];
  const cells = [["1", "2", ...forms], ["2"], ["3"]];
  assert.deepEqual(misses(modelOf([{ name: "S", cells }])), []);
  // Each of them shows its stored result, but TEXT with a format from a cell and INDEX at a position
  // from a cell, which the prefilter counts whatever the cell holds.
  const e = wb.engineOf(modelOf([{ name: "S", cells }]));
  assert.deepEqual(forms.filter((_, i) => !e.isStored(0, 0, i + 2)), ["=TEXT(A1,B1)", "=INDEX(A1:A3,B1)"]);
  // More than MAXREADS cells (20,000,000), each range to the used area: 25 columns of 1,048,576 rows.
  const tall = Array.from({ length: 1048576 }, (_, r) => (r === 0 ? ["1", "=SUM(" + Array(25).fill("A1:A1048576").join(",") + ")"] : ["1"]));
  const big = modelOf([{ name: "S", cells: tall }]);
  const eb = wb.engineOf(big);
  assert.equal(eb.isStored(0, 0, 1), true);
  assert.equal(wb.mayShowStored(big, eb)([0, 0, 1]), true);
});

test("random sheets: every formula that shows its stored result is one the prefilter tells", () => {
  // SAVE_CHECK_SEED and SAVE_CHECK_ROUNDS: another run, for a longer search by hand.
  let a = Number(process.env.SAVE_CHECK_SEED) || 12345;
  const rand = () => {
    a = (a + 0x6d2b79f5) >>> 0;
    let t = a;
    t = Math.imul(t ^ (t >>> 15), t | 1);
    t ^= t + Math.imul(t ^ (t >>> 7), t | 61);
    return ((t ^ (t >>> 14)) >>> 0) / 4294967296;
  };
  const int = (n) => Math.floor(rand() * n);
  const any = (xs) => xs[int(xs.length)];
  /** One of `xs`: a text as it is, a function called. */
  const one = (xs) => {
    const x = any(xs);
    return typeof x === "function" ? x() : x;
  };
  const bad = [];
  let stored = 0;
  for (let round = 0, rounds = Number(process.env.SAVE_CHECK_ROUNDS) || 150; round < rounds; round++) {
    const rows = 6 + int(20);
    const sheetName = () => any(["", "", "", "T!"]);
    const ref = () => `${sheetName()}${String.fromCharCode(65 + int(4))}${1 + int(rows)}`;
    const rng = () => {
      const c = String.fromCharCode(65 + int(4)), r1 = 1 + int(rows);
      return `${sheetName()}${c}${r1}:${c}${r1 + int(4)}`;
    };
    const arg = () => any([ref, rng, () => String(int(9)), () => `"${any(["a", "*a*", ">1", "x"])}"`])();
    const expr = (d) => {
      if (d > 2) return any([ref, () => String(int(9))])();
      return any([
        () => `${expr(d + 1)}+${expr(d + 1)}`,
        () => `${rng()}*2`,
        () => `(${rng()}>${int(5)})*1`,
        () => `SUM(${arg()},${arg()})`,
        () => `SUMPRODUCT(${any([rng, () => `(${rng()}>1)*1`, ref])()})`,
        () => `COUNTIF(${any([rng, ref, arg])()},${arg()})`,
        () => `SUMIF(${rng()},${arg()},${any([rng, ref])()})`,
        () => `MATCH(${arg()},${any([rng, () => `(${rng()}=1)*1`])()},0)`,
        () => `VLOOKUP(${arg()},${rng()},1,FALSE)`,
        () => `INDEX(${any([rng, ref])()},1)`,
        () => `INDEX(${any([rng, ref, () => `A${1 + int(rows)}:C${2 + int(rows)}`])()},${one(["0", "1", "2", "", "0.5", "1.5", ref])}${one(["", ",0", ",1", ",", ",2", () => "," + ref()])})`,
        () => `IF(${expr(d + 1)},${any([rng, ref, arg])()},${expr(d + 1)})`,
        () => `IFERROR(${any([rng, ref, () => expr(d + 1)])()},${arg()})`,
        () => `CHOOSE(1,${any([rng, ref])()})`,
        () => `ISERROR(${any([rng, ref])()})`,
        () => `TEXT(${ref()},${any(['"0.00"', ref, '"0"'])})`,
        () => `ROW(${any([ref, () => "1", () => ""])()})`,
        () => `LARGE(${rng()},${any([() => "1", rng])()})`,
        () => `TEXTJOIN(",",TRUE,${rng()})`,
        () => `LEN(${any([ref, rng])()})`,
        () => `FOOBAR(${ref()})`,
        () => `Rate*${ref()}`,
        () => `ABS(${any([ref, rng])()})`,
        () => `AND(${any([rng, () => `${rng()}>1`])()})`,
        ref,
      ])();
    };
    const cell = () => (rand() < 0.4 ? any(["1", "2", "-1", "a", "", "TRUE", "#N/A"]) : `=${expr(0)}`);
    const sheets = ["S", "T"].map((name) => ({ name, cells: Array.from({ length: rows }, () => Array.from({ length: 4 }, cell)) }));
    const model = modelOf(sheets);
    const e = wb.engineOf(model);
    model.sheets.forEach((s, si) => s.cells.forEach((row, r) => row.forEach((t, c) => { if (Formula.isFormula(t) && e.isStored(si, r, c)) stored++; })));
    for (const m of misses(model)) bad.push(`round ${round}: ${m}`);
  }
  assert.deepEqual(bad.slice(0, 10), []);
  assert.ok(stored > 1000, `${stored} stored`);
});
