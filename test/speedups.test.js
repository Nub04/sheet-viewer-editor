const test = require("node:test");
const assert = require("node:assert/strict");
const Formula = require("../media/formula.js");

// The engine's speed-ups (a memo of whole calls, a running SUM, a group index for COUNTIF, SUMIF,
// COUNTIFS and SUMIFS, a first-match index for exact lookups) must give what the walk gives.

// A small seeded random generator, so a failure can be run again.
function rng(seed) {
  return () => { seed |= 0; seed = (seed + 0x6d2b79f5) | 0; let t = Math.imul(seed ^ (seed >>> 15), 1 | seed); t = (t + Math.imul(t ^ (t >>> 7), 61 | t)) ^ t; return ((t ^ (t >>> 14)) >>> 0) / 4294967296; };
}

test("every speed-up gives what the walk gives: cycles, errors, stored and unworked cells, case and type traps, any order", () => {
  const COLS = "ABCDEFGH", ROWS = 60;
  const vals = ["0", "1", "2", "5", "-0", "2.5", "a", "A", "ß", "SS", "ss", "5", " 5", "5.0", "TRUE", "true", "FALSE", "#N/A", "", "", "abc", "ABC"];
  const hits = { memo: 0, prefix: 0, group: 0, lookup: 0 };
  let compared = 0;
  for (let s = 1; s <= 12; s++) {
    const rnd = rng(s * 7919), ri = (k) => Math.floor(rnd() * k), pick = (a) => a[ri(a.length)];
    const cell = () => `${pick(COLS)}${1 + ri(ROWS)}`;
    const crit = () => pick([cell(), '"a"', "5", '"5"', '">2"', '"a*"', "TRUE", '""', '"ss"', "1", '"#n/a"']);
    const p = s % 2 ? 0.05 : 0.3;
    const cells = [];
    for (let r = 0; r < ROWS; r++) {
      const row = [];
      for (let c = 0; c < COLS.length; c++) {
        const k = pick(COLS);
        row.push(rnd() >= p ? pick(vals) : pick([`=SUM(${k}$1:${k}${r + 1})`, `=SUM(${k}1:${k}60)`, `=COUNTIF(${k}1:${k}60,${crit()})`, `=SUMIF(${k}1:${k}60,${crit()},B1:B60)`,
          `=COUNTIFS(${k}1:${k}60,${crit()},C1:C60,${crit()})`, `=SUMIFS(B1:B60,${k}1:${k}60,${crit()})`, `=VLOOKUP(${cell()},${k}1:H60,2,FALSE)`, `=MATCH(${cell()},${k}1:${k}60,0)`,
          `=${cell()}+1`, "=1/0", "=ZZZ(1)", "=ZZZ(2)", "=MOD(5,1E999)", `=SUM(${k}1:${k}60,${cell()})`,
          // One cell where a range goes, and cells where a number or TRUE/FALSE goes: the call stops at them.
          `=COUNTIF(${cell()},${cell()})`, `=SUMIF(${k}1:${k}60,${crit()},${cell()})`, `=VLOOKUP(${cell()},${k}1:H60,${cell()},${cell()})`, `=MATCH(${cell()},${k}1:${k}60,${cell()})`,
          `=COUNTIFS(${k}1:${k}60,${crit()},${cell()},${crit()})`, `=SUMIFS(B1:B60,${k}1:${k}60,${cell()},C1:C60,${crit()})`, `=HLOOKUP(${cell()},A${1 + ri(50)}:H60,${cell()},${cell()})`]));
      }
      cells.push(row);
    }
    // A table: the same formula down a column, as the indexes are for.
    const k = pick(COLS.slice(0, 4)), t = s % 6;
    for (let r = 0; r < ROWS; r++) cells[r][7] = [`=COUNTIF(${k}$1:${k}$60,E${r + 1})`, `=SUMIF(${k}$1:${k}$60,E${r + 1},B$1:B$60)`, `=SUMIFS(B$1:B$60,${k}$1:${k}$60,E${r + 1})`, `=VLOOKUP(E${r + 1},${k}$1:F$60,2,FALSE)`, `=MATCH(E${r + 1},${k}$1:${k}$60,0)`, `=SUM(B$1:B${r + 1})`][t];
    const sheets = [{ name: "S", cells }];
    const fallback = (si, r, c, raw) => (raw.includes("ZZZ(1)") ? "7" : undefined);
    const all = [];
    for (let r = 0; r < ROWS; r++) for (let c = 0; c < COLS.length; c++) all.push([r, c]);
    const shuffled = all.slice();
    for (let i = shuffled.length - 1; i > 0; i--) { const j = ri(i + 1); [shuffled[i], shuffled[j]] = [shuffled[j], shuffled[i]]; }
    for (const order of [all, all.slice().reverse(), shuffled]) {
      for (const maxDepth of [undefined, 9]) {
        const fast = Formula.createEngine(sheets, { fallback, maxDepth });
        const walk = Formula.createEngine(sheets, { fallback, maxDepth, fast: false });
        for (const [r, c] of order) {
          const a = Formula.display(fast.value(0, r, c)) + (fast.isStored(0, r, c) ? "*" : "");
          const b = Formula.display(walk.value(0, r, c)) + (walk.isStored(0, r, c) ? "*" : "");
          assert.equal(a, b, `seed ${s} ${COLS[c]}${r + 1} ${cells[r][c]}`);
          compared++;
        }
        const st = fast.stats();
        for (const key in hits) hits[key] += st[key];
        const ws = walk.stats();
        assert.deepEqual([ws.memo, ws.prefix, ws.group, ws.lookup, ws.slots, ws.memos], [0, 0, 0, 0, 0, 0]);
      }
    }
  }
  assert.ok(compared > 30000, `${compared}`);
  for (const key in hits) assert.ok(hits[key] > 0, `${key} never answered: ${JSON.stringify(hits)}`);
});

test("a call's key reads no cell the call would not: one cell where a range goes, a column number that is text", () => {
  // A1 cannot be worked out and has no stored result: read by another formula, it makes that one unworkable too.
  // VLOOKUP gives #VALUE! at the column "x", before A1, and MATCH at the match type "x". One cell where a range
  // goes is a range of that cell: COUNTIF(B1,A1) and COUNTIFS(..,B1,A1) read A1, with the key as without.
  const table = Array.from({ length: 40 }, (_, r) => ["", String(r), String(r * 2)]);
  table[0] = ["=ZZZ(2)", "5", "x"];
  table[1] = ["", "5", "x", "=COUNTIF(B1,A1)", "=VLOOKUP(1,B3:C40,C1,A1)", "=SUMIF(B3:B40,1,B1)", "=MATCH(1,B3:B40,C1)", "=COUNTIFS(B3:B40,1,B1,A1)"];
  for (const fast of [true, false]) {
    const e = Formula.createEngine([{ name: "S", cells: table }], { fast });
    assert.deepEqual([3, 4, 5, 6, 7].map((c) => Formula.display(e.value(0, 1, c))), ["#NAME?", "#VALUE!", "0", "#VALUE!", "#NAME?"], `fast ${fast}`);
    assert.deepEqual([3, 4, 5, 6, 7].map((c) => e.isStored(0, 1, c)), [false, false, false, false, false]);
  }
});

test("a number criterion does not count TRUE or FALSE, with the index as with the walk", () => {
  const cells = Array.from({ length: 40 }, (_, r) => [["1", "TRUE", "0", "FALSE", "x"][r % 5], `=COUNTIF(A$1:A$40,${r % 2})`]);
  const e = Formula.createEngine([{ name: "S", cells }]);
  const w = Formula.createEngine([{ name: "S", cells }], { fast: false });
  for (let r = 0; r < 40; r++) assert.equal(e.value(0, r, 1), w.value(0, r, 1));
  assert.equal(e.value(0, 1, 1), 8);
  assert.equal(e.value(0, 0, 1), 8);
});

test("an exact lookup over a column holding NaN finds what the walk finds", () => {
  const cells = Array.from({ length: 40 }, (_, r) => [r === 20 ? "=MOD(5,1E999)" : String(100 + r), String(r), `=VLOOKUP(${r === 39 ? 3 : 100 + r},A$1:B$40,2,FALSE)`]);
  const e = Formula.createEngine([{ name: "S", cells }]);
  const w = Formula.createEngine([{ name: "S", cells }], { fast: false });
  for (let r = 0; r < 40; r++) assert.equal(e.value(0, r, 2), w.value(0, r, 2), `row ${r + 1}`);
  assert.equal(e.value(0, 39, 2), 20);
});

test("past the cap on what the indexes hold, the walk: the same values, and no more held", () => {
  const n = 2000;
  const cells = Array.from({ length: n }, (_, r) => [String(r % 7), String(r), `=SUM(B$1:B${r + 1})`, `=COUNTIF(A$1:A$${n},A${r + 1})`, `=VLOOKUP(${r},B$1:B$${n},1,FALSE)`, `=MATCH(${n - 1 - r},B$1:B$${n},0)`]);
  const e = Formula.createEngine([{ name: "S", cells }], { slots: 500 });
  const w = Formula.createEngine([{ name: "S", cells }], { fast: false });
  for (let r = 0; r < n; r++) for (const c of [2, 3, 4, 5]) assert.equal(e.value(0, r, c), w.value(0, r, c), `${"CDEF"[c - 2]}${r + 1}`);
  assert.ok(e.stats().slots <= 500, JSON.stringify(e.stats()));
});

test("an exact MATCH index that the cap cuts short is not kept: values past its end are still found", () => {
  // The second call over B builds the index; the cap stops it at 500 of 2,000 places.
  const n = 2000;
  const cells = Array.from({ length: n }, (_, r) => [String(r), String(r), `=MATCH(${n - 1 - r},B$1:B$${n},0)`]);
  const e = Formula.createEngine([{ name: "S", cells }], { slots: 500 });
  for (let r = 0; r < 20; r++) assert.equal(e.value(0, r, 2), n - r, `C${r + 1}`);
  assert.ok(e.stats().slots <= 500, JSON.stringify(e.stats()));
});

// The shapes of real tables, 5,000 rows, every formula top to bottom and then bottom to top. The
// walk alone took 1.5 to 5.6 s each, top to bottom.
const shapes = {
  running: (r, v) => [v, `=SUM(A$1:A${r + 1})`],
  sumif: (r, v, n) => [String(r % 50), v, String(r % 50), `=SUMIF(A$1:A$${n},C${r + 1},B$1:B$${n})`],
  countif: (r, v, n) => [String(r % 50), `=COUNTIF(A$1:A$${n},A${r + 1})`],
  share: (r, v, n) => [v, `=A${r + 1}/SUM(A$1:A$${n})`],
  vlookup: (r, v, n) => [String(r), v, `=VLOOKUP(${(r * 31) % n},A$1:B$${n},2,FALSE)`],
};
for (const [name, row] of Object.entries(shapes)) {
  test(`a ${name} table of 5,000 rows is worked out in well under a second, either way down`, () => {
    const n = 5000;
    const cells = Array.from({ length: n }, (_, r) => row(r, String((r * 7919) % 1000 / 10), n));
    const col = cells[0].length - 1;
    for (const down of [true, false]) {
      const e = Formula.createEngine([{ name: "S", cells }]);
      const t = Date.now();
      for (let k = 0; k < n; k++) e.value(0, down ? k : n - 1 - k, col);
      assert.ok(Date.now() - t < 500, `${Date.now() - t} ms`);
    }
  });
}

test("an index's map counts toward the cap: its keys and their texts; one that does not fit is let go", () => {
  // A1:B300 hold 600 distinct texts; C1:C3 count one each (the second call makes the snapshot, the third its map).
  const n = 300;
  const cells = Array.from({ length: n }, (_, r) => ["t" + r, "u" + r, r < 3 ? `=COUNTIF(A$1:B$${n},"t${r + 5}")` : ""]);
  const big = Formula.createEngine([{ name: "S", cells }], { slots: 100000 });
  for (let r = 0; r < 3; r++) assert.equal(big.value(0, r, 2), 1);
  // 600 places, and 600 keys of 9 words, 3 for the text and 1 for its characters at least.
  assert.ok(big.stats().slots >= 600 + 600 * 13, JSON.stringify(big.stats()));
  const small = Formula.createEngine([{ name: "S", cells }], { slots: 1000 });
  for (let r = 0; r < 3; r++) assert.equal(small.value(0, r, 2), 1);
  assert.equal(small.stats().slots, 0, JSON.stringify(small.stats()));
});

test("the memo counts its keys' characters toward its cap", () => {
  // 200 calls, each with its own criterion of 200 characters, over A1:A40.
  const cells = Array.from({ length: 200 }, (_, r) => [r < 40 ? "a" + r : "", `=COUNTIF(A$1:A$40,"${("k" + r).padEnd(200, "z")}")`]);
  const e = Formula.createEngine([{ name: "S", cells }], { memoWords: 2000 });
  for (let r = 0; r < 200; r++) assert.equal(e.value(0, r, 1), 0);
  // A key of 200 characters or more takes 8 + 50 words: 2,000 hold 34 of them at most.
  assert.ok(e.stats().memos <= 34, JSON.stringify(e.stats()));
});

// The sorted index: COUNTIF, SUMIF, AVERAGEIF, COUNTIFS and SUMIFS with <, >, <=, >= (and COUNTIF
// with <>) against a number or a text, answered from one sort of the range's values.
test("comparison criteria over mixed values: the sorted index gives what the walk gives, in any order and with little room", () => {
  const vals = ["1", "2", "-0", "0", "2.5", "1e300", "9007199254740993", "4503599627370496", "a", "B", "b", "ß", "zz", "", "TRUE", "FALSE", "#N/A", "7"];
  const crits = ['">"&', '"<"&', '">="&', '"<="&', '"<>"&'];
  let compared = 0, sorted = 0;
  for (let s = 1; s <= 6; s++) {
    const rnd = rng(s * 31337), ri = (k) => Math.floor(rnd() * k), pick = (a) => a[ri(a.length)];
    const N = 80;
    const cells = [];
    for (let r = 0; r < N; r++) {
      // A: mixed values; B: whole numbers (s odd), or not, or a formula; C to G: the formulas.
      const b = s % 2 ? String(ri(9) - 4) : pick(["0.1", "0.2", "1e300", "-1e300", "3", "x"]);
      const k = pick(crits), at = `A${1 + ri(N)}`;
      cells.push([pick(vals), r % 7 === 0 ? `=A${r + 1}&""` : b, `=COUNTIF(A$1:A$${N},${k}${at})`, `=SUMIF(A$1:A$${N},${k}${at},B$1:B$${N})`,
        `=AVERAGEIF(A$1:A$${N},${k}${at},B$1:B$${N})`, `=COUNTIFS(A$1:A$${N},${k}${at},B$1:B$${N},">0")`, `=SUMIFS(B$1:B$${N},A$1:A$${N},${k}${at})`]);
    }
    const all = [];
    for (let r = 0; r < N; r++) for (let c = 0; c < 7; c++) all.push([r, c]);
    for (const order of [all, all.slice().reverse()]) {
      for (const slots of [undefined, 200]) {
        const fast = Formula.createEngine([{ name: "S", cells }], { slots, maxDepth: s % 3 ? undefined : 9 });
        const walk = Formula.createEngine([{ name: "S", cells }], { fast: false });
        for (const [r, c] of order) {
          const a = Formula.display(fast.value(0, r, c)) + (fast.isStored(0, r, c) ? "*" : "");
          assert.equal(a, Formula.display(walk.value(0, r, c)) + (walk.isStored(0, r, c) ? "*" : ""), `seed ${s} ${r + 1}:${c} ${cells[r][c]}`);
          compared++;
        }
        sorted += fast.stats().sorted;
      }
    }
  }
  assert.ok(compared > 6000 && sorted > 1000, `${compared} compared, ${sorted} from the index`);
});

test("a snapshot let go gives back the words of its sorted index and running totals too", () => {
  const N = 100, cells = [];
  for (let r = 0; r < N; r++) cells.push([String((r * 37) % 101), "", `=SUMIF(A$1:A$${N},"<"&A${r + 1},D$1:D$${N})`, String(r), `=COUNTIF(A$1:A$${N},A${r + 1})`]);
  const e = Formula.createEngine([{ name: "S", cells }], { slots: 620 });
  const w = Formula.createEngine([{ name: "S", cells }], { fast: false });
  for (let r = 0; r < N; r++) assert.equal(e.value(0, r, 2), w.value(0, r, 2));
  // The snapshot, its sorted index and the running totals of D: all of them held.
  assert.ok(e.stats().sorted > 90 && e.stats().slots > 500, JSON.stringify(e.stats()));
  // The equality index does not fit: the snapshot is let go, with all it held.
  for (let r = 0; r < N; r++) assert.equal(e.value(0, r, 4), w.value(0, r, 4));
  assert.equal(e.stats().slots, 0);
});

test("a rank column of 20,000 rows reads each cell a few times, not 20,000 times", () => {
  const N = 20000, cells = [];
  for (let r = 0; r < N; r++) cells.push([String(r % 50), String((r * 7919) % 100003), `=COUNTIF(B$1:B$${N},">"&B${r + 1})`, `=SUMIF(B$1:B$${N},"<"&B${r + 1},A$1:A$${N})`]);
  const e = Formula.createEngine([{ name: "S", cells }]);
  const t = Date.now();
  for (let r = 0; r < N; r++) { e.value(0, r, 2); e.value(0, r, 3); }
  const { reads, sorted } = e.stats();
  assert.ok(reads < 10 * N, `${reads} reads`);
  assert.ok(sorted > 2 * N - 10, `${sorted}`);
  assert.ok(Date.now() - t < 3000, `${Date.now() - t} ms`);
});

test("running totals are used only while every sum is exact: integers whose sizes add up past 2^53 are walked", () => {
  for (const first of ["9007199254740992", "9007199254740991", "9007199254740990", "-9007199254740992", "4503599627370496", "1"]) {
    const cells = [];
    for (let r = 0; r < 40; r++) cells.push([String(r + 1), "", r === 0 ? first : "1", ""]);
    cells[0][3] = '=SUMIF(A$1:A$40,">0",C$1:C$40)';
    cells[1][3] = '=SUMIF(A$1:A$40,">-1",C$1:C$40)';
    cells[2][3] = '=SUMIF(A$1:A$40,">1",C$1:C$40)';
    cells[3][3] = '=AVERAGEIF(A$1:A$40,">1",C$1:C$40)';
    cells[4][3] = '=SUMIF(A$1:A$40,"<=40",C$1:C$40)';
    const walk = Formula.createEngine([{ name: "S", cells }], { fast: false });
    const fast = Formula.createEngine([{ name: "S", cells }]);
    for (let r = 0; r < 5; r++) assert.equal(Object.is(fast.value(0, r, 3), walk.value(0, r, 3)), true, `C1=${first} D${r + 1}: ${fast.value(0, r, 3)} vs ${walk.value(0, r, 3)}`);
  }
});
