const test = require("node:test");
const assert = require("node:assert/strict");
const Formula = require("../media/formula.js");

// A formula whose ranges hold too many cells is not worked out here: it shows the result the file
// stores, marked, or #NAME? when the file stores none. The count is the cells its ranges hold, each
// to the last row and column of its sheet that hold anything: the same whatever is asked for first.

const stored = (value) => (si, r, c, raw) => (raw.includes("stored") || value === undefined ? value : undefined);

test("a formula over more cells than the limit shows the stored result, marked; one at the limit is worked out; in any order", () => {
  // 10 rows of 10 numbers: A1:J10 holds 100 cells, A1:J10 twice 200.
  const cells = Array.from({ length: 10 }, (_, r) => Array.from({ length: 10 }, (_, c) => String(r * 10 + c)));
  cells[0].push("=SUM(A1:J10)", "=SUM(A1:J10,A1:J10)", "=SUM(A1:J10,A1:J10)+0*LEN(\"no stored\")", "=K1+1", "=L1+1");
  const sheets = [{ name: "S", cells }];
  for (const order of [[10, 11, 12, 13, 14], [14, 13, 12, 11, 10]]) {
    const e = Formula.createEngine(sheets, { maxReads: 150, fallback: (si, r, c, raw) => (raw.includes("no stored") ? undefined : 7) });
    const shown = {};
    for (const c of order) shown[c] = [Formula.display(e.value(0, 0, c)), e.isStored(0, 0, c), e.tooLarge(0, 0, c)];
    assert.deepEqual(shown[10], ["4950", false, false], "100 cells: worked out");
    assert.deepEqual(shown[11], ["7", true, true], "200 cells: the stored result, marked as too large");
    assert.deepEqual(shown[12], ["#NAME?", false, true], "200 cells and nothing stored: #NAME?, as for a formula that cannot be worked out");
    assert.deepEqual(shown[13], ["4951", false, false]);
    assert.deepEqual(shown[14], ["8", false, false], "a formula that reads the stored result uses it");
  }
});

test("the count is each range to its sheet's used area: a whole column of a short sheet is a few cells", () => {
  const cells = Array.from({ length: 20 }, (_, r) => [String(r), r === 0 ? "=SUM(A:A)+SUM(A1:A1048576)" : ""]);
  const e = Formula.createEngine([{ name: "S", cells }], { maxReads: 40, fallback: () => 7 });
  assert.equal(e.value(0, 0, 1), 380);
  assert.equal(e.tooLarge(0, 0, 1), false);
});

test("the limit is 20,000,000 cells, the most a workbook holds: a formula reading 25,500,000 shows its stored result", () => {
  // 100 rows of 1,000 numbers (100,000 cells), read 255 times by one SUM; and once by another.
  const cells = Array.from({ length: 100 }, () => Array.from({ length: 1000 }, () => "1"));
  cells[0].push(`=SUM(${Array(255).fill("A1:ALL100").join(",")})`, "=SUM(A1:ALL100)");
  const e = Formula.createEngine([{ name: "S", cells }], { fallback: () => 9 });
  const t = Date.now();
  assert.equal(e.value(0, 0, 1000), 9);
  assert.equal(e.tooLarge(0, 0, 1000), true);
  assert.ok(Date.now() - t < 100, `not worked out at all: ${Date.now() - t} ms`);
  assert.equal(e.value(0, 0, 1001), 100000);
});

test("in circular references through ranges, a walk that goes past the budget stops and shows the stored result; every other cell is as without the budget", () => {
  // Each row counts a column that holds itself: every walk meets its own cell (#CIRC!), so none is
  // kept, and each reads the column again.
  const n = 400;
  const cells = Array.from({ length: n }, () => [`=COUNT(A$1:A$${n})`]);
  const free = Formula.createEngine([{ name: "S", cells }], { cycleReads: 1e12, fallback: () => 5 });
  const e = Formula.createEngine([{ name: "S", cells }], { cycleReads: 4000, fallback: () => 5 });
  let large = 0;
  for (let r = 0; r < n; r++) {
    const want = Formula.display(free.value(0, r, 0));
    const got = Formula.display(e.value(0, r, 0));
    assert.equal(free.tooLarge(0, r, 0), false);
    if (e.tooLarge(0, r, 0)) {
      large++;
      assert.equal(got, "5", `row ${r + 1}: the stored result`);
      assert.equal(e.isStored(0, r, 0), true);
    } else assert.equal(got, want, `row ${r + 1}: as without the budget`);
  }
  assert.ok(large > n / 2, `${large} rows past the budget`);
  // The walk that goes past it stops at its next read: the count ends just past the budget.
  assert.ok(e.stats().cycleReads > 4000 && e.stats().cycleReads < 4000 + 100, JSON.stringify(e.stats()));
});

test("the cycle budget bounds the time: 100,000 rows each counting their own column", () => {
  // Without the budget 10,000 such rows ran out of a 768 MB heap (measured); with it, 100,000 take about a second.
  const n = 100000;
  const cells = Array.from({ length: n }, () => [`=COUNT(A$1:A$${n})`]);
  const e = Formula.createEngine([{ name: "S", cells }], { fallback: () => 5 });
  const t = Date.now();
  for (let r = 0; r < n; r++) e.value(0, r, 0);
  assert.ok(Date.now() - t < 5000, `${Date.now() - t} ms`);
  assert.equal(e.tooLarge(0, n - 1, 0), true);
  assert.equal(e.value(0, n - 1, 0), 5);
  assert.ok(e.stats().cycleReads < 10000000 + 1000, JSON.stringify(e.stats()));
});

test("past the cycle budget, a cell in no circle worked out inside a circle's walk gets its own value, whatever is asked first", () => {
  // B1 counts C1:C3; C1 and C2 read each other; C3 reads no circle but many cells (20 COUNTIFs over 2,000 cells).
  const terms = Array.from({ length: 20 }, (_, k) => `COUNTIF(D$1:D$2000,">${k}")`).join("+");
  const cells = Array.from({ length: 2000 }, (_, i) => ["", "", "", String((i % 100) + 1)]);
  cells[0][1] = "=COUNT(C1:C3)"; cells[0][2] = "=C2"; cells[1][2] = "=C1"; cells[2][2] = "=" + terms;
  const want = Array.from({ length: 20 }, (_, k) => 2000 - 20 * k).reduce((x, y) => x + y, 0);
  for (const order of [[[0, 1], [2, 2]], [[2, 2], [0, 1]]]) {
    const e = Formula.createEngine([{ name: "S", cells }], { cycleReads: 1000, fallback: () => 0 });
    for (const [r, c] of order) e.value(0, r, c);
    assert.equal(e.value(0, 2, 2), want, `C3 after ${JSON.stringify(order)}`);
    assert.equal(e.tooLarge(0, 2, 2), false);
  }
});

test("past the cycle budget, a long chain of formulas over ranges is still worked out in time", () => {
  // Sheet S spends the budget; sheet C: C!A_i = SUM(C!$B$1:$B$40, C!A_{i+1}), 20,000 rows.
  const S = Array.from({ length: 400 }, () => ["=COUNT(A$1:A$400)"]);
  const n = 20000;
  const C = Array.from({ length: n }, (_, i) => [i === n - 1 ? "1" : `=SUM($B$1:$B$40,A${i + 2})`, i < 40 ? "1" : ""]);
  const e = Formula.createEngine([{ name: "S", cells: S }, { name: "C", cells: C }], { cycleReads: 1000, fallback: () => 0 });
  for (let r = 0; r < 400; r++) e.value(0, r, 0);
  assert.ok(e.stats().cycleReads > 1000);
  const t = Date.now();
  for (let r = 0; r < n; r++) e.value(1, r, 0);
  assert.ok(Date.now() - t < 3000, `${Date.now() - t} ms`);
  assert.equal(e.value(1, 0, 0), 40 * (n - 1) + 1);
});

test("past the cycle budget, a cell that reads a circle without being in it is not stopped, in either order", () => {
  // Sheet S spends the budget. On C: B5 and C3 read each other; A1 counts B1:B40, B5 among them, and
  // is in no circle. A2 is a lookup whose hit (B1) comes before B30, which reads A2: no circle either.
  const S = Array.from({ length: 200 }, () => ["=COUNT(A$1:A$200)"]);
  const C = Array.from({ length: 40 }, (_, i) => ["", String(i), String(i)]);
  C[0][0] = "=COUNT(B1:B40)"; C[4][1] = "=SUM(C1:C40)"; C[2][2] = "=B5";
  C[1][0] = "=VLOOKUP(0,B1:B40,1,FALSE)"; C[29][1] = "=A2+1";
  for (const order of [[[0, 0], [4, 1], [1, 0], [29, 1]], [[4, 1], [0, 0], [29, 1], [1, 0]]]) {
    const e = Formula.createEngine([{ name: "S", cells: S }, { name: "C", cells: C }], { cycleReads: 100, fallback: () => 0 });
    for (let r = 0; r < 200; r++) e.value(0, r, 0);
    assert.ok(e.stats().cycleReads > 100);
    for (const [r, c] of order) e.value(1, r, c);
    const at = JSON.stringify(order);
    assert.equal(e.tooLarge(1, 0, 0), false, `A1 after ${at}`);
    assert.equal(e.tooLarge(1, 1, 0), false, `A2 after ${at}`);
    assert.equal(e.value(1, 1, 0), 0, `A2 after ${at}`);
    assert.equal(e.value(1, 29, 1), 1, `B30 after ${at}`);
  }
});

test("a #CIRC! is one shared object, so a long walk through circles keeps no copies", () => {
  const e = Formula.createEngine([{ name: "S", cells: [["=B1", "=A1", "=D1", "=C1"]] }]);
  const a = e.value(0, 0, 0), c = e.value(0, 0, 2);
  assert.equal(a.code, "#CIRC!");
  assert.ok(a === c && Object.isFrozen(a));
});

test("a formula whose cells were asked for first (refsOf) is still held to the limit when worked out", () => {
  const cells = Array.from({ length: 50 }, (_, r) => [String(r), r === 0 ? "=SUM(A1:A50)" : ""]);
  const e = Formula.createEngine([{ name: "S", cells }], { maxReads: 10, fallback: () => 7 });
  assert.deepEqual(e.refsOf(0, 0, 1), [[0, 0, 0, 49, 0]]);
  assert.equal(e.value(0, 0, 1), 7);
  assert.equal(e.tooLarge(0, 0, 1), true);
});

test("past the cycle budget, a formula whose walk reads a chain set aside for depth, ending in a circle, is not stopped", () => {
  // Sheet S spends the budget. On C: A1 = COUNT(B1:B3), B1 = D1, B2 1, B3 2; D_k = D_{k+1}, and the
  // last D reads D40: a circle at the end of a chain deeper than the depth bound. A1 is in no circle.
  const S = Array.from({ length: 200 }, () => ["=COUNT(A$1:A$200)"]);
  for (const n of [60, 120]) {
    const C = Array.from({ length: n }, (_, i) => [i === 0 ? "=COUNT(B1:B3)" : "", i === 0 ? "=D1" : i === 1 ? "1" : i === 2 ? "2" : "", "", i < n - 1 ? `=D${i + 2}` : "=D40"]);
    const e = Formula.createEngine([{ name: "S", cells: S }, { name: "C", cells: C }], { cycleReads: 100, maxDepth: 40, fallback: () => 0 });
    for (let r = 0; r < 200; r++) e.value(0, r, 0);
    assert.ok(e.stats().cycleReads > 100);
    assert.equal(e.value(1, 0, 0), 3, `n ${n}`);
    assert.equal(e.tooLarge(1, 0, 0), false, `n ${n}`);
  }
});
