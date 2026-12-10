"use strict";
// A function that walks a range (SUM, COUNTIF, SUMIFS, MATCH, VLOOKUP and the others) over cells at
// the end of long chains: the walk stops each time a chain is too deep and goes on from where it
// stopped, so the time grows with the rows, and the results are the ones a stack deep enough gives.
const test = require("node:test");
const assert = require("node:assert/strict");
const Formula = require("../media/formula.js");

const col = Formula.numToCol;
// n rows of chains of len cells (1, =A+1, =B+1, ...): the last cell of each row is len.
function chains(n, len) {
  const cells = [];
  for (let i = 0; i < n; i++) {
    const row = ["1"];
    for (let j = 1; j < len; j++) row.push(`=${col(j - 1)}${i + 1}+1`);
    cells.push(row);
  }
  return cells;
}

test("each function's walk over chain ends gives what a stack deep enough gives, at every depth limit", () => {
  const n = 40, len = 30, last = col(len - 1), g = `S!${last}1:${last}${n}`, h = `S!${col(len - 2)}1:${last}${n}`;
  const formulas = [
    `=SUM(${g})`, `=SUM(${g},${g})`, `=AVERAGE(${g})`, `=COUNT(${g})`, `=COUNTA(${g})`, `=COUNTBLANK(${g})`,
    `=MAX(${g})`, `=LARGE(${g},3)`, `=SMALL(${g},2)`, `=SUMPRODUCT(${g},${g})`, `=COUNTIF(${g},${len})`,
    `=SUMIF(${g},">0")`, `=AVERAGEIF(${g},">0")`, `=COUNTIFS(${g},">0",${g},"<1000")`, `=SUMIFS(${g},${g},${len})`,
    `=MATCH(${len},${g},0)`, `=MATCH(${len},${g})`, `=VLOOKUP(${len - 1},${h},2,FALSE)`, `=HLOOKUP(${len - 1},S!${col(len - 2)}1:${last}2,2,FALSE)`,
    `=LEN(TEXTJOIN(",",FALSE,${g}))`, `=LEN(CONCAT(${g}))`,
  ];
  const sheets = [{ name: "S", cells: chains(n, len) }, { name: "T", cells: [formulas] }];
  const want = Formula.createEngine(sheets, { maxDepth: 1e9 });
  const expected = formulas.map((_, c) => Formula.display(want.value(1, 0, c)));
  assert.ok(expected.every((t) => !t.startsWith("#")), expected.join(" "));
  for (const maxDepth of [9, 17, 24, 40, 100, undefined]) {
    // The function first, then the chains; and the chains first, from the bottom, then the function.
    const e = Formula.createEngine(sheets, { maxDepth });
    assert.deepEqual(formulas.map((_, c) => Formula.display(e.value(1, 0, c))), expected, `maxDepth ${maxDepth}`);
    const f = Formula.createEngine(sheets, { maxDepth });
    for (let r = n - 1; r >= 0; r -= 7) f.value(0, r, len - 1);
    assert.deepEqual(formulas.map((_, c) => Formula.display(f.value(1, 0, c))), expected, `maxDepth ${maxDepth}, chains first`);
  }
});

test("a SUM over the ends of 100-cell chains takes time in proportion to its rows", () => {
  const time = (n) => {
    const sheets = [{ name: "S", cells: chains(n, 100) }, { name: "T", cells: [[`=SUM(S!CV1:CV${n})`]] }];
    const e = Formula.createEngine(sheets);
    const t = process.hrtime.bigint();
    assert.equal(e.value(1, 0, 0), n * 100);
    return Number(process.hrtime.bigint() - t) / 1e6;
  };
  time(300);
  // The best of three of each, taken in turn. Before, each stop walked the rows done again: twice
  // the rows took about four times as long.
  let one = Infinity, two = Infinity;
  for (let k = 0; k < 3; k++) { one = Math.min(one, time(1500)); two = Math.min(two, time(3000)); }
  assert.ok(two / one < 2.6, `1,500 rows ${one.toFixed(0)} ms, 3,000 rows ${two.toFixed(0)} ms: ${(two / one).toFixed(2)} times`);
});
