"use strict";
// Criteria rules of COUNTIF, SUMIF, AVERAGEIF, COUNTIFS and SUMIFS, checked against the results Excel
// stored in Apache POI's countifExamples.xls (sheet "POI Tests"). The engine holds an empty cell and a
// cell of empty text alike, so a criterion whose answer differs between the two shows the stored result.
const test = require("node:test");
const assert = require("node:assert/strict");
const Formula = require("../media/formula.js");

const lit = (s) => '"' + s.replace(/"/g, '""') + '"';
// [criterion cell, range cell, Excel's count]; null is an empty cell, "" a cell of empty text
// (which the engine reads as an empty cell too). From countifExamples.xls, rows 2 to 52.
const ROWS = [
  [">5", 4, 0], [">5", 5, 0], [">5", 6, 1], [">abc", "aba", 0], [">abc", "abc", 0], [">abc", "abd", 1],
  [1, 1, 1], [1, "'1", 1], ["'1", 1, 1], ["=22", "'22", 1], ["=22", 22, 1], [1, "'1", 1],
  [null, null, 0], [null, "", 0], ["", null, 1], ["", "", 1], ["=", null, 1], ["=", "", 0], ["<>", "", 1], ["<>", null, 0],
  ["A*B", "A123BC", 0], ["<>A*B", "ABF", 1], ["A~?B", "A?B", 1], [">A~*B", "A~+C", 1],
  ["'0", 0, 1], ["'0", "'0", 1], ["'0", null, 0], [0, 0, 1], [0, "'0", 1], [0, null, 0],
  ["1*2", 12342, 0], ["1*2", "'12322", 1], ["*", "", 1], ["=*", "", 1], ["<>", "", 1],
  [">", null, 0], ["<", null, 0], ["<=", "", 0], [">=", "", 0],
  ["'TRUE", true, 1], ["<TRUE", false, 1], ["<TRUE", "'FALSE", 0], ["<TRUE", "TA", 0], [">FALSE", "FB", 0], [">FALSE", true, 1], [">FALSE", "'TRUE", 0],
  [">4t3", 500, 0], [">4t3", "'500", 1], ["'500", 500, 1], ["'TRUE", "'TRUE", 0], ["a*b", "ab", 1],
];
// A value as a cell's text, and the kept list that marks text that reads like a number or TRUE as text.
const cellText = (v) => (v === null || v === "" ? "" : typeof v === "boolean" ? (v ? "TRUE" : "FALSE") : String(v).replace(/^'/, ""));
const isText = (v) => typeof v === "string" && v.startsWith("'");

function sheetOf(rows) {
  // Text that starts with = is a formula in a cell: "=*" is given by one.
  const crit = (c) => (typeof c === "string" && c.length > 1 && c[0] === "=" ? "=" + lit(c) : cellText(c));
  const cells = rows.map(([c, v], r) => [crit(c), cellText(v), `=COUNTIF(B${r + 1},A${r + 1})`]);
  const kv = [], texts = [];
  rows.forEach(([c, v], r) => [c, v].forEach((x, col) => { if (isText(x)) { kv.push(r, col, null); texts.push(cellText(x)); } }));
  return { cells, kept: () => ({ kv, texts }) };
}

test("COUNTIF over countifExamples.xls: Excel's count, or the stored count where an empty cell and empty text differ", () => {
  const { cells, kept } = sheetOf(ROWS);
  const fallback = (si, r) => ROWS[r][2];
  for (const fast of [true, false]) {
    const e = Formula.createEngine([{ name: "S", cells }], { fallback, kept, fast });
    ROWS.forEach(([c, v, want], r) => {
      const got = e.value(0, r, 2);
      assert.equal(got, want, `row ${r + 2}: ${JSON.stringify(c)} against ${JSON.stringify(v)}`);
      // The engine cannot tell these from its cells: an empty criterion cell or one of empty text
      // (Excel reads the first as 0, the second as ""), and "=", "<>" or "*" against either.
      const blind = c === null || c === "" || (["=", "<>", "*", "=*"].includes(c) && (v === null || v === ""));
      assert.equal(e.isStored(0, r, 2), blind, `row ${r + 2}: stored`);
    });
  }
});

test("empty text a formula gives is not an empty cell: =, <>, *, and comparisons with nothing after them", () => {
  const crits = ["", "=", "<>", "*", "=*", ">=", "<=", ">", "<"];
  const cells = crits.map((c, r) => ['=""', `=COUNTIF(A${r + 1},${lit(c)})`]);
  const e = Formula.createEngine([{ name: "S", cells }]);
  assert.deepEqual(crits.map((_, r) => e.value(0, r, 1)), [1, 0, 1, 1, 1, 0, 0, 0, 0]);
  assert.ok(crits.every((_, r) => !e.isStored(0, r, 1)));
});

test("cells past the used area are empty cells, not empty text: <> and = count them as Excel does", () => {
  const cells = [["a", '=COUNTIF(A1:A10,"<>")', '=COUNTIF(A1:A10,"")', "=COUNTIFS(A1:A10,\"<>x\")"], ["b"], ["c"]];
  const e = Formula.createEngine([{ name: "S", cells: cells.map((r) => r.concat(Array(4 - r.length).fill(""))) }]);
  // Inside the used area B and C hold formulas, so A2:A3 are cells, and A4:A10 lie past it.
  assert.equal(e.value(0, 0, 1), 3);
  assert.equal(e.value(0, 0, 2), 7);
  assert.equal(e.value(0, 0, 3), 10);
});

test("types do not cross: TRUE matches TRUE only, a number criterion no TRUE or FALSE, a wildcard no number", () => {
  const cells = [["1", "TRUE", "0", "FALSE", "12", "=COUNTIF(A1:E1,1)", "=COUNTIF(A1:E1,TRUE)", '=COUNTIF(A1:E1,"TRUE")', '=COUNTIF(A1:E1,"1*")', "=COUNTIF(A1:E1,0)", '=COUNTIF(A1:E1,"<>1")']];
  for (const fast of [true, false]) {
    const e = Formula.createEngine([{ name: "S", cells }], { fast });
    assert.deepEqual([5, 6, 7, 8, 9, 10].map((c) => e.value(0, 0, c)), [1, 1, 1, 0, 1, 4], `fast ${fast}`);
  }
});
