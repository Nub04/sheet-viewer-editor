"use strict";
// Wildcard criteria (COUNTIF, SUMIF, AVERAGEIF, COUNTIFS, SUMIFS, MATCH): what they match, the
// 255-character limit Excel has, and a time that grows with the text, not with pattern x text.
const test = require("node:test");
const assert = require("node:assert/strict");
const Formula = require("../media/formula.js");

const lit = (s) => '"' + s.replace(/"/g, '""') + '"';
const count = (text, crit) => Formula.createEngine([{ name: "S", cells: [[text, `=COUNTIF(A1:A1,${lit(crit)})`]] }]).value(0, 0, 1);

test("wildcards match runs, single characters and themselves after ~, without case", () => {
  const cases = [
    ["abc", "a*c", 1], ["abc", "a?c", 1], ["ac", "a?c", 0], ["ABC", "*b*", 1], ["abcabc", "*bc*bc", 1],
    ["abcab", "*bc*bc", 0], ["a*c", "a~*c", 1], ["abc", "a~*c", 0], ["a?c", "a~?c", 1], ["abc", "a~?c", 0],
    ["xaybzc", "*a?b?c", 1], ["aab", "*a?b", 1], ["ab", "*a?b", 0], ["aaab", "*a?b", 1], ["x", "*", 1], ["x", "?*", 1], ["", "?*", 0],
    ["ſ", "S", 0], ["É", "é", 1], ["aaaa", "a*a*a*a", 1], ["aaa", "a*a*a*a", 0], ["abab", "*ab*ab*", 1],
  ];
  for (const [text, crit, want] of cases) assert.equal(count(text, crit), want, `${JSON.stringify(text)} ${JSON.stringify(crit)}`);
});

test("a criterion longer than 255 characters is #VALUE!, as in Excel; 255 is matched", () => {
  const at255 = "*" + "a".repeat(253) + "*", at256 = "*" + "a".repeat(254) + "*";
  const sheets = [{ name: "S", cells: [["a".repeat(300), "1"], ["b", "2"]] }];
  const e = Formula.createEngine([...sheets, { name: "T", cells: [[
    `=COUNTIF(S!A1:A2,${lit(at255)})`, `=COUNTIF(S!A1:A2,${lit(at256)})`, `=SUMIF(S!A1:A2,${lit(at256)},S!B1:B2)`,
    `=AVERAGEIF(S!A1:A2,${lit(at256)},S!B1:B2)`, `=COUNTIFS(S!A1:A2,${lit(at256)})`, `=SUMIFS(S!B1:B2,S!A1:A2,${lit(at256)})`,
    `=MATCH(${lit(at255)},S!A1:A2,0)`, `=MATCH(${lit(at256)},S!A1:A2,0)`, `=MATCH(${lit("b".repeat(256))},S!A1:A2,0)`,
  ]] }]);
  assert.deepEqual([0, 1, 2, 3, 4, 5, 6, 7, 8].map((c) => Formula.display(e.value(1, 0, c))), ["1", "#VALUE!", "#VALUE!", "#VALUE!", "#VALUE!", "#VALUE!", "1", "#VALUE!", "#VALUE!"]);
});

test("255-character criteria against 200 texts of 32,767 characters take milliseconds each", () => {
  const text = "a".repeat(32767);
  const cells = Array.from({ length: 200 }, () => [text]);
  // A run of 252 a's then b, the same with ? between, ending in *, and *a? pairs: none matches.
  const crits = ["*" + "a".repeat(252) + "b*", "*" + "a?".repeat(126) + "b*", "*a?".repeat(84) + "*b*", "*" + "a".repeat(253) + "b"];
  crits.forEach((c, i) => cells[i].push(c, `=COUNTIF(A1:A200,B${i + 1})`));
  const e = Formula.createEngine([{ name: "S", cells }]);
  const t = Date.now();
  assert.deepEqual(crits.map((_, i) => e.value(0, i, 2)), [0, 0, 0, 0]);
  // Before, the first two took about 20 ms a text: 7 s.
  assert.ok(Date.now() - t < 1500, `${Date.now() - t} ms`);
});
