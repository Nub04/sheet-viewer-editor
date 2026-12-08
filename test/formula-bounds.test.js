// The formula engine (media/formula.js) on formulas that could take it without bound: wildcard
// criteria, ranges past the used area, long texts, deep chains, and MAX and MIN of many numbers.
const test = require("node:test");
const assert = require("node:assert/strict");
const Formula = require("../media/formula.js");

/** An engine over one sheet "S" of `rows`, as the grid builds one. */
function engineOver(rows, opts = {}) {
  return Formula.createEngine([{ name: "S", cells: rows }], opts);
}
const shown = (e, r, c) => Formula.display(e.value(0, r, c));

// ------------------------------------------------------------------ wildcards

const NUMLIT = /^[+-]?(\d+\.?\d*|\.\d+)([eE][+-]?\d+)?$/;
/** The criterion test as the engine had it before, with a regular expression: the oracle. */
function oldCritPred(c) {
  if (typeof c === "number" || typeof c === "boolean") return (v) => (v !== null && typeof v !== "string" ? v == c : typeof v === "string" && NUMLIT.test(v.trim()) ? parseFloat(v) == c : false);
  const s = c === null ? "" : String(c);
  const m = /^(>=|<=|<>|>|<|=)?([\s\S]*)$/.exec(s);
  const op = m[1] || "=";
  const rest = m[2];
  if (NUMLIT.test(rest.trim())) {
    const n = parseFloat(rest);
    return (v) => {
      let x = v;
      if (typeof x === "string" && NUMLIT.test(x.trim())) x = parseFloat(x);
      if (typeof x !== "number") return op === "<>";
      return op === "=" ? x === n : op === "<>" ? x !== n : op === ">" ? x > n : op === "<" ? x < n : op === ">=" ? x >= n : x <= n;
    };
  }
  const re = new RegExp("^" + rest.replace(/[.+^${}()|[\]\\]/g, "\\$&").replace(/~?\*/g, (t) => (t[0] === "~" ? "\\*" : "[\\s\\S]*")).replace(/~?\?/g, (t) => (t[0] === "~" ? "\\?" : "[\\s\\S]")) + "$", "i");
  if (op === "=") return (v) => (rest === "" ? v === null || v === "" : typeof v === "string" ? re.test(v) : v !== null && re.test(Formula.display(v)));
  if (op === "<>") return (v) => (typeof v === "string" ? !re.test(v) : v === null ? rest !== "" : !re.test(Formula.display(v)));
  const r = rest.toLowerCase();
  return (v) => typeof v === "string" && (op === ">" ? v.toLowerCase() > r : op === "<" ? v.toLowerCase() < r : op === ">=" ? v.toLowerCase() >= r : v.toLowerCase() <= r);
}

/** A seeded generator (mulberry32), so every run tests the same cases. */
function seeded(seed) {
  return () => {
    seed = (seed + 0x6d2b79f5) | 0;
    let t = Math.imul(seed ^ (seed >>> 15), 1 | seed);
    t = (t + Math.imul(t ^ (t >>> 7), 61 | t)) ^ t;
    return ((t ^ (t >>> 14)) >>> 0) / 4294967296;
  };
}

// Characters whose case a /i regular expression folds in its own way (ß, ſ, ı, İ, the Kelvin sign,
// Greek sigmas, ŉ whose upper case is two characters, the first ʼ), regular expression characters,
// the wildcards and ~, a lone surrogate, digits.
const ALPHABET = ["a", "A", "b", "B", "s", "S", "k", "K", "i", "I", "ß", "ſ", "ı", "İ", "\u212a", "σ", "ς", "Σ", "é", "É", "ŉ", "ʼ", "~", "*", "?", ".", "\\", "(", "[", "^", "$", "|", "+", "{", "\n", " ", "0", "1", "\ud83d", "-"];

test("wildcard criteria match as the regular expression did, over 4,000 generated criteria and values", () => {
  const rand = seeded(20261208);
  const pick = (n) => Array.from({ length: Math.floor(rand() * n) }, () => ALPHABET[Math.floor(rand() * ALPHABET.length)]).join("");
  const ops = ["", "", "", "=", "<>", ">", "<", ">=", "<="];
  const rows = [];
  for (let i = 0; i < 4000; i++) {
    const crit = ops[Math.floor(rand() * ops.length)] + pick(7);
    const kind = rand();
    // Most values are made from the criterion, so that many match and many nearly do: each character
    // kept, in upper or lower case, or another; a * filled with up to three characters, a ? with one.
    // The rest: a text, a number, TRUE or FALSE, or nothing.
    const near = () =>
      [...crit.replace(/^(>=|<=|<>|>|<|=)/, "")]
        .map((ch) => {
          const x = rand();
          if (ch === "*") return x < 0.8 ? pick(4) : ch;
          if (ch === "?") return x < 0.8 ? ALPHABET[Math.floor(rand() * ALPHABET.length)] : ch;
          return x < 0.3 ? ch.toUpperCase() : x < 0.6 ? ch.toLowerCase() : x < 0.9 ? ch : x < 0.95 ? "" : pick(2);
        })
        .join("");
    const value = kind < 0.6 ? near() : kind < 0.8 ? pick(9) : kind < 0.9 ? String(Math.floor(rand() * 20)) : kind < 0.95 ? (rand() < 0.5 ? "TRUE" : "FALSE") : "";
    // The criterion as a string in the formula: a cell holding "=..." would be a formula.
    rows.push([value, crit, `=COUNTIF(A${i + 1}:A${i + 1},"${crit}")`]);
  }
  const e = engineOver(rows);
  let differ = [];
  for (let r = 0; r < rows.length; r++) {
    const want = oldCritPred(rows[r][1])(e.value(0, r, 0)) ? 1 : 0;
    if (e.value(0, r, 2) !== want) differ.push(JSON.stringify(rows[r].slice(0, 2)));
  }
  assert.deepEqual(differ, []);
  // The cases reach both answers often enough to mean something.
  const ones = rows.filter((_, r) => e.value(0, r, 2) === 1).length;
  assert.ok(ones > 1000 && ones < 3000, `${ones} of 4,000 match`);
});

test("a criterion with many wildcards over a long text takes milliseconds", () => {
  // The scan's pattern, 60 a's against 7 wildcards: 51 s with the regular expression.
  const crit = "*" + "a*".repeat(7) + "b";
  const e = engineOver([["a".repeat(60), `=COUNTIF(A1:A1,"${crit}")`, `=COUNTIF(A1:A1,"${crit.slice(0, -1)}")`]]);
  const t = Date.now();
  assert.equal(shown(e, 0, 1), "0");
  assert.equal(shown(e, 0, 2), "1");
  assert.ok(Date.now() - t < 200, `${Date.now() - t} ms`);
  // 100 characters and 30 wildcards, and a 32,767-character text.
  const e2 = engineOver([["a".repeat(32767), `=COUNTIF(A1:A1,"${"*a".repeat(30)}*b")`, `=COUNTIF(A1:A1,"${"*a".repeat(30)}*")`]]);
  const t2 = Date.now();
  assert.deepEqual([shown(e2, 0, 1), shown(e2, 0, 2)], ["0", "1"]);
  assert.ok(Date.now() - t2 < 2000, `${Date.now() - t2} ms`);
});

test("every function that takes a wildcard criterion uses it: COUNTIF, SUMIF, AVERAGEIF, COUNTIFS, SUMIFS, MATCH", () => {
  const rows = [
    ["apple", "1"],
    ["Apricot", "2"],
    ["banana", "4"],
    ["a*b", "8"],
    ["a?", "16"],
  ];
  rows[0].push('=COUNTIF(A1:A5,"a*")', '=SUMIF(A1:A5,"?p*",B1:B5)', '=AVERAGEIF(A1:A5,"*an*",B1:B5)', '=COUNTIFS(A1:A5,"a*",B1:B5,">1")', '=SUMIFS(B1:B5,A1:A5,"a~*b")', '=MATCH("b*",A1:A5,0)', '=COUNTIF(A1:A5,"a~?")', '=COUNTIF(A1:A5,"<>a*")');
  const e = engineOver(rows);
  assert.deepEqual([2, 3, 4, 5, 6, 7, 8, 9].map((c) => shown(e, 0, c)), ["4", "3", "4", "3", "8", "3", "1", "1"]);
});
