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
    // Against text; a number, TRUE or FALSE, or an empty cell take the rules of criteria.test.js.
    const v = e.value(0, r, 0);
    if (typeof v !== "string") continue;
    const want = oldCritPred(rows[r][1])(v) ? 1 : 0;
    if (e.value(0, r, 2) !== want) differ.push(JSON.stringify(rows[r].slice(0, 2)));
  }
  assert.deepEqual(differ, []);
  // The cases reach both answers often enough to mean something.
  const ones = rows.filter((_, r) => e.value(0, r, 2) === 1).length;
  assert.ok(ones > 1000 && ones < 3000, `${ones} of 4,000 match`);
  const texts = rows.filter((_, r) => typeof e.value(0, r, 0) === "string").length;
  assert.ok(texts > 2500, `${texts} texts`);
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

// ------------------------------------------------------------------ ranges past the used area

/** The sheets as they are, or with `pad` every row filled out to pad cells with empty ones and, with
 * `rows`, as many rows added: then every range lies inside the used area. A whole column (A:B) takes
 * its rows from the sheet's row count, so a book with whole columns is padded in its rows' length only. */
function bookOf(sheets, pad, rows) {
  return sheets.map(({ name, cells }) => {
    if (!pad) return { name, cells: cells.map((r) => r.slice()) };
    const out = Array.from({ length: rows ? Math.max(pad, cells.length) : cells.length }, (_, r) => {
      const row = (cells[r] || []).slice();
      while (row.length < pad) row.push("");
      return row;
    });
    return { name, cells: out };
  });
}

test("a walk that skips the cells past the used area gives what a walk of every cell gives, over 3,000 generated formulas", () => {
  const rand = seeded(42);
  const int = (n) => Math.floor(rand() * n);
  const any = (xs) => xs[int(xs.length)];
  // Cells: numbers, texts, empty, TRUE, errors, a name with a stored result, one without.
  const cell = () => any(["1", "2", "5", "-3", "0.5", "a", "apple", "b", "", "", "", "TRUE", "FALSE", "=1/0", "=NA()", "=Rate*2", "=Nope*2", "=1+1"]);
  // In a round with whole columns, every sheet has 24 rows, most of them short or empty.
  let whole = false;
  const sheetOf = (name) => ({ name, cells: Array.from({ length: whole ? 24 : 1 + int(6) }, (_, r) => Array.from({ length: whole && r > 5 ? int(2) : int(6) }, cell)) });
  const col = (c) => String.fromCharCode(65 + c);
  const range = (sheet) => {
    const r1 = int(8), c1 = int(6), r2 = r1 + int(9), c2 = c1 + int(4);
    const p = sheet ? sheet + "!" : "";
    return whole && rand() < 0.3 ? `${p}${col(c1)}:${col(c2)}` : `${p}${col(c1)}${r1 + 1}:${col(c2)}${r2 + 1}`;
  };
  // A range of the same shape as `g` ("A2:C5"), somewhere else.
  const like = (g, sheet) => {
    const m = /([A-Z])(\d+):([A-Z])(\d+)$/.exec(g);
    if (!m) return g;
    const r1 = int(8) + 1, c1 = int(6);
    return `${sheet ? sheet + "!" : ""}${col(c1)}${r1}:${col(c1 + m[3].charCodeAt(0) - m[1].charCodeAt(0))}${r1 + Number(m[4]) - Number(m[2])}`;
  };
  // Not "=" or "<>": those tell an empty cell from empty text, and a padded cell is either (see criteria.test.js).
  const crit = () => any(['""', '"<>b"', '"<>a"', '">1"', '"a*"', '"=a"', "0", "1", '"<>5"', "TRUE"]);
  const sh = () => (rand() < 0.3 ? "T" : rand() < 0.5 ? "S" : "");
  const forms = [
    () => `=SUM(${range(sh())})`, () => `=COUNT(${range(sh())})`, () => `=COUNTA(${range(sh())})`,
    () => `=COUNTBLANK(${range(sh())},${range(sh())})`, () => `=CONCAT(${range(sh())})`,
    () => `=TEXTJOIN(",",${any(["TRUE", "FALSE"])},${range(sh())},"x",${range(sh())})`, () => `=TEXTJOIN("",FALSE,${range(sh())})`,
    () => `=AND(${range(sh())})`, () => `=OR(${range(sh())})`, () => `=XOR(${range(sh())})`,
    () => `=COUNTIF(${range(sh())},${crit()})`,
    () => { const g = range(sh()); return `=SUMIF(${g},${crit()},${like(g, sh())})`; },
    () => { const g = range(sh()); return `=AVERAGEIF(${g},${crit()},${like(g, sh())})`; },
    () => { const g = range(sh()); return `=COUNTIFS(${g},${crit()},${like(g, sh())},${crit()})`; },
    () => { const g = range(sh()); return `=SUMIFS(${g},${like(g, sh())},${crit()},${like(g, sh())},${crit()})`; },
    () => { const g = range(sh()); return `=SUMPRODUCT(${g},${like(g, sh())})`; },
    () => `=MATCH(${any(["1", "5", '"a"', '"a*"', "TRUE"])},${range(sh())},${any(["0", "1", "-1"])})`,
    () => `=VLOOKUP(${any(["1", "5", '"a"', '"apple"'])},${range(sh())},${1 + int(3)},${any(["TRUE", "FALSE"])})`,
    () => `=HLOOKUP(${any(["1", "5", '"a"'])},${range(sh())},${1 + int(3)},${any(["TRUE", "FALSE"])})`,
    () => `=ROWS(${range(sh())})*100+COLUMNS(${range(sh())})`, () => `=INDEX(${range(sh())},${1 + int(4)},${1 + int(3)})`,
    () => `=MAX(${range(sh())})-MIN(${range(sh())})`, () => `=LARGE(${range(sh())},1)`,
  ];
  const fails = [];
  for (let round = 0; round < 30; round++) {
    whole = round % 3 === 2;
    const S = sheetOf("S"), T = sheetOf("T");
    const F = { name: "F", cells: Array.from({ length: 100 }, () => [any(forms)()]) };
    // Formulas on S too, which ranges read.
    for (let i = 0; i < 4; i++) { const r = int(S.cells.length); S.cells[r][int(3)] = any(forms)(); }
    const stored = (sheets) => (si, r, c, rw) => (rw === "=Rate*2" ? 0.4 : undefined);
    const plain = bookOf([S, T, F]), padded = bookOf([S, T, F], 24, !whole);
    const a = Formula.createEngine(plain, { fallback: stored(plain) }), b = Formula.createEngine(padded, { fallback: stored(padded) });
    const see = (e, si, r, c) => { const v = e.value(si, r, c); return `${Formula.display(v)}:${v instanceof Formula.XlErr ? "err" : typeof v}:${e.isStored(si, r, c)}`; };
    for (let r = 0; r < 100; r++) {
      const x = see(a, 2, r, 0), y = see(b, 2, r, 0);
      if (x !== y) fails.push(`${F.cells[r][0]}: ${x} (padded: ${y})`);
    }
  }
  assert.deepEqual(fails, []);
});

/** Works out `read` in a child process held to 256 MB and `seconds`: a formula that never ends is stopped. */
function inChild(job, seconds = 20, flags = []) {
  const { spawnSync } = require("child_process");
  const r = spawnSync(process.execPath, ["--max-old-space-size=256", ...flags, require.resolve("./helpers/formula-child.js")], { input: JSON.stringify(job), timeout: seconds * 1000, encoding: "utf8" });
  assert.equal(r.signal, null, `the formulas did not end in ${seconds} s (${r.signal})`);
  assert.equal(r.status, 0, r.stderr);
  return JSON.parse(r.stdout);
}

test("a range far past the used area is walked over the used area only", () => {
  const forms = ["=SUM(S!A1:A20000000)", "=COUNTBLANK(S!A1:XFD1048576)", "=MATCH(1,S!A1:A20000000,0)", '=COUNTIF(S!B1:B20000000,"")', "=SUMPRODUCT(S!A1:A20000000,S!A1:A20000000)", '=TEXTJOIN(",",TRUE,S!A1:XFD1048576)', '=MATCH("a",S!A1:XFD1048576,0)', "=ROWS(S!A1:XFD1048576)"];
  const { shown, ms } = inChild({ sheets: [{ name: "S", cells: [["1", "a"]] }, { name: "F", cells: [forms] }], read: forms.map((_, c) => [1, 0, c]) });
  assert.deepEqual(shown, ["1", String(1048576 * 16384 - 2), "1", "19999999", "1", "1,a", "2", "1048576"]);
  assert.ok(ms < 500, `${ms} ms`);
});

test("ranges on sheets of other shapes are walked over what each holds, not the box around both", () => {
  // One row 16,384 wide and 100,000 rows of one column: about 116,000 positions, not 1,638,400,000.
  const both = ['=SUMIF(W!A1:XFD100000,">0",L!A1:XFD100000)', "=SUMPRODUCT(W!A1:XFD100000,L!A1:XFD100000)", '=COUNTIFS(W!A1:XFD100000,"",L!A1:XFD100000,"")'];
  const { shown, ms } = inChild({ sheets: [{ name: "W", fill: [1, 16384, "1"] }, { name: "L", fill: [100000, 1, "1"] }, { name: "F", cells: [both] }], read: both.map((_, c) => [2, 0, c]) });
  assert.deepEqual(shown, ["1", "1", String(100000 * 16384 - 16384 - 99999)]);
  assert.ok(ms < 2000, `${ms} ms`);
});

test("MATCH counts every position of the range, the empty ones past the used area too", () => {
  const forms = ['=MATCH("x",S!A1:D3,0)', '=MATCH("c",S!A1:D3,0)', '=MATCH("x*",S!A1:D3,0)', '=MATCH("d",S!A2:D2,1)'];
  const e = Formula.createEngine([{ name: "S", cells: [["a", "b"], ["c", "x"]] }, { name: "F", cells: [forms] }]);
  // Rows of four positions: x is the second of the second row, 4 + 2.
  assert.deepEqual(forms.map((_, c) => Formula.display(e.value(1, 0, c))), ["6", "5", "6", "1"]);
});

// ------------------------------------------------------------------ long texts

test("a text a formula makes longer than 32,767 characters is #VALUE!, at every function that makes one", () => {
  const forms = [
    ['=LEN(REPT("a",32767))', "32767"], ['=REPT("ab",16384)', "#VALUE!"], ['=LEN(REPT("ab",16383.9))', "32766"],
    ["=LEN(B1&REPT(\"x\",12767))", "32767"], ["=B1&B1", "#VALUE!"], ["=C1&C1", "#VALUE!"], ["=LEN(C1&REPT(\"x\",7767))", "32767"],
    ["=CONCAT(C1,C1)", "#VALUE!"], ["=CONCATENATE(C1,C1)", "#VALUE!"], ["=LEN(CONCAT(C1,REPT(\"x\",7767)))", "32767"],
    ['=TEXTJOIN(",",TRUE,C1,C1)', "#VALUE!"], ['=LEN(TEXTJOIN(",",TRUE,C1,REPT("x",7766)))', "32767"],
    // 39,999 separators between the empty cells of a range on a one-row sheet.
    ['=TEXTJOIN(",",FALSE,D1:D40000)', "#VALUE!"], ['=LEN(TEXTJOIN(",",FALSE,D1:D32768))', "32767"],
    ['=SUBSTITUTE(REPT("a",20000),"a","bb")', "#VALUE!"], ['=LEN(SUBSTITUTE(REPT("a",16383),"a","bb"))', "32766"],
    ['=LEN(SUBSTITUTE(C1,"x",C1,1))', "#VALUE!"],
    ['=UPPER(REPT("ß",20000))', "#VALUE!"], ['=LEN(UPPER(REPT("ß",16383)))', "32766"],
    // İ lowers to two characters.
    ['=LOWER(REPT("İ",20000))', "#VALUE!"], ['=PROPER(REPT("İ",20000))', "#VALUE!"], ['=LEN(LOWER(REPT("İ",16383)))', "32766"],
    ['=TEXT(1,REPT("0",40000))', "#VALUE!"],
    // A format that fits makes a longer text: a month's name for each mmmm, a separator for each three digits.
    ['=TEXT(0,REPT("mmmm ",6000))', "#VALUE!"], ['=LEN(TEXT(0,REPT("mmmm ",2000)))', String(2000 * 9)],
    ['=TEXT(1,"#,"&REPT("0",30000))', "#VALUE!"],
    ['=REPT("",1E+300)', ""], ['=REPT("",1E+400)', ""], ['=REPT("a",1E+400)', "#VALUE!"], ['=IFERROR(REPT("ab",100000000),"too long")', "too long"],
  ];
  const rows = [["", "x".repeat(20000), "x".repeat(25000), ""]];
  forms.forEach(([f], i) => rows.push([f]));
  const e = engineOver(rows);
  // A long text is compared by its length, never as itself.
  const brief = (t) => (t.length > 100 ? `a text of ${t.length} characters` : t);
  assert.deepEqual(forms.map((_, i) => brief(shown(e, i + 1, 0))), forms.map(([, want]) => want));
});

test("a long text from the file is not a formula's text: it reads as it is", () => {
  const e = engineOver([["x".repeat(40000), "=A1", "=LEN(A1)", "=A1&\"\""]]);
  assert.equal(e.value(0, 0, 1).length, 40000);
  assert.deepEqual([shown(e, 0, 2), shown(e, 0, 3).slice(0, 100)], ["40000", "#VALUE!"]);
});

test("REPT with a huge count makes no text: it is #VALUE! at once, in 64 MB", () => {
  const { spawnSync } = require("child_process");
  const r = spawnSync(process.execPath, ["--max-old-space-size=64", require.resolve("./helpers/formula-child.js")], {
    input: JSON.stringify({ sheets: [{ name: "S", cells: [['=REPT("ab",100000000)', '=REPT(B2,1E+15)'], ["", "abc"]] }], read: [[0, 0, 0], [0, 0, 1]] }),
    timeout: 20_000,
    encoding: "utf8",
  });
  assert.equal(r.signal, null);
  assert.equal(r.status, 0, r.stderr.slice(-300));
  assert.ok(r.stdout.length < 1000, `${r.stdout.length} characters written`);
  assert.deepEqual(JSON.parse(r.stdout).shown, ["#VALUE!", "#VALUE!"]);
});

// ------------------------------------------------------------------ deep chains

test("cells set aside for depth give what a stack deep enough gives: 400 generated workbooks, cycles, errors and stored results", () => {
  // In a child process: a mistake in the setting aside can loop for ever.
  const { spawnSync } = require("child_process");
  const r = spawnSync(process.execPath, ["--max-old-space-size=256", require.resolve("./helpers/formula-child.js")], { input: JSON.stringify({ generated: 7, rounds: 400 }), timeout: 60_000, encoding: "utf8" });
  assert.equal(r.signal, null, "the comparison did not end in 60 s");
  assert.equal(r.status, 0, r.stderr.slice(-300));
  const { fails, rounds } = JSON.parse(r.stdout);
  assert.equal(rounds, 400);
  assert.deepEqual(fails, []);
});

test("a cycle longer than the depth bound is #CIRC! in every cell, from either end", () => {
  const n = 5000;
  const cells = Array.from({ length: n }, (_, r) => [r === 0 ? `=A${n}+1` : `=A${r}+1`]);
  for (const rows of [[...Array(n).keys()], [...Array(n).keys()].reverse()]) {
    const { shown } = inChild({ sheets: [{ name: "S", cells }], read: rows.map((r) => [0, r, 0]) });
    assert.deepEqual([...new Set(shown)], ["#CIRC!"]);
  }
});

test("a run of operators is worked out left to right, the first error met first", () => {
  const forms = ["=1<2=TRUE", "=1&2&3&4", "=1/0+NA()", "=NA()+1/0", "=10-2-3-4", "=2^3^2", '="a"&1/0&NA()'];
  const e = Formula.createEngine([{ name: "S", cells: [forms] }]);
  assert.deepEqual(forms.map((_, c) => Formula.display(e.value(0, 0, c))), ["TRUE", "1234", "#DIV/0!", "#N/A", "1", "64", "#DIV/0!"]);
});

test("a formula whose tree is deeper than the engine works out shows its stored result", () => {
  // 500 percent signs: 500 levels, past the 400 a formula may have; 150 are worked out.
  const e = Formula.createEngine([{ name: "S", cells: [["=1" + "%".repeat(500), "=1E+300" + "%".repeat(150)]] }], { fallback: () => 9 });
  assert.deepEqual([Formula.display(e.value(0, 0, 0)), e.isStored(0, 0, 0), typeof e.value(0, 0, 1), e.isStored(0, 0, 1)], ["9", true, "number", false]);
});

test("a stack that runs out anyway (80 KB, a twelfth of VS Code's) is set aside as a deep chain is: every value exact, none stored", () => {
  const n = 3000;
  const cells = Array.from({ length: n }, (_, r) => [r === 0 ? "1" : `=IFERROR(A${r},0)+1`]);
  const stored = {};
  for (let r = 1; r < n; r++) stored[`=IFERROR(A${r},0)+1`] = -1;
  // From the bottom, and from the top.
  for (const rows of [[...Array(n).keys()].reverse(), [...Array(n).keys()]]) {
    const { shown, marks } = inChild({ sheets: [{ name: "S", cells }], stored, read: rows.map((r) => [0, r, 0]) }, 60, ["--stack-size=80"]);
    assert.deepEqual(shown, rows.map((r) => String(r + 1)));
    assert.ok(!marks.some(Boolean), "no cell shows its stored result");
  }
});

test("a chain set aside for depth keeps a cell the engine cannot work out as it was: its stored result, marked", () => {
  // Row 3,000 is a name the file stores 7 for; the rows below add 1 each, the rows above read them.
  const n = 6000;
  const cells = Array.from({ length: n }, (_, r) => [r === 0 ? "1" : r === 3000 ? "=Rate*2" : `=A${r}+1`]);
  const fallback = (si, r, c, raw) => (raw === "=Rate*2" ? 7 : undefined);
  const e = Formula.createEngine([{ name: "S", cells }], { fallback });
  // The stored result reads as a value: the rows below add up from 7.
  assert.deepEqual([Formula.display(e.value(0, n - 1, 0)), e.isStored(0, n - 1, 0), Formula.display(e.value(0, 3000, 0)), e.isStored(0, 3000, 0), Formula.display(e.value(0, 2999, 0))], [String(7 + n - 1 - 3000), false, "7", true, "3000"]);
  // Without a stored result the name is #NAME? to itself, and each cell reading it, down the chain, is
  // one the engine cannot work out either: #NAME? too, as none has a stored result.
  const u = Formula.createEngine([{ name: "S", cells }]);
  assert.deepEqual([Formula.display(u.value(0, n - 1, 0)), Formula.display(u.value(0, 3000, 0)), Formula.display(u.value(0, 2999, 0))], ["#NAME?", "#NAME?", "3000"]);
});

test("a formula nested 100,000 deep is not worked out: its stored result shows, at once", () => {
  const deep = ["=" + "(".repeat(100000) + "1" + ")".repeat(100000), "=" + "-".repeat(100000) + "1", "=1" + "%".repeat(100000), "=" + "ABS(".repeat(100000) + "1" + ")".repeat(100000)];
  const e = Formula.createEngine([{ name: "S", cells: [deep] }], { fallback: () => 42 });
  const t = Date.now();
  assert.deepEqual(deep.map((_, c) => [Formula.display(e.value(0, 0, c)), e.isStored(0, 0, c)]), deep.map(() => ["42", true]));
  assert.ok(Date.now() - t < 2000, `${Date.now() - t} ms`);
  // 128 levels are worked out (the sign is a level too).
  const ok = Formula.createEngine([{ name: "S", cells: [["=" + "(".repeat(128) + "1" + ")".repeat(128), "=" + "ABS(".repeat(127) + "-1" + ")".repeat(127)]] }]);
  assert.deepEqual([ok.value(0, 0, 0), ok.value(0, 0, 1)], [1, 1]);
});

test("a sum of 100,000 terms is worked out", () => {
  const e = Formula.createEngine([{ name: "S", cells: [["2", "=A1" + "+A1".repeat(99999), "=1" + "&1".repeat(1000)]] }]);
  assert.deepEqual([e.value(0, 0, 1), e.value(0, 0, 2).length], [200000, 1001]);
});

test("TEXT with more than 100 decimals shows the stored result, as a formula the engine cannot work out", () => {
  const e = Formula.createEngine([{ name: "S", cells: [['=TEXT(1,"0."&REPT("0",101))', '=LEN(TEXT(1,"0."&REPT("0",100)))']] }], { fallback: () => "kept" });
  assert.deepEqual([Formula.display(e.value(0, 0, 0)), e.isStored(0, 0, 0), e.value(0, 0, 1)], ["kept", true, 102]);
});

test("MAX and MIN of 200,000 numbers", () => {
  const cells = Array.from({ length: 200000 }, (_, r) => [String(((r * 7919) % 100003) - 50000)]);
  cells[0].push("=MAX(A1:A200000)", "=MIN(A:A)", "=MAX(A1:A200000,-0)");
  const e = Formula.createEngine([{ name: "S", cells }]);
  assert.deepEqual([e.value(0, 0, 1), e.value(0, 0, 2), e.value(0, 0, 3)], [50002, -50000, 50002]);
  const z = Formula.createEngine([{ name: "S", cells: [["=MIN(0,-0)", "=MAX(-0,0)", "=1/MIN(0,-0)", "=1/MAX(-0,0)"]] }]);
  assert.deepEqual([0, 1, 2, 3].map((c) => Formula.display(z.value(0, 0, c))), ["0", "0", "#DIV/0!", "#DIV/0!"]);
});

test("deep chains, nested formulas and a long sum need a quarter of the stack: run with --stack-size=246", () => {
  const n = 20000;
  // Each row nested 120 deep, reading the row above: the parser's and the chain's share at once.
  const nested = (r) => "=" + "ABS(".repeat(60) + "(".repeat(60) + `A${r}+1` + ")".repeat(120);
  const sheets = [
    { name: "S", cells: Array.from({ length: n }, (_, r) => [r === 0 ? "1" : `=A${r}+1`, r === 0 ? "1" : `=IFERROR(IF(B${r}>0,SUM(B${r}:B${r})+1,0),0)`]) },
    { name: "N", cells: Array.from({ length: 3000 }, (_, r) => [r === 0 ? "1" : nested(r)]) },
    { name: "L", cells: [["2", "=A1" + "+A1".repeat(99999)]] },
  ];
  const { shown } = inChild({ sheets, read: [[0, n - 1, 0], [0, n - 1, 1], [1, 2999, 0], [2, 0, 1]] }, 60, ["--stack-size=246"]);
  assert.deepEqual(shown, [String(n), String(n), "3000", "200000"]);
});

test("a chain of formulas of nested functions is counted by its functions: exact in a sixth of the stack (--stack-size=160)", () => {
  const n = 4000;
  const f = (r) => "=" + "ABS(".repeat(20) + `A${r}` + ")".repeat(20) + "+1";
  const { shown } = inChild({ sheets: [{ name: "S", cells: Array.from({ length: n }, (_, r) => [r === 0 ? "1" : f(r)]) }], read: [[0, n - 1, 0]] }, 60, ["--stack-size=160"]);
  assert.deepEqual(shown, [String(n)]);
});

test("INDEX truncates a fractional position, and a negative one is #VALUE!", () => {
  const cells = [["10", "=INDEX(A1:A5,2.5)", "=INDEX(A1:B5,3.9,1.2)", "=INDEX(A1:A5,-1)", "=INDEX(A1:A5,0.5)", "=INDEX(A1:A5,5.99)", "=INDEX(A6:E6,2.7)"], ["20"], ["30"], ["40"], ["50"], ["a", "b", "c"]];
  const e = Formula.createEngine([{ name: "S", cells }]);
  // 0.5 is 0: the whole column, which one cell cannot show here (see the next test).
  assert.deepEqual([1, 2, 3, 4, 5, 6].map((c) => e.display(0, 0, c)), ["20", "30", "#VALUE!", "#NAME?", "50", "b"]);
});

test("INDEX at a position 0 or left out: one cell gives its value; a whole row or column, or a row of a 2-D range, shows the stored result", () => {
  const cells = [
    ["1", "2", "3", "=INDEX(A1:C1,,2)", "=INDEX(A1:C1,0,3)", "=INDEX(A1:A1,0,0)", "=SUM(INDEX(A1:C2,1,0))", "=SUM(INDEX(A1:C2,0,2))", "=INDEX(A1:C2,2)", "=INDEX(A1:A2,,1)", "=INDEX(A1:C2,3,0)"],
    ["4", "5", "6"],
  ];
  const fc = {};
  cells[0].forEach((t, c) => { if (Formula.isFormula(t)) fc["0:" + c] = [t, 9208]; });
  const e = Formula.createEngine([{ name: "S", cells, fc }], { fallback: (si, r, c, rw) => (fc[r + ":" + c]?.[0] === rw ? fc[r + ":" + c][1] : undefined) });
  const shown = [3, 4, 5, 6, 7, 8, 9, 10].map((c) => e.display(0, 0, c) + (e.isStored(0, 0, c) ? "*" : ""));
  assert.deepEqual(shown, ["2", "3", "1", "9208*", "9208*", "9208*", "9208*", "#REF!"]);
});

test("INDEX of a 2-D range with one position: negative is #VALUE! and past the range #REF!, as in the other forms", () => {
  const cells = [["1", "2", "3", "=INDEX(A1:C3,-1)", "=INDEX(A1:C3,9)", "=INDEX(A1:C3,-0.5)"], ["4", "5", "6"], ["7", "8", "9"]];
  const e = Formula.createEngine([{ name: "S", cells }]);
  assert.deepEqual([3, 4, 5].map((c) => e.display(0, 0, c)), ["#VALUE!", "#REF!", "#VALUE!"]);
  assert.deepEqual([3, 4, 5].map((c) => e.isStored(0, 0, c)), [false, false, false]);
});
