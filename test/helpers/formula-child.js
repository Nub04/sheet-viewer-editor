// Works out formulas in their own process, so that one that runs for hours, or never ends, can be
// stopped from outside (the engine is synchronous). stdin: JSON { sheets, read: [[si, r, c], ...],
// stored, maxDepth } or { generated: seed, rounds }; prints { shown: [...], marks: [...], ms } or
// { fails }. The sheets may be given as { name, fill: [rows, cols, text] } for a large block; stored
// maps a formula's text to the result the file stores for it.
const Formula = require("../../media/formula.js");

function run(job) {
  const sheets = job.sheets.map((s) => (s.fill ? { name: s.name, cells: Array.from({ length: s.fill[0] }, () => Array.from({ length: s.fill[1] }, () => s.fill[2])) } : s));
  const stored = job.stored || {};
  const fallback = (si, r, c, raw) => (Object.prototype.hasOwnProperty.call(stored, raw) ? stored[raw] : undefined);
  const e = Formula.createEngine(sheets, { fallback, maxDepth: job.maxDepth });
  const t0 = Date.now();
  const shown = job.read.map(([si, r, c]) => Formula.display(e.value(si, r, c)));
  const marks = job.read.map(([si, r, c]) => e.isStored(si, r, c));
  return { shown, marks, ms: Date.now() - t0 };
}

// Workbooks of small chains, cycles, errors and stored results, each worked out by an engine that
// sets cells aside every few calls (a small maxDepth) and by one that never does, in the same random
// order: the two must agree in every cell, its mark included.
function generated(seed, rounds) {
  let a = seed >>> 0;
  const rand = () => { a = (a + 0x6d2b79f5) >>> 0; let t = a; t = Math.imul(t ^ (t >>> 15), t | 1); t ^= t + Math.imul(t ^ (t >>> 7), t | 61); return ((t ^ (t >>> 14)) >>> 0) / 4294967296; };
  const int = (n) => Math.floor(rand() * n);
  const any = (xs) => xs[int(xs.length)];
  const fails = [];
  let asideRounds = 0;
  for (let round = 0; round < rounds; round++) {
    const rows = 8 + int(40), cols = 3;
    const ref = () => `${String.fromCharCode(65 + int(cols))}${1 + int(rows)}`;
    const cell = () => {
      const x = rand();
      if (x < 0.15) return any(["1", "2", "-1", "a", "", "TRUE"]);
      if (x < 0.25) return any(["=Rate*2", "=Nope+1", "=1/0", "=NA()"]);
      return any([
        () => `=${ref()}+1`, () => `=${ref()}+${ref()}`, () => `=SUM(${ref()}:${ref()})`, () => `=IFERROR(${ref()},5)`,
        () => `=IF(ISERROR(${ref()}),0,${ref()})`, () => `=${ref()}&"x"`, () => `=MAX(${ref()},${ref()})*2`,
        () => `=INDEX(A1:C${rows},${1 + int(rows)},${1 + int(cols)})`, () => `=COUNTIF(A1:C${rows},">0")+${ref()}`,
        // Heavier formulas, some heavier than the smallest maxDepth.
        () => `=IFERROR(IF(ISNUMBER(${ref()}),ABS(ROUND(${ref()},0)),0),-1)`, () => `=ABS(ABS(ABS(ABS(ABS(${ref()})))))+1`,
      ])();
    };
    const cells = Array.from({ length: rows }, () => Array.from({ length: cols }, cell));
    const fallback = (si, r, c, raw) => (raw === "=Rate*2" ? 7 : undefined);
    const order = Array.from({ length: rows * cols }, (_, i) => i);
    for (let i = order.length - 1; i > 0; i--) { const j = int(i + 1); [order[i], order[j]] = [order[j], order[i]]; }
    const look = (e) => order.map((i) => { const r = Math.floor(i / cols), c = i % cols; const v = e.value(0, r, c); return `${Formula.display(v)}:${v instanceof Formula.XlErr ? "e" : typeof v}:${e.isStored(0, r, c)}`; });
    const deep = look(Formula.createEngine([{ name: "S", cells }], { fallback, maxDepth: 1e9 }));
    const cap = 10 + int(30);
    const aside = look(Formula.createEngine([{ name: "S", cells }], { fallback, maxDepth: cap }));
    asideRounds++;
    for (let i = 0; i < deep.length; i++) if (deep[i] !== aside[i]) { fails.push(`round ${round} cap ${cap} cell ${order[i]}: ${aside[i]} not ${deep[i]}`); break; }
  }
  return { fails, rounds: asideRounds };
}

// stdin and stdout through fs, not process.stdin and process.stdout: making those streams takes
// more stack than some tests give the process (--stack-size=80 on macOS arm64 ran out in Node's own
// start of process.stdin, before any formula was read).
const fs = require("fs");
const job = JSON.parse(fs.readFileSync(0, "utf8"));
const out = Buffer.from(JSON.stringify(job.generated !== undefined ? generated(job.generated, job.rounds) : run(job)));
for (let at = 0; at < out.length; ) {
  try {
    at += fs.writeSync(1, out, at);
  } catch (err) {
    // A pipe that is full for now: try again.
    if (err.code !== "EAGAIN") throw err;
  }
}
