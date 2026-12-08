// Works out formulas in their own process, so that one that runs for hours can be stopped from
// outside (the engine is synchronous). stdin: JSON { sheets, read: [[si, r, c], ...], opts }; prints
// { shown: [...], ms }. The sheets may be given as { name, fill: [rows, cols, text] } for a large block.
const Formula = require("../../media/formula.js");
const chunks = [];
process.stdin.on("data", (c) => chunks.push(c));
process.stdin.on("end", () => {
  const job = JSON.parse(Buffer.concat(chunks).toString());
  const sheets = job.sheets.map((s) => (s.fill ? { name: s.name, cells: Array.from({ length: s.fill[0] }, () => Array.from({ length: s.fill[1] }, () => s.fill[2])) } : s));
  const e = Formula.createEngine(sheets, job.opts || {});
  const t0 = Date.now();
  const shown = job.read.map(([si, r, c]) => Formula.display(e.value(si, r, c)));
  process.stdout.write(JSON.stringify({ shown, ms: Date.now() - t0 }));
});
