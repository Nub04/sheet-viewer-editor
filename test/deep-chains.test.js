"use strict";
// Long chains of formulas (each row's balance from the row above) in the grid and through the host's
// saves: every cell is worked out, whichever end is asked for first, and none turns into #REF!.
const test = require("node:test");
const assert = require("node:assert/strict");
const XLSX = require("xlsx");
const { installDom } = require("./webview-logic-dom.js");
const { loadTs } = require("./helpers/bundle");
const h = require("./helpers/sheet-provider.js");

test.after(h.cleanup);

// A running balance: A is paid in, B paid out, C the balance: C1 =A1-B1, then C(r) =C(r-1)+A(r)-B(r).
const paidIn = (r) => (r * 7) % 13, paidOut = (r) => (r * 5) % 11;
function balances(n) {
  const out = [];
  let t = 0;
  for (let r = 0; r < n; r++) { t += paidIn(r) - paidOut(r); out.push(t); }
  return out;
}
function balanceRows(n) {
  const rows = [];
  for (let r = 0; r < n; r++) rows.push([String(paidIn(r)), String(paidOut(r)), r === 0 ? "=A1-B1" : `=C${r}+A${r + 1}-B${r + 1}`]);
  return rows;
}
// The same chain the other way: each balance from the row below, the last row's from its own cells.
function downRows(n) {
  const rows = balanceRows(n);
  for (let r = 0; r < n; r++) rows[r][2] = r === n - 1 ? `=A${n}-B${n}` : `=C${r + 2}+A${r + 1}-B${r + 1}`;
  return rows;
}
function downBalances(n) {
  const out = new Array(n);
  let t = 0;
  for (let r = n - 1; r >= 0; r--) { t += paidIn(r) - paidOut(r); out[r] = t; }
  return out;
}

// ---------------------------------------------------------------- the grid

function bootGrid(state) {
  const ids = ["grid-wrap", "grid", "tabs", "filename", "status", "search", "matches", "matlabBtn", "fx", "fname", "addRow", "addCol", "delRow", "delCol", "notice"];
  const dom = installDom({ ids, tags: { search: "input", fx: "input", matlabBtn: "button" }, state });
  window.SheetFormula = require("../media/formula.js");
  loadTs("src/webview/grid.ts");
  const $ = (id) => dom.document.getElementById(id);
  return { dom, $, init: (sheets) => dom.message({ type: "init", sheets, fileName: "f.xlsx", fileType: "xlsx" }) };
}

for (const n of [3000, 20000]) {
  for (const [shape, rows, want] of [["running balance", balanceRows, balances], ["balance from the row below", downRows, downBalances]]) {
    for (const end of ["top", "bottom"]) {
      test(`grid: a ${n}-row ${shape} shows every balance, rendered from the ${end} first`, async () => {
        // The grid restores the place it was scrolled to: the bottom rows are rendered first.
        const state = end === "bottom" ? { sel: { r: n - 1, c: 2 }, scroll: { top: n * 22, left: 0 } } : {};
        const { $, init } = bootGrid(state);
        await init([{ name: "S1", cells: rows(n), editable: true }]);
        const expect = want(n);
        const tds = [...$("grid").querySelectorAll('td[data-col="2"]')];
        assert.ok(tds.length > 10, `${tds.length} cells rendered`);
        const wrong = tds.map((td) => [Number(td.getAttribute("data-row")), td.textContent]).filter(([r, t]) => t !== String(expect[r]));
        assert.deepEqual(wrong, []);
        const rendered = tds.map((td) => Number(td.getAttribute("data-row")));
        assert.ok(end === "top" ? rendered.includes(0) : rendered.includes(n - 1), `rows ${rendered[0]} to ${rendered[rendered.length - 1]}`);
      });
    }
  }
}

// ---------------------------------------------------------------- the host's saves

/** An .xlsx of the rows, with every formula's stored result 0, so that a save has to work each out. */
function xlsxOf(rows) {
  const ws = {};
  rows.forEach((row, r) => row.forEach((v, c) => {
    const a = XLSX.utils.encode_cell({ r, c });
    ws[a] = v[0] === "=" ? { t: "n", f: v.slice(1), v: 0 } : { t: "n", v: Number(v) };
  }));
  ws["!ref"] = XLSX.utils.encode_range({ s: { r: 0, c: 0 }, e: { r: rows.length - 1, c: 2 } });
  const wb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb, ws, "S1");
  return new Uint8Array(XLSX.write(wb, { type: "array", bookType: "xlsx" }));
}

/** The C column's results in a saved workbook (SheetJS reads the stored results). */
function savedC(bytes, n, below = 0) {
  const ws = XLSX.read(bytes, { type: "array" }).Sheets.S1;
  return Array.from({ length: n }, (_, r) => { const x = ws[`C${r + 1 + below}`]; return x ? x.v : undefined; });
}
/** Close the editor and its document, so that the next one does not add to the memory held. */
const done = (s) => { s.close(); s.doc.dispose(); };
const firstWrong = (got, expect) => { const i = got.findIndex((v, r) => String(v) !== String(expect[r])); return i < 0 ? "none" : `C${i + 1}: ${got[i]}, not ${expect[i]}`; };

for (const n of [3000, 20000]) {
  for (const [shape, rows, want] of [["running balance", balanceRows, balances], ["balance from the row below", downRows, downBalances]]) {
    // In place: the edit is patched in, and formulas keep their stored results (Excel works them out
    // on opening, fullCalcOnLoad): no engine runs, and the save only has to finish.
    test(`a ${n}-row ${shape} saved in place`, async () => {
      const p = await h.open(xlsxOf(rows(n)), "chain.xlsx");
      await p.edit(0, 0, 3, "x");
      assert.equal(XLSX.read(await p.save(), { type: "array" }).Sheets.S1.D1.v, "x");
      done(p);
    });
    // A row added above makes the save write the sheet afresh (the stub answers the question about
    // it): every formula moves down a row, with its result.
    test(`a ${n}-row ${shape} rewritten: every result worked out`, async () => {
      const w = await h.open(xlsxOf(rows(n)), "chain.xlsx");
      await w.send({ type: "structural", sheet: 0, op: "addRow", index: 0 });
      assert.equal(firstWrong(savedC(await w.save(), n, 1), want(n)), "none");
      done(w);
    });
    test(`a ${n}-row ${shape} saved as .csv: every result worked out`, async () => {
      const s = await h.open(xlsxOf(rows(n)), "chain.xlsx");
      const csv = Buffer.from(await s.saveAs("chain.csv")).toString().split(/\r?\n/).filter(Boolean).map((l) => l.split(",")[2]);
      assert.equal(firstWrong(csv, want(n)), "none");
      done(s);
    });
    // SheetJS's .xlsb writer takes about 85 KB a row of three cells (546 MB at 6,000 rows), with any
    // engine: 3,000 rows, past the 2,176 a stack held before.
    if (n > 3000) continue;
    test(`a ${n}-row ${shape} saved as .xlsb: every result worked out`, async () => {
      const b = await h.open(xlsxOf(rows(n)), "chain.xlsx");
      assert.equal(firstWrong(savedC(await b.saveAs("chain.xlsb"), n), want(n)), "none");
      done(b);
    });
  }
}
