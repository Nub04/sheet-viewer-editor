// Spreadsheet grid webview. Only the visible rows and columns are in the DOM;
// spacer rows and columns stand in for the rest, so huge files scroll fast.
// The host owns the model: every edit is sent to it and becomes an undo step.

import { dateText } from "../sheet/dateText";

declare function acquireVsCodeApi(): {
  postMessage(msg: unknown): void;
  getState(): any;
  setState(state: unknown): void;
};

interface Sheet {
  name: string;
  cells: string[][];
  editable: boolean;
  note?: string;
  /** Set when the host shows only the first rows of a sheet too large for the grid: the notice that says so. */
  truncated?: string;
  fc?: Record<string, [string, unknown]>;
  /** Cells whose text is not what they hold (dates and error values): flat [row, col, value] triples, row-major. */
  kv?: number[];
  /** Each kv cell's text when the model arrived; a cell edited since is read as its new text. */
  kvTexts?: string[];
  /** Formula cells the file shows as dates: flat [row, col, kind] triples, row-major (kind as in dateText). */
  kf?: number[];
}
interface Pos {
  r: number;
  c: number;
}
interface FormulaEngine {
  value(sheet: number, row: number, col: number): unknown;
  isStored(sheet: number, row: number, col: number): boolean;
  tooLarge(sheet: number, row: number, col: number): boolean;
}
interface SheetFormulaGlobal {
  createEngine(
    sheets: Sheet[],
    opts: {
      fallback: (si: number, r: number, c: number, raw: string) => unknown;
      kept: (si: number) => { kv: number[]; texts: string[] } | null;
      date1904: boolean;
      refNames?: string[];
      storedOnly: boolean;
    },
  ): FormulaEngine;
  display(v: unknown): string;
}
declare global {
  interface Window {
    SheetFormula?: SheetFormulaGlobal;
  }
}

const vscode = acquireVsCodeApi();

const ROW_H = 22;
const HEAD_H = 22;
const ROWHEAD_W = 52;
const MIN_COL_W = 64;
const MAX_COL_W = 320;
const ROW_OVERSCAN = 12;
/** Same limit as the host (src/sheet/provider.ts): a larger paste is refused. */
const MAX_PASTE_CELLS = 1_000_000;
const COL_OVERSCAN = 4;

const wrap = document.getElementById("grid-wrap") as HTMLDivElement;
const gridEl = document.getElementById("grid") as HTMLDivElement;
const tabsEl = document.getElementById("tabs") as HTMLDivElement;
const fileNameEl = document.getElementById("filename") as HTMLSpanElement;
const statusEl = document.getElementById("status") as HTMLSpanElement;
const noticeEl = document.getElementById("notice") as HTMLDivElement;
const searchEl = document.getElementById("search") as HTMLInputElement;
const matchesEl = document.getElementById("matches") as HTMLSpanElement;
const matlabBtn = document.getElementById("matlabBtn") as HTMLButtonElement | null;
const fxInput = document.getElementById("fx") as HTMLInputElement | null;
const fxName = document.getElementById("fname") as HTMLSpanElement;

let sheets: Sheet[] = [];
let active = 0;
let fileName = "";
let fileType = "";
/** Workbook dates count days from 1904-01-01, not 1900. */
let date1904 = false;
/** The workbook's defined names spelled like a cell (see the engine's refNames). */
let refNames: string[] | undefined;
/** Selection anchor and active cell; the range spans both. */
let anchor: Pos = { r: 0, c: 0 };
let cursor: Pos = { r: 0, c: 0 };
let editing: { r: number; c: number; input: HTMLInputElement } | null = null;
let colWidths: number[] = [];
/** colLeft[i] = x offset of column i; colLeft[n] = total width. */
let colLeft: number[] = [0];
/**
 * Search hits as numbers, row * matchWidth + col, in sheet order. matchWidth is
 * the widest row when the search ran, so every hit's column is below it.
 * Numbers instead of "r:c" strings: no string per hit, none per drawn cell.
 */
let matches: number[] = [];
let matchSet = new Set<number>();
let matchWidth = 1;
let matchIndex = -1;
let dragging = false;
let lastWindow = "";
let pendingScroll: { top: number; left: number } | undefined;
let formulas = false;
let engine: FormulaEngine | null = null;

function colName(c: number): string {
  let s = "";
  for (c++; c > 0; ) {
    const m = (c - 1) % 26;
    s = String.fromCharCode(65 + m) + s;
    c = Math.floor((c - 1) / 26);
  }
  return s;
}

function sheet(): Sheet | undefined {
  return sheets[active];
}

/** What a cell shows: the formula's result for formula cells, else the raw text. */
function displayValue(r: number, c: number, raw: string): string {
  if (!formulas || typeof raw !== "string" || raw.length < 2 || raw[0] !== "=") return raw;
  if (!engine) {
    engine = window.SheetFormula!.createEngine(sheets, {
      // Use the value Excel stored for formulas the engine can't evaluate.
      fallback: (si, rr, cc, rw) => {
        const hit = sheets[si]?.fc?.[`${rr}:${cc}`];
        return hit && hit[0] === rw ? hit[1] : undefined;
      },
      kept: (si) => {
        const s = sheets[si];
        return s?.kv && s.kvTexts ? { kv: s.kv, texts: s.kvTexts } : null;
      },
      date1904,
      refNames,
      // A cut sheet: formulas would be worked out over the rows shown only, so each shows its stored result.
      storedOnly: sheets.some((s) => s.truncated !== undefined),
    });
  }
  const v = engine.value(active, r, c);
  const kind = typeof v === "number" ? dateKindAt(sheet()?.kf, r, c) : 0;
  return kind ? dateText(v as number, kind, date1904) : window.SheetFormula!.display(v);
}

const STORED_TITLE = "Stored result from the file; not recalculated here";
const LARGE_TITLE = "Stored result from the file; too large to work out here";

/** Marks a cell that shows the result the file stores, as the engine could not work it out (call after displayValue). */
function markStored(td: HTMLElement, r: number, c: number, raw: string): void {
  const stored = !!engine && formulas && typeof raw === "string" && raw[0] === "=" && engine.isStored(active, r, c);
  td.classList.toggle("stored", stored);
  if (stored) td.title = engine!.tooLarge(active, r, c) ? LARGE_TITLE : STORED_TITLE;
  else if (td.title === STORED_TITLE || td.title === LARGE_TITLE) td.title = "";
}

/** The kind of date a formula cell shows (see Sheet.kf), or 0. */
function dateKindAt(kf: number[] | undefined, r: number, c: number): number {
  if (!kf) return 0;
  let lo = 0;
  let hi = kf.length / 3 - 1;
  while (lo <= hi) {
    const mid = (lo + hi) >> 1;
    const mr = kf[mid * 3];
    const mc = kf[mid * 3 + 1];
    if (mr < r || (mr === r && mc < c)) lo = mid + 1;
    else if (mr > r || mc > c) hi = mid - 1;
    else return kf[mid * 3 + 2];
  }
  return 0;
}

/** Why the host shows this workbook read-only (a sheet too large to edit here), or undefined. */
let readOnly: string | undefined;

/** Whether the user may change sheet `s`: one with cells, in a workbook that is not read-only. */
/**
 * Set while the host hides the grid ("unshown": too large to send after edits, or a post
 * failed): the cells here are not the model's then, so nothing is edited until an init.
 */
let hidden = false;

function canEdit(s: Sheet | undefined): boolean {
  return !!s && s.editable && readOnly === undefined && !hidden;
}

/** Sends an edit to the host, unless the grid is hidden (see hidden). */
function postEdit(msg: { type: "editCell" | "paste" | "structural" } & Record<string, unknown>): void {
  if (!hidden) vscode.postMessage(msg);
}

function updateFormulaBar(): void {
  if (!fxInput) return;
  const s = sheet();
  const shows = !!(s && s.editable);
  fxName.textContent = shows ? colName(cursor.c) + (cursor.r + 1) : "";
  if (document.activeElement !== fxInput) fxInput.value = shows ? rawValue(cursor.r, cursor.c) : "";
  fxInput.disabled = !canEdit(s);
}

function rowCount(s = sheet()): number {
  return s ? s.cells.length : 0;
}

/**
 * Widest row per sheet. Scanning every row costs O(rows) and runs on every key
 * press, so the result is kept until the sheet object is replaced (each init
 * sends new ones); setLocal widens it when a write lands past the last column.
 * Code that writes cells must go through setLocal to keep it right.
 */
const colCounts = new WeakMap<Sheet, number>();

function colCount(s = sheet()): number {
  if (!s) return 0;
  let n = colCounts.get(s);
  if (n === undefined) {
    n = 1;
    for (const row of s.cells) if (row.length > n) n = row.length;
    colCounts.set(s, n);
  }
  return n;
}

function rawValue(r: number, c: number): string {
  const row = sheet()?.cells[r];
  return (row ? row[c] : undefined) ?? "";
}

function looksNumeric(s: string): boolean {
  return s !== "" && s.trim() !== "" && !isNaN(Number(s));
}

function selection() {
  return {
    r1: Math.min(anchor.r, cursor.r),
    r2: Math.max(anchor.r, cursor.r),
    c1: Math.min(anchor.c, cursor.c),
    c2: Math.max(anchor.c, cursor.c),
  };
}

/** Tell the extension which sheet is on screen: Save As .csv writes that one. */
function reportSheet(): void {
  vscode.postMessage({ type: "activeSheet", sheet: active });
}

function persist(): void {
  vscode.setState({ active, sel: { ...cursor }, scroll: { top: wrap.scrollTop, left: wrap.scrollLeft } });
}

const measureCtx = document.createElement("canvas").getContext("2d")!;

/** Size columns to their content (sampling the first 400 rows). */
function measureColumns(): void {
  const s = sheet();
  const cols = colCount(s);
  const style = getComputedStyle(document.body);
  measureCtx.font = `${style.fontSize} ${style.fontFamily}`;
  const rows = s ? s.cells : [];
  const sample = Math.min(rows.length, 400);
  colWidths = [];
  for (let c = 0; c < cols; c++) {
    let w = measureCtx.measureText(colName(c)).width;
    for (let r = 0; r < sample; r++) {
      const v = rows[r][c];
      if (v) w = Math.max(w, measureCtx.measureText(v.length > 60 ? v.slice(0, 60) : v).width);
    }
    colWidths.push(Math.round(Math.min(MAX_COL_W, Math.max(MIN_COL_W, w + 16))));
  }
  colLeft = [0];
  for (const w of colWidths) colLeft.push(colLeft[colLeft.length - 1] + w);
}

/** Index of the column containing x. */
function colAt(x: number): number {
  let lo = 0;
  let hi = colWidths.length - 1;
  while (lo < hi) {
    const mid = (lo + hi + 1) >> 1;
    if (colLeft[mid] <= x) lo = mid;
    else hi = mid - 1;
  }
  return Math.max(0, lo);
}

function showSheet(): void {
  const s = sheet();
  fileNameEl.textContent = fileName;
  renderTabs();
  lastWindow = "";
  // A truncated sheet says why itself; the other sheets of a read-only workbook give the workbook's reason.
  const notice = s ? s.truncated ?? readOnly ?? "" : "";
  noticeEl.textContent = notice;
  noticeEl.style.display = notice ? "" : "none";
  for (const id of ["addRow", "addCol", "delRow", "delCol"]) {
    const button = document.getElementById(id) as HTMLButtonElement | null;
    if (button) button.disabled = !canEdit(s);
  }
  if (!s) {
    gridEl.innerHTML = "";
    return;
  }
  if (!s.editable) {
    gridEl.innerHTML = "";
    const note = document.createElement("div");
    note.className = "note";
    note.textContent = s.note || "This item is read-only.";
    gridEl.appendChild(note);
    updateStatus();
    return;
  }
  measureColumns();
  render(true);
  updateStatus();
}

/** Draw the visible window of cells. Skipped when the window hasn't moved, unless forced. */
function render(force = false): void {
  const s = sheet();
  if (!s || !s.editable) return;
  const rows = rowCount(s);
  const cols = colWidths.length;
  const viewH = wrap.clientHeight - HEAD_H;
  const viewW = wrap.clientWidth - ROWHEAD_W;
  const r0 = Math.max(0, Math.floor(wrap.scrollTop / ROW_H) - ROW_OVERSCAN);
  const r1 = Math.min(rows, Math.ceil((wrap.scrollTop + viewH) / ROW_H) + ROW_OVERSCAN);
  const c0 = Math.max(0, colAt(wrap.scrollLeft) - COL_OVERSCAN);
  const c1 = Math.min(cols, colAt(wrap.scrollLeft + viewW) + 1 + COL_OVERSCAN);
  const key = `${r0}:${r1}:${c0}:${c1}`;
  if (!force && key === lastWindow) return;
  if (editing) commitEdit();
  lastWindow = key;

  const totalW = colLeft[cols];
  const leftPad = colLeft[c0];
  const rightPad = totalW - colLeft[c1];
  const topPad = r0 * ROW_H;
  const bottomPad = (rows - r1) * ROW_H;
  const { r1: sr1, r2: sr2, c1: sc1, c2: sc2 } = selection();
  const isRange = sr1 !== sr2 || sc1 !== sc2;

  const table = document.createElement("table");
  table.className = "sheet";
  table.style.width = `${ROWHEAD_W + totalW}px`;
  const colgroup = document.createElement("colgroup");
  const addCol = (w: number) => {
    const col = document.createElement("col");
    col.style.width = `${w}px`;
    colgroup.appendChild(col);
  };
  addCol(ROWHEAD_W);
  if (leftPad > 0) addCol(leftPad);
  for (let c = c0; c < c1; c++) addCol(colWidths[c]);
  if (rightPad > 0) addCol(rightPad);
  table.appendChild(colgroup);

  const thead = document.createElement("thead");
  const headRow = document.createElement("tr");
  const corner = document.createElement("th");
  corner.className = "corner";
  corner.title = "Select all";
  headRow.appendChild(corner);
  if (leftPad > 0) headRow.appendChild(pad("th"));
  for (let c = c0; c < c1; c++) {
    const th = document.createElement("th");
    th.className = "colhead";
    th.dataset.col = String(c);
    th.textContent = colName(c);
    if (c >= sc1 && c <= sc2) th.classList.add("head-active");
    headRow.appendChild(th);
  }
  if (rightPad > 0) headRow.appendChild(pad("th"));
  thead.appendChild(headRow);
  table.appendChild(thead);

  const tbody = document.createElement("tbody");
  const span = 1 + (leftPad > 0 ? 1 : 0) + (c1 - c0) + (rightPad > 0 ? 1 : 0);
  if (topPad > 0) tbody.appendChild(spacerRow(topPad, span));
  for (let r = r0; r < r1; r++) {
    const tr = document.createElement("tr");
    const th = document.createElement("th");
    th.className = "rowhead";
    th.dataset.row = String(r);
    th.textContent = String(r + 1);
    if (r >= sr1 && r <= sr2) th.classList.add("head-active");
    tr.appendChild(th);
    if (leftPad > 0) tr.appendChild(pad("td"));
    const row = s.cells[r];
    for (let c = c0; c < c1; c++) {
      const td = document.createElement("td");
      td.dataset.row = String(r);
      td.dataset.col = String(c);
      const raw = row && row[c] != null ? row[c] : "";
      const shown = displayValue(r, c, raw);
      td.textContent = shown;
      if (looksNumeric(shown)) td.classList.add("num");
      if (formulas && shown[0] === "#" && typeof raw === "string" && raw[0] === "=") td.classList.add("err");
      markStored(td, r, c, raw);
      if (r === cursor.r && c === cursor.c) td.classList.add("active");
      else if (isRange && r >= sr1 && r <= sr2 && c >= sc1 && c <= sc2) td.classList.add("in-range");
      if (c < matchWidth && matchSet.has(r * matchWidth + c)) td.classList.add("match");
      tr.appendChild(td);
    }
    if (rightPad > 0) tr.appendChild(pad("td"));
    tbody.appendChild(tr);
  }
  if (bottomPad > 0) tbody.appendChild(spacerRow(bottomPad, span));
  table.appendChild(tbody);
  gridEl.replaceChildren(table);
}

function pad(tag: "th" | "td"): HTMLElement {
  const el = document.createElement(tag);
  el.className = "pad";
  return el;
}

function spacerRow(height: number, span: number): HTMLTableRowElement {
  const tr = document.createElement("tr");
  tr.className = "vpad";
  const td = document.createElement("td");
  td.colSpan = span;
  td.style.height = `${height}px`;
  tr.appendChild(td);
  return tr;
}

/** A message that stays in the status bar until the next click or key press. */
let notice = "";

function showNotice(text: string): void {
  notice = text;
  statusEl.textContent = text;
}

document.addEventListener("mousedown", () => (notice = ""), true);
document.addEventListener("keydown", () => (notice = ""), true);

function updateStatus(): void {
  updateFormulaBar();
  if (notice) {
    statusEl.textContent = notice;
    return;
  }
  const s = sheet();
  if (!s) {
    statusEl.textContent = "";
    return;
  }
  if (!s.editable) {
    statusEl.textContent = "read-only";
    return;
  }
  const { r1, r2, c1, c2 } = selection();
  const where =
    r1 === r2 && c1 === c2
      ? `${colName(cursor.c)}${cursor.r + 1}`
      : `${colName(c1)}${r1 + 1}:${colName(c2)}${r2 + 1} (${r2 - r1 + 1}×${c2 - c1 + 1})`;
  statusEl.textContent = `${rowCount(s)} × ${colCount(s)}  ·  ${where}` + (readOnly === undefined ? "" : "  ·  read-only");
}

function renderTabs(): void {
  tabsEl.innerHTML = "";
  sheets.forEach((s, i) => {
    const b = document.createElement("button");
    b.className = "tab" + (i === active ? " active" : "");
    b.textContent = s.name + (canEdit(s) ? "" : " 🔒");
    b.onclick = () => {
      commitEdit();
      active = i;
      anchor = { r: 0, c: 0 };
      cursor = { r: 0, c: 0 };
      wrap.scrollTop = 0;
      wrap.scrollLeft = 0;
      runSearch();
      showSheet();
      persist();
      reportSheet();
    };
    tabsEl.appendChild(b);
  });
}

function clampPos(r: number, c: number): Pos {
  return { r: Math.max(0, Math.min(r, rowCount() - 1)), c: Math.max(0, Math.min(c, colCount() - 1)) };
}

/** Move the active cell; with `extend`, keep the anchor to grow the range. */
function select(r: number, c: number, extend = false): void {
  const s = sheet();
  if (!s || !s.editable) return;
  cursor = clampPos(r, c);
  if (!extend) anchor = { ...cursor };
  scrollIntoView(cursor.r, cursor.c);
  render();
  refreshSelection();
  updateStatus();
  persist();
}

/** Update selection classes in place, without redrawing. */
function refreshSelection(): void {
  const { r1, r2, c1, c2 } = selection();
  const isRange = r1 !== r2 || c1 !== c2;
  gridEl.querySelectorAll<HTMLElement>("td[data-row]").forEach((td) => {
    const r = Number(td.dataset.row);
    const c = Number(td.dataset.col);
    const isActive = r === cursor.r && c === cursor.c;
    td.classList.toggle("active", isActive);
    td.classList.toggle("in-range", !isActive && isRange && r >= r1 && r <= r2 && c >= c1 && c <= c2);
  });
  gridEl.querySelectorAll<HTMLElement>("th.colhead").forEach((th) => {
    const c = Number(th.dataset.col);
    th.classList.toggle("head-active", c >= c1 && c <= c2);
  });
  gridEl.querySelectorAll<HTMLElement>("th.rowhead").forEach((th) => {
    const r = Number(th.dataset.row);
    th.classList.toggle("head-active", r >= r1 && r <= r2);
  });
}

function scrollIntoView(r: number, c: number): void {
  const top = r * ROW_H;
  const viewH = wrap.clientHeight - HEAD_H;
  if (top < wrap.scrollTop) wrap.scrollTop = top;
  else if (top + ROW_H > wrap.scrollTop + viewH) wrap.scrollTop = top + ROW_H - viewH;
  const left = colLeft[c];
  const right = colLeft[c + 1] ?? left;
  const viewW = wrap.clientWidth - ROWHEAD_W;
  if (left < wrap.scrollLeft) wrap.scrollLeft = left;
  else if (right > wrap.scrollLeft + viewW) wrap.scrollLeft = right - viewW;
}

function cellEl(r: number, c: number): HTMLElement | null {
  return gridEl.querySelector(`td[data-row="${r}"][data-col="${c}"]`);
}

/** Start editing the active cell; `initial` replaces its text (typing over a cell). */
function startEdit(initial?: string): void {
  const s = sheet();
  if (!canEdit(s)) return;
  commitEdit();
  anchor = { ...cursor };
  scrollIntoView(cursor.r, cursor.c);
  render();
  refreshSelection();
  const td = cellEl(cursor.r, cursor.c);
  if (!td) return;
  const input = document.createElement("input");
  input.className = "cell-input";
  input.value = initial ?? rawValue(cursor.r, cursor.c);
  td.textContent = "";
  td.appendChild(input);
  input.focus();
  if (initial == null) input.select();
  editing = { r: cursor.r, c: cursor.c, input };
  input.addEventListener("keydown", onEditKey);
  input.addEventListener("blur", () => commitEdit());
}

function onEditKey(ev: KeyboardEvent): void {
  if (ev.key === "Enter") {
    ev.preventDefault();
    commitEdit();
    select(cursor.r + (ev.shiftKey ? -1 : 1), cursor.c);
  } else if (ev.key === "Tab") {
    ev.preventDefault();
    commitEdit();
    select(cursor.r, cursor.c + (ev.shiftKey ? -1 : 1));
  } else if (ev.key === "Escape") {
    ev.preventDefault();
    const was = editing;
    editing = null;
    if (was) {
      const td = cellEl(was.r, was.c);
      if (td) td.textContent = displayValue(was.r, was.c, rawValue(was.r, was.c));
    }
    layoutAfterEdit();
  }
  ev.stopPropagation();
}

/** Write a value into the local copy of the sheet (the host gets its own message). */
function setLocal(r: number, c: number, value: string, s: Sheet = sheet()!): void {
  engine = null;
  while (s.cells.length <= r) s.cells.push([]);
  while (s.cells[r].length <= c) s.cells[r].push("");
  s.cells[r][c] = value;
  const cols = colCounts.get(s);
  if (cols !== undefined && c + 1 > cols) colCounts.set(s, c + 1);
}

function commitEdit(): void {
  if (!editing) return;
  const { r, c, input } = editing;
  editing = null;
  const value = input.value;
  const before = rawValue(r, c);
  setLocal(r, c, value);
  const td = cellEl(r, c);
  if (td) {
    td.textContent = displayValue(r, c, value);
    td.classList.toggle("num", looksNumeric(displayValue(r, c, value)));
    markStored(td, r, c, value);
  }
  if (before !== value) postEdit({ type: "editCell", sheet: active, row: r, col: c, value });
  // Other formula cells may depend on this one.
  if (formulas && before !== value) render(true);
  layoutAfterEdit();
}

function pasteBlock(r: number, c: number, values: string[][]): void {
  if (!canEdit(sheet())) return;
  for (let i = 0; i < values.length; i++) for (let j = 0; j < values[i].length; j++) setLocal(r + i, c + j, values[i][j]);
  postEdit({ type: "paste", sheet: active, row: r, col: c, values });
  render(true);
}

/**
 * The host refuses a paste of more than MAX_PASTE_CELLS cells (clearing is a paste
 * of blanks). Applying it here anyway would leave the view out of step with the file.
 */
function refuseLargePaste(cells: number, what: string): boolean {
  if (cells <= MAX_PASTE_CELLS) return false;
  statusEl.textContent = `${what} too large: ${cells.toLocaleString()} cells (limit ${MAX_PASTE_CELLS.toLocaleString()}).`;
  return true;
}

function clearSelection(): void {
  if (!canEdit(sheet())) return;
  const { r1, r2, c1, c2 } = selection();
  if (refuseLargePaste((r2 - r1 + 1) * (c2 - c1 + 1), "Selection")) return;
  const blank: string[][] = [];
  for (let r = r1; r <= r2; r++) blank.push(new Array(c2 - c1 + 1).fill(""));
  pasteBlock(r1, c1, blank);
}

/** The selection as tab-separated text, quoting fields the way Excel does. */
function selectionAsTsv(): string {
  const { r1, r2, c1, c2 } = selection();
  const lines: string[] = [];
  for (let r = r1; r <= r2; r++) {
    const fields: string[] = [];
    for (let c = c1; c <= c2; c++) {
      const v = rawValue(r, c);
      fields.push(/[\t\n\r"]/.test(v) ? `"${v.replace(/"/g, '""')}"` : v);
    }
    lines.push(fields.join("\t"));
  }
  return lines.join("\n");
}

function parseTsv(text: string): string[][] {
  const rows: string[][] = [];
  let row: string[] = [];
  let field = "";
  let i = 0;
  let inQuotes = false;
  let atStart = true;
  const s = text.replace(/\r\n?/g, "\n").replace(/\n$/, "");
  while (i < s.length) {
    const ch = s[i];
    if (inQuotes) {
      if (ch === '"' && s[i + 1] === '"') {
        field += '"';
        i += 2;
        continue;
      }
      if (ch === '"') {
        inQuotes = false;
        i++;
        continue;
      }
      field += ch;
      i++;
      continue;
    }
    if (ch === '"' && atStart) {
      inQuotes = true;
      atStart = false;
      i++;
      continue;
    }
    if (ch === "\t") {
      row.push(field);
      field = "";
      atStart = true;
      i++;
      continue;
    }
    if (ch === "\n") {
      row.push(field);
      rows.push(row);
      row = [];
      field = "";
      atStart = true;
      i++;
      continue;
    }
    field += ch;
    atStart = false;
    i++;
  }
  row.push(field);
  rows.push(row);
  return rows;
}

function runSearch(): void {
  const q = searchEl.value.toLowerCase();
  matches = [];
  matchSet = new Set();
  matchIndex = -1;
  const s = sheet();
  if (q && s && s.editable) {
    let width = 1;
    for (const row of s.cells) if (row.length > width) width = row.length;
    matchWidth = width;
    for (let r = 0; r < s.cells.length; r++) {
      const row = s.cells[r];
      for (let c = 0; c < row.length; c++) {
        const v = row[c];
        if (v && v.toLowerCase().includes(q)) {
          const key = r * width + c;
          matches.push(key);
          matchSet.add(key);
        }
      }
    }
  }
  matchesEl.textContent = q ? (matches.length ? `${matches.length} found` : "no matches") : "";
  // The marks changed, so the next render must redraw even if the visible window did not.
  lastWindow = "";
}

function stepMatch(dir: number): void {
  if (!matches.length) return;
  matchIndex = (matchIndex + dir + matches.length) % matches.length;
  const key = matches[matchIndex];
  const c = key % matchWidth;
  const r = (key - c) / matchWidth;
  matchesEl.textContent = `${matchIndex + 1}/${matches.length}`;
  select(r, c);
}

let searchTimer: number | undefined;
searchEl.addEventListener("input", () => {
  clearTimeout(searchTimer);
  searchTimer = window.setTimeout(() => {
    runSearch();
    if (matches.length) stepMatch(1);
    else render(true);
  }, 120);
});
searchEl.addEventListener("keydown", (ev) => {
  if (ev.key === "Enter") {
    ev.preventDefault();
    stepMatch(ev.shiftKey ? -1 : 1);
  } else if (ev.key === "Escape") {
    searchEl.value = "";
    runSearch();
    render(true);
    wrap.focus();
  }
  ev.stopPropagation();
});

/**
 * The cell the formula bar edits, fixed when it gains focus (header clicks move the
 * cursor before it blurs). The sheet is also known by name, since an init (a revert,
 * an undone sheet insert) can move or remove it while the user types.
 */
let fxTarget: { sheet: number; name: string; r: number; c: number; start: string } | null = null;

/** Write the formula bar's text into its cell, if it changed. Leaving the bar commits, like Excel. */
function commitFormulaBar(): void {
  const target = fxTarget;
  if (!fxInput || !target) return;
  const value = fxInput.value;
  const index = sheets[target.sheet]?.name === target.name ? target.sheet : sheets.findIndex((x) => x.name === target.name);
  const s = sheets[index];
  if (!s) {
    if (value !== target.start) showNotice(`Edit discarded: the sheet "${target.name}" was removed.`);
    return;
  }
  if (!canEdit(s) || (s.cells[target.r]?.[target.c] ?? "") === value) return;
  setLocal(target.r, target.c, value, s);
  postEdit({ type: "editCell", sheet: index, row: target.r, col: target.c, value });
  if (index === active) render(true);
}

if (fxInput) {
  fxInput.addEventListener("focus", () => {
    const name = sheet()?.name ?? "";
    fxTarget = { sheet: active, name, r: cursor.r, c: cursor.c, start: fxInput.value };
  });
  fxInput.addEventListener("keydown", (ev) => {
    if (ev.key === "Enter") {
      ev.preventDefault();
      commitFormulaBar();
      fxTarget = null;
      wrap.focus({ preventScroll: true });
      updateStatus();
    } else if (ev.key === "Escape") {
      ev.preventDefault();
      // Escape is the only way to leave the bar without saving.
      fxTarget = null;
      fxInput.value = rawValue(cursor.r, cursor.c);
      wrap.focus({ preventScroll: true });
    }
    ev.stopPropagation();
  });
  fxInput.addEventListener("blur", () => {
    commitFormulaBar();
    fxTarget = null;
    fxInput.value = rawValue(cursor.r, cursor.c);
  });
}

wrap.tabIndex = 0;
wrap.addEventListener("scroll", () => {
  render();
  persist();
});
window.addEventListener("resize", () => render(true));

gridEl.addEventListener("mousedown", (ev) => {
  const target = ev.target as HTMLElement;
  if (target.closest("input")) return;
  const s = sheet();
  if (!s || !s.editable) return;
  if (target.closest("th.corner")) {
    commitEdit();
    anchor = { r: 0, c: 0 };
    cursor = { r: rowCount() - 1, c: colCount() - 1 };
    refreshSelection();
    updateStatus();
    return;
  }
  const colHead = target.closest<HTMLElement>("th.colhead");
  if (colHead) {
    commitEdit();
    const c = Number(colHead.dataset.col);
    if (!ev.shiftKey) anchor = { r: 0, c };
    cursor = { r: rowCount() - 1, c };
    refreshSelection();
    updateStatus();
    return;
  }
  const rowHead = target.closest<HTMLElement>("th.rowhead");
  if (rowHead) {
    commitEdit();
    const r = Number(rowHead.dataset.row);
    if (!ev.shiftKey) anchor = { r, c: 0 };
    cursor = { r, c: colCount() - 1 };
    refreshSelection();
    updateStatus();
    return;
  }
  const td = target.closest<HTMLElement>("td[data-row]");
  if (td) {
    commitEdit();
    wrap.focus({ preventScroll: true });
    select(Number(td.dataset.row), Number(td.dataset.col), ev.shiftKey);
    dragging = true;
    ev.preventDefault();
  }
});
gridEl.addEventListener("mouseover", (ev) => {
  if (!dragging) return;
  const td = (ev.target as HTMLElement).closest<HTMLElement>("td[data-row]");
  if (td) select(Number(td.dataset.row), Number(td.dataset.col), true);
});
window.addEventListener("mouseup", () => {
  dragging = false;
});
gridEl.addEventListener("dblclick", (ev) => {
  const td = (ev.target as HTMLElement).closest<HTMLElement>("td[data-row]");
  if (td) {
    select(Number(td.dataset.row), Number(td.dataset.col));
    startEdit();
  }
});

/** Keyboard handling applies only when focus is on the grid, not an input. */
function gridHasFocus(): boolean {
  return !editing && document.activeElement !== searchEl && document.activeElement !== fxInput;
}

document.addEventListener("keydown", (ev) => {
  if (hidden || !gridHasFocus()) return;
  const s = sheet();
  if (!s || !s.editable) return;
  const mod = ev.ctrlKey || ev.metaKey;
  const page = Math.max(1, Math.floor((wrap.clientHeight - HEAD_H) / ROW_H) - 1);
  const move = (dr: number, dc: number) => {
    ev.preventDefault();
    select(cursor.r + dr, cursor.c + dc, ev.shiftKey);
  };
  switch (ev.key) {
    case "ArrowUp":
      return move(mod ? -cursor.r : -1, 0);
    case "ArrowDown":
      return move(mod ? rowCount() - 1 - cursor.r : 1, 0);
    case "ArrowLeft":
      return mod ? move(0, -cursor.c) : move(0, -1);
    case "ArrowRight":
      return mod ? move(0, colCount() - 1 - cursor.c) : move(0, 1);
    case "PageUp":
      return move(-page, 0);
    case "PageDown":
      return move(page, 0);
    case "Home":
      return move(mod ? -cursor.r : 0, -cursor.c);
    case "End":
      return move(mod ? rowCount() - 1 - cursor.r : 0, colCount() - 1 - cursor.c);
    case "Tab":
      ev.preventDefault();
      select(cursor.r, cursor.c + (ev.shiftKey ? -1 : 1));
      return;
    case "Enter":
    case "F2":
      ev.preventDefault();
      startEdit();
      return;
    case "Backspace":
    case "Delete":
      ev.preventDefault();
      clearSelection();
      return;
  }
  if (mod && (ev.key === "a" || ev.key === "A")) {
    ev.preventDefault();
    anchor = { r: 0, c: 0 };
    cursor = { r: rowCount() - 1, c: colCount() - 1 };
    refreshSelection();
    updateStatus();
    return;
  }
  if (mod && (ev.key === "f" || ev.key === "F")) {
    ev.preventDefault();
    searchEl.focus();
    searchEl.select();
    return;
  }
  // Typing a character starts editing with that character.
  if (ev.key.length === 1 && !mod && !ev.altKey) {
    ev.preventDefault();
    startEdit(ev.key);
  }
});

document.addEventListener("copy", (ev) => {
  if (!gridHasFocus()) return;
  const s = sheet();
  if (!s || !s.editable) return;
  ev.clipboardData?.setData("text/plain", selectionAsTsv());
  ev.preventDefault();
});
document.addEventListener("cut", (ev) => {
  if (!gridHasFocus()) return;
  const s = sheet();
  if (!canEdit(s)) return;
  ev.clipboardData?.setData("text/plain", selectionAsTsv());
  ev.preventDefault();
  clearSelection();
});
document.addEventListener("paste", (ev) => {
  if (!gridHasFocus()) return;
  const s = sheet();
  if (!canEdit(s)) return;
  const text = ev.clipboardData?.getData("text/plain");
  if (text == null) return;
  ev.preventDefault();
  const block = parseTsv(text);
  // Widest row and cell count by loop: spreading a 300,000-row block into Math.max overflows the stack.
  let widest = 0;
  let cells = 0;
  for (const row of block) {
    if (row.length > widest) widest = row.length;
    cells += row.length;
  }
  if (refuseLargePaste(cells, "Paste")) return;
  const { r1, c1 } = selection();
  pasteBlock(r1, c1, block);
  anchor = { r: r1, c: c1 };
  cursor = clampPos(r1 + block.length - 1, c1 + widest - 1);
  render(true);
  updateStatus();
});

function structural(op: "addRow" | "addCol" | "delRow" | "delCol"): void {
  const s = sheet();
  if (!canEdit(s)) return;
  commitEdit();
  const index = op === "addRow" ? cursor.r + 1 : op === "addCol" ? cursor.c + 1 : op === "delRow" ? cursor.r : cursor.c;
  postEdit({ type: "structural", sheet: active, op, index });
}
document.getElementById("addRow")!.onclick = () => structural("addRow");
document.getElementById("addCol")!.onclick = () => structural("addCol");
document.getElementById("delRow")!.onclick = () => structural("delRow");
document.getElementById("delCol")!.onclick = () => structural("delCol");
if (matlabBtn) {
  matlabBtn.onclick = () => {
    commitEdit();
    vscode.postMessage({ type: "openInMatlab" });
  };
}

// A cell being typed into survives an init (menu undo or redo, revert): this
// listener runs before the init handler and keeps the text, the one after it
// reopens the editor if the cell still exists. Escape still cancels, Enter commits.
let editAcrossInit: { sheet: number; r: number; c: number; value: string; caret: number | null } | null = null;
window.addEventListener("message", (ev) => {
  if (ev.data?.type !== "init" || !editing) return;
  const { r, c, input } = editing;
  editAcrossInit = { sheet: active, r, c, value: input.value, caret: input.selectionStart };
  editing = null;
});

// The file was not read (refused, unreadable, or its read cancelled), or its grid could not be
// sent: the reason shows in place of the grid, with Read Again when the host offers it. An init
// puts the grid back.
const unshownText = document.getElementById("unshownText") as HTMLParagraphElement | null;
const readAgainBtn = document.getElementById("readAgain") as HTMLButtonElement | null;
if (readAgainBtn) {
  readAgainBtn.onclick = () => {
    readAgainBtn.disabled = true;
    vscode.postMessage({ type: "readAgain" });
  };
}
window.addEventListener("message", (ev) => {
  const msg = ev.data;
  if (msg?.type === "unshown") {
    if (unshownText) unshownText.textContent = typeof msg.message === "string" ? msg.message : "";
    if (readAgainBtn) {
      readAgainBtn.style.display = msg.readAgain === true ? "" : "none";
      readAgainBtn.disabled = false;
    }
    document.body.classList.add("unshown");
    // An edit in progress is dropped, not sent when it closes: the host would not take it.
    hidden = true;
    editing = null;
    fxTarget = null;
  } else if (msg?.type === "init") {
    hidden = false;
    document.body.classList.remove("unshown");
  }
});

window.addEventListener("message", (ev) => {
  const msg = ev.data;
  if (!msg || msg.type !== "init") return;
  const saved = vscode.getState() || {};
  const first = sheets.length === 0;
  const want = first ? saved.active ?? 0 : active;
  sheets = msg.sheets;
  for (const s of sheets) {
    if (!Array.isArray(s.kv)) continue;
    const kv = s.kv;
    // References to the cells' own strings, not copies.
    s.kvTexts = new Array(kv.length / 3);
    for (let i = 0; i < kv.length; i += 3) s.kvTexts[i / 3] = s.cells[kv[i]]?.[kv[i + 1]];
  }
  engine = null;
  fileName = msg.fileName || "";
  fileType = msg.fileType || "";
  date1904 = msg.date1904 === true;
  refNames = Array.isArray(msg.refNames) ? msg.refNames.filter((n: unknown) => typeof n === "string") : undefined;
  readOnly = typeof msg.readOnly === "string" ? msg.readOnly : undefined;
  // CSV, TSV and .mat keep "=" as plain text.
  formulas = !["csv", "tsv", "mat"].includes(fileType) && !!window.SheetFormula;
  active = Math.max(0, Math.min(want, sheets.length - 1));
  reportSheet();
  const sel = first ? saved.sel || { r: 0, c: 0 } : cursor;
  editing = null;
  if (first && saved.scroll) pendingScroll = saved.scroll;
  if (matlabBtn) matlabBtn.style.display = fileType === "mat" ? "" : "none";
  runSearch();
  cursor = clampPos(sel.r, sel.c);
  if (anchor.r >= rowCount() || anchor.c >= colCount() || first) anchor = { ...cursor };
  showSheet();
  if (pendingScroll) {
    wrap.scrollTop = pendingScroll.top;
    wrap.scrollLeft = pendingScroll.left;
    pendingScroll = undefined;
    render(true);
  } else {
    scrollIntoView(cursor.r, cursor.c);
    render(true);
  }
  updateStatus();
});

window.addEventListener("message", (ev) => {
  if (ev.data?.type !== "init" || !editAcrossInit) return;
  const kept = editAcrossInit;
  editAcrossInit = null;
  const s = sheet();
  if (!canEdit(s) || active !== kept.sheet || kept.r >= rowCount() || kept.c >= colWidths.length) return;
  cursor = { r: kept.r, c: kept.c };
  startEdit(kept.value);
  const input = editing?.input;
  if (input && kept.caret != null) input.setSelectionRange(kept.caret, kept.caret);
});

/**
 * Layout a cells diff could not do while a cell was being typed into: "render"
 * draws rows that arrived, "measure" also sizes a column that arrived.
 */
let pendingLayout: "render" | "measure" | null = null;

/** Once the edit closes, draw what a cells diff left for later. */
function layoutAfterEdit(): void {
  const pending = pendingLayout;
  if (!pending) return;
  pendingLayout = null;
  // Not now: commitEdit can run inside render(), which is still drawing the old window.
  queueMicrotask(() => {
    if (editing) {
      pendingLayout = pendingLayout === "measure" ? "measure" : pending;
      return;
    }
    if (pending === "measure") showSheet();
    else render(true);
  });
}

// Undo or redo of a cell edit: the host sends only the changed cells
// ({type:"cells", sheet, updates:[[row, col, value], ...]}), not the whole model.
window.addEventListener("message", (ev) => {
  const msg = ev.data;
  if (!msg || msg.type !== "cells" || !Array.isArray(msg.updates)) return;
  const s = sheets[msg.sheet];
  if (!s) return;
  const applied: [number, number][] = [];
  for (const u of msg.updates) {
    const ok = Array.isArray(u) && Number.isInteger(u[0]) && Number.isInteger(u[1]) && u[0] >= 0 && u[1] >= 0;
    if (!ok || typeof u[2] !== "string") continue;
    setLocal(u[0], u[1], u[2], s);
    applied.push([u[0], u[1]]);
  }
  engine = null;
  if (msg.sheet !== active || applied.length === 0) return;
  if (searchEl.value) runSearch();
  if (editing) {
    // A full render would commit the cell being typed into; refresh the others in place:
    // the changed cells and every formula on screen, since formulas may depend on them.
    const changed = new Set(applied.map(([r, c]) => `${r}:${c}`));
    const at = editing;
    gridEl.querySelectorAll<HTMLElement>("td[data-row]").forEach((td) => {
      const r = Number(td.dataset.row);
      const c = Number(td.dataset.col);
      if (r === at.r && c === at.c) return;
      const raw = rawValue(r, c);
      if (!changed.has(`${r}:${c}`) && !(formulas && raw[0] === "=")) return;
      const shown = displayValue(r, c, raw);
      td.textContent = shown;
      td.classList.toggle("num", looksNumeric(shown));
      markStored(td, r, c, raw);
    });
    // Rows and columns that are not drawn yet are laid out when the edit closes.
    const measure = pendingLayout === "measure" || applied.some(([, c]) => c >= colWidths.length);
    pendingLayout = measure ? "measure" : "render";
  } else if (applied.some(([, c]) => c >= colWidths.length)) {
    showSheet(); // a new column: measure the columns again
  } else {
    render(true);
  }
  updateFormulaBar();
  updateStatus();
});

vscode.postMessage({ type: "ready" });

export {};
