// Reading a workbook with SheetJS: .xlsx, .xlsm, .xlsb, .xls, .ods, and the package inside an
// .xlsx/.xlsm backup. This runs only in the child process of workbookReader.ts, which has a heap
// limit and a time limit (see READ_HEAP_MAX_MB): the extension host never calls XLSX.read (fix
// round 2 of the security review of 2026-12-06). workbook.ts's parseModel starts the child.
import * as XLSX from "xlsx";
import { zipSync, Zippable } from "fflate";
import { unzipSync } from "../zipGuard";
import { SheetLayout, carriageReturnTexts, readParts, readSheetLayout, sharedFormulaTexts, valuelessFormulaTexts } from "./xlsxPatch";
import {
  DateTexts,
  DefinedName,
  FileType,
  LibraryFileType,
  Model,
  RowCap,
  Sheet,
  gridShape,
  XlsxSource,
  cellText,
  dateKind,
  gridOf,
  withPrototypeGuard,
} from "./workbook";
import { checkWorkbookZip, readsAsZip } from "./workbookZip";
import {
  FORMULA_CELL_WEIGHT,
  MAX_DEFINED_NAMES,
  MAX_FORMULA_CHARS,
  MAX_PART_NAME,
  MAX_POST_CHARS,
  MAX_SHEET_CELLS,
  MAX_WORKBOOK_CELLS,
  MAX_WORKBOOK_FORMULAS,
  MAX_WORKBOOK_ROWS,
  MAX_WORKBOOK_SHEETS,
  countText,
} from "./limits";

/** The model of a workbook SheetJS reads. Throws with a message for the user when it cannot. */
export function readWorkbook(bytes: Uint8Array, fileType: LibraryFileType, bounds: Partial<ReadBounds> = {}): Model {
  return withPrototypeGuard(() => read(bytes, fileType, { ...READ_BOUNDS, ...bounds }));
}

/**
 * The bounds on what a file can make the reader send (see limits.ts): cells, rows, formulas and their
 * characters for all the sheets of a workbook, defined names, and the characters of the grid's
 * message. Tests pass lower ones.
 */
export interface ReadBounds {
  cells: number;
  rows: number;
  formulas: number;
  formulaChars: number;
  names: number;
  postChars: number;
}

/** For tests: the grids the reader has built since it was loaded, their cells, and the rows formulasPassAt has visited. */
export const readCounts = { grids: 0, cells: 0, formulaRows: 0 };

export const READ_BOUNDS: Readonly<ReadBounds> = {
  cells: MAX_WORKBOOK_CELLS,
  rows: MAX_WORKBOOK_ROWS,
  formulas: MAX_WORKBOOK_FORMULAS,
  formulaChars: MAX_FORMULA_CHARS,
  names: MAX_DEFINED_NAMES,
  postChars: MAX_POST_CHARS,
};

/** The row bound of a sheet when the sheets before it left `left` of `bounds.rows` (see RowCap). */
function rowsCap(left: number, bounds: ReadBounds): RowCap {
  const most = `the grid holds at most ${countText(bounds.rows)} rows for all the sheets of a workbook`;
  return {
    rows: left,
    why: left < bounds.rows ? `${most}, and the sheets before this one take ${countText(bounds.rows - left)}` : most,
    none: (usedRows) => `it holds ${countText(usedRows)} row${usedRows === 1 ? "" : "s"}, and ${most}, which the sheets before this one take`,
  };
}

/** Which of the bounds formulas count against a row passed first (see formulasPassAt). */
type FormulaBound = "formulas" | "chars" | "cells";

/** How a cut sheet's notice names `bound`; readOnlyReason reads it back from the notice. */
const FORMULA_BOUND_WORDS: Record<FormulaBound, string> = { formulas: "formulas", chars: "characters of formula text", cells: "cells" };

/**
 * The bound of a sheet whose formulas pass what is left of the formula bounds at row `rows`,
 * `bound` being the one passed. `alone`: the sheet is cut at its first row, and that row passes
 * the bounds alone, whatever the sheets before take.
 */
function formulasCap(rows: number, bounds: ReadBounds, alone: boolean, bound: FormulaBound): RowCap {
  const most =
    `its formulas pass what the grid holds for all the sheets of a workbook: at most ${countText(bounds.formulas)} formulas, ` +
    `${countText(bounds.formulaChars)} characters of formula text, and ${countText(bounds.cells)} cells with each formula cell counted as ${FORMULA_CELL_WEIGHT}`;
  return {
    rows,
    why: most,
    none: () =>
      alone
        ? `the formulas of its first row alone pass what the grid holds for all the sheets of a workbook${most.slice(most.indexOf(":"))}`
        : `${most}, and its first row does not fit in the ${FORMULA_BOUND_WORDS[bound]} the sheets before this one leave`,
  };
}

/** What is left of the bounds a sheet's formulas count against (see formulasPassAt). */
interface FormulaRoom {
  /** Cells, with each formula cell counted as FORMULA_CELL_WEIGHT. */
  cells: number;
  formulas: number;
  chars: number;
}

/**
 * The formulas of a sheet within its grid of `rows` by `width`, counted per row before the grid
 * is built: the cells of `data` with a formula, and the shared formulas' texts read from the
 * XML (`shared`, by "row:column"), which take the place of SheetJS's text for those cells.
 * Gives the first row at which they pass `room` (what is left), or -1 when they do not,
 * whether that row alone passes `whole` (the bounds), and what the rows kept take of it.
 */
function formulasPassAt(
  data: (XLSX.CellObject | undefined)[][],
  shared: Map<string, string> | undefined,
  rows: number,
  width: number,
  room: FormulaRoom,
  whole: FormulaRoom,
): { at: number; alone: boolean; bound: FormulaBound; formulas: number; chars: number } {
  // The rows that hold a formula, with their count and characters. Keys, not indexes: the rows
  // are sparse arrays, and a walk over every index would take as long as the range claims.
  // SheetJS keeps a cell of row 0 ("A0", or <row r="0">) at key "-1": not a row of the grid,
  // so not counted (a walk over indexes from 0 never met it).
  const count = new Map<number, number>();
  const length = new Map<number, number>();
  const add = (r: number, n: number) => {
    count.set(r, (count.get(r) ?? 0) + 1);
    length.set(r, (length.get(r) ?? 0) + n);
  };
  for (const rk in data) {
    const r = Number(rk);
    if (!(r >= 0 && r < rows)) continue;
    readCounts.formulaRows++;
    const row = data[r];
    for (const ck in row) {
      const c = Number(ck);
      if (!(c >= 0 && c < width)) continue;
      const f = row[c]?.f;
      if (f == null || f === "" || shared?.has(`${r}:${c}`)) continue;
      add(r, String(f).length);
    }
  }
  for (const [key, text] of shared ?? []) {
    const at = key.indexOf(":");
    const r = Number(key.slice(0, at));
    const c = Number(key.slice(at + 1));
    if (r >= 0 && r < rows && c >= 0 && c < width) add(r, text.length);
  }
  if (count.size === 0) return { at: -1, alone: false, bound: "formulas", formulas: 0, chars: 0 };
  let n = 0;
  let chars = 0;
  // The first row, from `from` on, at which the rows alone pass the cells left with `n` formulas
  // taken: (r + 1) * width + n * (weight - 1) > room.cells. Rows with no formula only add width.
  const cellsPassFrom = (from: number): number => (width > 0 ? Math.max(from, Math.floor((room.cells - n * (FORMULA_CELL_WEIGHT - 1)) / width)) : Infinity);
  let next = 0;
  for (const r of [...count.keys()].sort((x, y) => x - y)) {
    const between = cellsPassFrom(next);
    if (between < r) return { at: between, alone: false, bound: "cells", formulas: n, chars };
    const k = count.get(r)!;
    const len = length.get(r)!;
    const bound: FormulaBound | undefined =
      n + k > room.formulas ? "formulas" : chars + len > room.chars ? "chars" : (r + 1) * width + (n + k) * (FORMULA_CELL_WEIGHT - 1) > room.cells ? "cells" : undefined;
    if (bound) {
      // Whether the row passes the bounds alone, with nothing taken before it.
      const alone = k > whole.formulas || len > whole.chars || width + k * (FORMULA_CELL_WEIGHT - 1) > whole.cells;
      return { at: r, alone, bound, formulas: n, chars };
    }
    n += k;
    chars += len;
    next = r + 1;
  }
  const after = cellsPassFrom(next);
  if (after < rows) return { at: after, alone: false, bound: "cells", formulas: n, chars };
  return { at: -1, alone: false, bound: "formulas", formulas: n, chars };
}

/**
 * Excel writes newer functions with a prefix (`_xlfn.CONCAT`) and LET/LAMBDA
 * parameters with `_xlpm.`; the grid shows the plain names. storedFormula()
 * puts the prefixes back when a formula is saved.
 */
function cleanFormula(f: unknown): string {
  return String(f).replace(/_xlfn\.|_xlws\.|_xlpm\./g, "");
}

/** Read the sheet layout of an .xlsx/.xlsm, or say why it cannot be read. */
function readLayout(bytes: Uint8Array, fileType: FileType): { layout?: SheetLayout; error?: string } {
  if (fileType !== "xlsx" && fileType !== "xlsm") return {};
  try {
    return { layout: readSheetLayout(bytes) };
  } catch (err) {
    return { error: err instanceof Error ? err.message : String(err) };
  }
}

/**
 * An .ods with the paragraph text of its content.xml spelled so SheetJS's reader takes it as
 * it is. That reader decodes Excel's "_xHHHH_" escapes, which .ods does not
 * have ("_x0041_" would read as "A"), and trims each paragraph with trim(),
 * which also drops a no-break space or U+FEFF at either end. So a literal
 * "_x" is written as Excel's escape for "_", and those characters as
 * character references, which the reader decodes after it trims. The bytes
 * are given back unchanged when content.xml holds neither.
 */
function odsForSheetJS(bytes: Uint8Array): Uint8Array {
  let content: Uint8Array | undefined;
  try {
    content = unzipSync(bytes, { filter: (f) => f.name === "content.xml" })["content.xml"];
  } catch {
    return bytes;
  }
  if (!content) return bytes;
  // Most files hold none of these: "_x", or the UTF-8 lead bytes of the characters trim() drops.
  const view = Buffer.from(content.buffer, content.byteOffset, content.byteLength);
  const leads = [[0x5f, 0x78], [0x5f, 0x58], [0x26, 0x23], [0xc2, 0xa0], [0xe1, 0x9a], [0xe2, 0x80], [0xe2, 0x81], [0xe3, 0x80], [0xef, 0xbb]];
  if (!leads.some((l) => view.indexOf(Buffer.from(l)) >= 0)) return bytes;
  // Read byte for byte (Latin-1), so offsets are byte offsets and the parts not changed are copied as bytes.
  const xml = view.toString("latin1");
  // Only the text of paragraphs (cell text and comments) and formulas, not names or formats.
  const parts: Uint8Array[] = [];
  let from = 0;
  // An underscore (or a reference to one) that starts "_xHHHH_" in either case, each one even where they overlap or
  // run together: written as Excel's escape for "_", which the reader decodes in one pass, left to right, back to "_".
  // And the characters trim() drops (no-break spaces, U+FEFF and the like), here in their UTF-8 bytes.
  const FIND =
    /(?:_|&#95;|&#[xX]0*5[fF];)(?=[xX][0-9A-Fa-f]{4}_)|\xc2\xa0|\xe1\x9a\x80|\xe2\x80[\x80-\x8a\xa8\xa9\xaf]|\xe2\x81\x9f|\xe3\x80\x80|\xef\xbb\xbf/g;
  for (let m = FIND.exec(xml); m; m = FIND.exec(xml)) {
    const i = m.index;
    // A byte order mark at the very start is the file's own.
    if (i === 0) continue;
    const underscore = m[0] === "_" || m[0][0] === "&";
    const lt = xml.lastIndexOf("<", i);
    const inTag = lt > xml.lastIndexOf(">", i);
    let to: string | undefined;
    if (!inTag) {
      // Character data: of a paragraph when the tag before it is one of text: (p, span, s, a, ...).
      if (xml.startsWith("<text:", lt) || xml.startsWith("</text:", lt)) {
        to = underscore ? "_x005F_" : `&#x${Buffer.from(m[0], "latin1").toString("utf8").charCodeAt(0).toString(16)};`;
      }
    } else if (underscore) {
      // In a formula attribute: decoded, but not trimmed.
      const attr = xml.lastIndexOf(' table:formula="', i);
      if (attr > lt && xml.indexOf('"', attr + 16) >= i) to = "_x005F_";
    }
    if (to === undefined) continue;
    parts.push(content.subarray(from, i), Buffer.from(to, "latin1"));
    from = i + m[0].length;
  }
  if (parts.length === 0) return bytes;
  parts.push(content.subarray(from));
  let files: Zippable;
  try {
    files = unzipSync(bytes);
  } catch {
    return bytes;
  }
  files["content.xml"] = Buffer.concat(parts);
  // Stored, not deflated: the package is read once, right away.
  return zipSync(files, { level: 0 });
}

function read(bytes: Uint8Array, fileType: LibraryFileType, bounds: ReadBounds): Model {
  // xlfn keeps the _xlfn. prefix on formulas, so they can be written back as Excel stores them.
  // Dense sheets (rows of cell arrays) read faster and use less memory than one key per cell.
  // Dates stay serial numbers (cellDates off) and keep their number format (cellNF), so they read the same in every time zone.
  // A zip whose directory is damaged, that SheetJS would read differently, or whose parts
  // unpack to too much, is refused before SheetJS or the readers below see it (see
  // workbookZip.ts). Other bytes (an .xls, a password-protected package, text) go to SheetJS.
  if (readsAsZip(bytes)) checkWorkbookZip(bytes);
  // A view of its own: SheetJS sets a read position ("l") on the array it is given.
  const read = (fileType === "ods" ? odsForSheetJS(bytes) : bytes).subarray();
  const wb = XLSX.read(read, { type: "array", cellDates: false, cellNF: true, xlfn: true, dense: true } as XLSX.ParsingOptions);
  // The host refuses more (see checkSent); said plainly here, for a file that has them.
  if (wb.SheetNames.length > MAX_WORKBOOK_SHEETS) {
    throw new Error(
      `Sheet Editor cannot open this workbook: it has ${countText(wb.SheetNames.length)} sheets, more than the ${countText(MAX_WORKBOOK_SHEETS)} it opens. The file is unchanged.`,
    );
  }
  const date1904 = !!wb.Workbook?.WBProps?.date1904;
  const dates = new DateTexts(date1904);
  const { layout, error: layoutError } = readLayout(bytes, fileType);
  // SheetJS shifts shared-formula text wrongly when it contains string literals or
  // sheet names that look like cell references, so dependents are read from the XML.
  // The sheet parts (and shared strings) are inflated once, for both readers.
  // The shared strings only when one of them has a line feed, the only place a lost CR can be.
  const sst = (wb as { Strings?: { t?: unknown }[] }).Strings;
  const sstBreaks = Array.isArray(sst) && sst.some((x) => typeof x?.t === "string" && x.t.includes("\n"));
  const parts = layout ? readParts(bytes, [...layout.sheetParts, sstBreaks ? layout.sharedStringsPart : undefined]) : new Map<string, Uint8Array>();
  const sharedTexts = layout ? sharedFormulaTexts(parts, layout.sheetParts) : [];
  // A formula cell with no value SheetJS dropped: its formula, with no stored result.
  if (layout) {
    valuelessFormulaTexts(parts, layout.sheetParts).forEach((found, si) => {
      if (found.size === 0) return;
      const ws = wb.Sheets[wb.SheetNames[si]];
      const data = ws ? denseRows(ws) : [];
      const into = (sharedTexts[si] ??= new Map());
      for (const [key, text] of found) {
        const [r, c] = key.split(":").map(Number);
        const cell = data[r]?.[c];
        if ((cell?.f == null || cell.f === "") && !into.has(key)) into.set(key, text);
      }
    });
  }
  // SheetJS reads a CR LF in cell text as LF; the cells that had one get their text from the XML.
  const sstTexts = Array.isArray(sst) ? sst.map((x) => (typeof x?.t === "string" ? x.t : "")) : undefined;
  const lineBreaks = layout ? carriageReturnTexts(parts, layout, sstTexts) : null;
  parts.clear();
  const formulas: Map<string, string>[] = [];
  // The cells, rows, formulas and characters of formula text the sheets may still show, in order.
  let left = bounds.cells;
  let rowsLeft = bounds.rows;
  let formulasLeft = bounds.formulas;
  let charsLeft = bounds.formulaChars;
  /** Sheet `si` as the grid shows it, within `left` cells and the rows of `cap`, and its formula texts. */
  const sheetOf = (name: string, si: number, ws: XLSX.WorkSheet, data: (XLSX.CellObject | undefined)[][], cap: RowCap) => {
    // Starts at A1 even if the used range doesn't, so references stay right.
    const { cells, kept, truncated } = gridOf(ws, data, dates, left, cap);
    const fc: Record<string, [string, unknown]> = {};
    const rawFormulas = new Map<string, string>();
    const setFormula = (r: number, c: number, text: string, cell: XLSX.CellObject | undefined) => {
      const formula = "=" + cleanFormula(text);
      cells[r][c] = formula;
      rawFormulas.set(`${r}:${c}`, text);
      const stored =
        cell?.t === "e" ? cell.w || "#VALUE!" : cell?.t === "n" && dateKind(cell.z as string | undefined) ? cellText(cell, dates) : cell?.v;
      fc[`${r}:${c}`] = [formula, stored];
    };
    // Over the grid's rows and columns only: a row of the file can be longer than the grid
    // (a cell past the used range), and a walk to its end could take far longer.
    eachGridCell(data, cells, (cell, r, c) => {
      if (cell.f == null || cell.f === "") return;
      setFormula(r, c, String(cell.f), cell);
    });
    for (const [key, text] of sharedTexts[si] ?? []) {
      const [r, c] = key.split(":").map(Number);
      if (!cells[r] || c >= cells[r].length) continue;
      setFormula(r, c, text, data[r]?.[c]);
    }
    // A plain string cell SheetJS read wrongly (see carriageReturnTexts): its text from the XML.
    for (const [key, text] of lineBreaks?.texts[si] ?? []) {
      const [r, c] = key.split(":").map(Number);
      const cell = data[r]?.[c];
      if (cell?.t === "s" && cell.f == null && cells[r]?.[c] === cell.v) cells[r][c] = text;
    }
    if (lineBreaks?.byText.size) {
      const byText = lineBreaks.byText;
      eachGridCell(data, cells, (cell, r, c) => {
        if (cell.t === "s" && cell.f == null && typeof cell.v === "string" && cells[r][c] === cell.v && byText.has(cell.v)) cells[r][c] = byText.get(cell.v)!;
      });
    }
    const sheet: Sheet = { name, cells, editable: true, fc };
    if (kept) sheet.kept = kept;
    if (truncated) sheet.truncated = truncated;
    return { sheet, rawFormulas };
  };
  const sheets: Sheet[] = wb.SheetNames.map((name, si) => {
    const ws = wb.Sheets[name];
    const data = denseRows(ws);
    // The grid's shape within the cells and rows left, then its formulas counted per row: the
    // sheet is built once, with the rows before the one whose formulas pass what is left.
    const byRows = rowsCap(rowsLeft, bounds);
    if (formulasLeft < bounds.formulas) byRows.cellsNote = `, counting each formula cell as ${FORMULA_CELL_WEIGHT}`;
    const shape = gridShape(ws, data, left, byRows);
    const pass = formulasPassAt(
      data,
      sharedTexts[si],
      shape.rows,
      shape.width,
      { cells: Math.min(MAX_SHEET_CELLS, left), formulas: formulasLeft, chars: charsLeft },
      { cells: Math.min(MAX_SHEET_CELLS, bounds.cells), formulas: bounds.formulas, chars: bounds.formulaChars },
    );
    const { sheet, rawFormulas } = sheetOf(name, si, ws, data, pass.at >= 0 ? formulasCap(pass.at, bounds, pass.at === 0 && pass.alone, pass.bound) : byRows);
    readCounts.grids++;
    readCounts.cells += sheet.cells.length * (sheet.cells[0]?.length ?? 0);
    left -= sheet.cells.length * (sheet.cells[0]?.length ?? 0) + rawFormulas.size * (FORMULA_CELL_WEIGHT - 1);
    rowsLeft -= sheet.cells.length;
    formulasLeft -= rawFormulas.size;
    for (const text of rawFormulas.values()) charsLeft -= text.length;
    formulas.push(rawFormulas);
    return sheet;
  });
  // SheetJS holds the last shared-string table in a module variable until the next read.
  const strings = (wb as { Strings?: unknown }).Strings;
  if (Array.isArray(strings)) strings.length = 0;
  if (sheets.length === 0) sheets.push({ name: "Sheet1", cells: [[""]], editable: true });
  const model: Model = { fileType, sheets };
  if (date1904) model.date1904 = true;
  const names = definedNames(wb);
  // Past the bound, the first ones: the workbook is then read-only (see readOnlyReason).
  if (names.length > bounds.names) {
    model.namesCut = names.length;
    names.length = bounds.names;
  }
  if (names.length > 0) model.names = names;
  if (lineBreaks?.unreadable) model.lineBreaksLost = true;
  if (fileType === "xlsx" || fileType === "xlsm") {
    model.xlsx = openedPackage(bytes, fileType, sheets, formulas, layout, layoutError);
  }
  // For its hot-exit backup (see backupBytes); not sent to the host, which holds the bytes.
  if (fileType === "ods" || fileType === "xls" || fileType === "xlsb") model.opened = { fileType, bytes };
  return model;
}

/** Calls `fn` for each cell of `data` that is inside the grid `cells`. */
function eachGridCell(
  data: (XLSX.CellObject | undefined)[][],
  cells: string[][],
  fn: (cell: XLSX.CellObject, r: number, c: number) => void,
): void {
  const rows = Math.min(data.length, cells.length);
  for (let r = 0; r < rows; r++) {
    const row = data[r];
    if (!row) continue;
    const cols = Math.min(row.length, cells[r].length);
    for (let c = 0; c < cols; c++) {
      const cell = row[c];
      if (cell) fn(cell, r, c);
    }
  }
}

/** The defined names of a workbook, without Excel's hidden filter ranges. */
function definedNames(wb: XLSX.WorkBook): DefinedName[] {
  const out: DefinedName[] = [];
  for (const n of wb.Workbook?.Names ?? []) {
    if (!n || typeof n.Name !== "string" || typeof n.Ref !== "string" || n.Name.startsWith("_xlnm._FilterDatabase")) continue;
    const name: DefinedName = { Name: n.Name, Ref: n.Ref };
    // A name local to a sheet the workbook does not have (a damaged file) is kept as it is, so
    // a save writes it back. An index that is not a whole number of a safe size is not one a
    // workbook can hold: the host would refuse it, so the name is left out.
    if (typeof n.Sheet === "number") {
      if (!(Number.isSafeInteger(n.Sheet) && n.Sheet >= 0)) continue;
      name.Sheet = n.Sheet;
    }
    if (typeof n.Comment === "string") name.Comment = n.Comment;
    out.push(name);
  }
  return out;
}

/** The rows of a sheet read with `dense: true`; older sheets keyed by address are converted. */
function denseRows(ws: XLSX.WorkSheet): (XLSX.CellObject | undefined)[][] {
  const data = (ws as { "!data"?: (XLSX.CellObject | undefined)[][] })["!data"];
  if (Array.isArray(data)) return data;
  const rows: (XLSX.CellObject | undefined)[][] = [];
  for (const addr of Object.keys(ws)) {
    if (addr[0] === "!") continue;
    const { r, c } = XLSX.utils.decode_cell(addr);
    (rows[r] ??= [])[c] = ws[addr] as XLSX.CellObject;
  }
  return rows;
}

/** Record what the package looked like when it was opened, for patching on save. */
function openedPackage(
  bytes: Uint8Array,
  fileType: "xlsx" | "xlsm",
  sheets: Sheet[],
  formulas: Map<string, string>[],
  layout: SheetLayout | undefined,
  layoutError: string | undefined,
): XlsxSource {
  // Without a readable layout the names SheetJS read still guard against a renamed sheet.
  let sheetNames = layout?.sheetNames ?? sheets.map((s) => s.name);
  // A name longer than the host takes (see MAX_PART_NAME): the workbook opens without its layout.
  const long = (t: string | null) => t !== null && t.length > MAX_PART_NAME;
  if (sheetNames.some(long) || layout?.sheetParts.some(long) || (layout && long(layout.workbookPart))) {
    layout = undefined;
    layoutError = `a sheet name or part name in it is longer than ${countText(MAX_PART_NAME)} characters`;
    sheetNames = [];
  }
  return {
    fileType,
    bytes,
    sheetNames,
    sheetParts: layout?.sheetParts ?? [],
    workbookPart: layout?.workbookPart ?? "",
    // Cut, as the host takes at most MAX_PART_NAME characters of it.
    layoutError: layoutError?.slice(0, 1000),
    // Built where the model is kept: the extension host builds it as the model arrives (see
    // receivedModel), so the reader neither builds nor sends it.
    snapshot: [],
    formulas,
  };
}

