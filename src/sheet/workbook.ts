// The spreadsheet model behind the grid: parse a file into sheets of cell
// text, and serialise them back. Built into its own file (dist/workbook.js)
// and loaded the first time a spreadsheet opens, so previews never load
// SheetJS.
import * as XLSX from "xlsx";
import { zipSync, Zippable } from "fflate";
import { checkZipDirectory, unzipSync } from "../zipGuard";
import { parseDelimited, serializeDelimited, encodeText, decodeText, readsAsCp1252, rereadsSame, SourceChanges, cp1252HoldsUtf8, representable, countStrayBytes, DelimitedFormat, DelimitedSource, TextEncodingName } from "./csv";
import { MatEdit, MatFile, MatVariable, matValueProblem, parseMat, writeMat } from "./mat";
import { SheetMove, movedFormula } from "./formulaText";
import {
  CellContent,
  CellUpdate,
  FormulaResult,
  SheetLayout,
  XlsxPatchError,
  formulaProblem,
  patchXlsx,
  carriageReturnTexts,
  escapeFormulaText,
  readParts,
  readSheetLayout,
  sharedFormulaTexts,
  storedFormula,
} from "./xlsxPatch";
import { DATE_PART, ELAPSED, PLACES, SECONDS, TIME_PART, dateText } from "./dateText";
import { MAX_SHEET_CELLS, countText } from "./limits";
import { checkSharedFormulas } from "./sharedFormulas";

// The formula engine is plain JS shared with the webview; it sits next to
// this file in dist/ and is not bundled.
// eslint-disable-next-line @typescript-eslint/no-var-requires
const Formula: FormulaModule = require("./formula.js");

interface FormulaEngine {
  value(sheet: number, row: number, col: number): unknown;
}
/** The cells of one sheet whose text is not what they hold, for the formula engine (see keptValues). */
export interface KeptValues {
  /** Flat [row, col, value] triples, in row-major order. */
  kv: number[];
  /** The text each triple was listed with. */
  texts: string[];
}
interface FormulaModule {
  createEngine(sheets: Sheet[], opts: { fallback: Fallback; kept?: (sheet: number) => KeptValues | null; date1904?: boolean }): FormulaEngine;
  display(v: unknown): string;
  isFormula(s: unknown): s is string;
  readsAsValue(s: unknown): boolean;
  XlErr: new (code: string) => { code: string };
  ERRCODES: Record<string, number>;
}
type Fallback = (sheet: number, row: number, col: number, raw: string) => unknown;

export type FileType = "xlsx" | "xlsm" | "xlsb" | "xls" | "ods" | "csv" | "tsv" | "mat";

export interface Sheet {
  name: string;
  cells: string[][];
  editable: boolean;
  note?: string;
  /**
   * Set when the sheet is larger than the grid holds (MAX_SHEET_CELLS) and only its
   * first rows are shown: the notice that says so. Such a workbook is read-only in the
   * editor (see readOnlyReason) and never saved, since a save would drop the rows not shown.
   */
  truncated?: string;
  /**
   * Formula cache: "row:col" -> [formula, value the file stored]. Lets the
   * grid show Excel's own result for functions the engine doesn't know, until
   * the formula is edited.
   */
  fc?: Record<string, [string, unknown]>;
  /**
   * Row and column inserts or deletes that moved cells and have not been
   * undone. The original package cannot follow such a move, so a save of
   * this sheet falls back to a rewrite.
   */
  shifts?: number;
  /**
   * The moves counted in `shifts`, in order, so an op that takes back the
   * one before it (an insert deleted again) cancels it. Few entries: one per
   * insert or delete the user made.
   */
  moves?: SheetMove[];
  /**
   * The cells a rewrite cannot write back from their text alone (see
   * KeptCells), so it writes them as they were while their text is unchanged.
   */
  kept?: KeptCells;
}

/**
 * The cells of a workbook sheet whose text does not say what they hold: text
 * that a rewrite would read as a number, TRUE/FALSE or a formula ("007",
 * "1e5", "=x"), dates, which the grid shows as text, and error values. Only
 * these few are listed, by where they were when the file was opened; every
 * other cell is written back from its text. The texts are the grid's own
 * strings, not copies.
 */
export interface KeptCells {
  /** Width of the sheet as opened: a cell's position is row * width + col. */
  width: number;
  /** Text cells: position and text. */
  textAt: Uint32Array | Float64Array;
  text: string[];
  /** Dates and error values: position and grid text. */
  valueAt: Uint32Array | Float64Array;
  valueText: string[];
  /** The serial number of a date, or an error's code. */
  value: Float64Array;
  /** Index into `formats` of a date's number format; 0 ("") for an error. */
  format: Uint16Array | Uint32Array;
  formats: string[];
  /** Formula cells shown as dates: position and index into `formats`. The format stays while the cell holds a formula. */
  formulaAt: Uint32Array | Float64Array;
  formulaFormat: Uint16Array | Uint32Array;
}

/** A defined name as SheetJS reads and writes it. */
export interface DefinedName {
  Name: string;
  Ref: string;
  Sheet?: number;
  Comment?: string;
}

/**
 * What an .xlsx/.xlsm was like when it was opened. Saving the same format
 * patches these original bytes, so styles, charts, macros and everything else
 * the grid does not show survive.
 */
export interface XlsxSource {
  fileType: "xlsx" | "xlsm";
  bytes: Uint8Array;
  sheetNames: string[];
  /** Part path of each sheet's XML, or null when the sheet cannot be patched. */
  sheetParts: (string | null)[];
  workbookPart: string;
  /** Why the package layout could not be read, if it could not. */
  layoutError?: string;
  /** Each sheet's cells as they were opened. Saves diff against this. */
  snapshot: string[][][];
  /** Each sheet's formula text as SheetJS read it, keyed "row:col". */
  formulas: Map<string, string>[];
}

export interface Model {
  fileType: FileType;
  sheets: Sheet[];
  /** `original`: each variable's grid as opened, to tell which ones a save must re-encode. */
  mat?: { file: MatFile; sheetVars: MatVariable[]; original: string[][][] };
  /** `source`: the text the file was read from, so a save writes unedited rows exactly as they were. */
  delimited?: { delimiter: string; format: DelimitedFormat; source?: DelimitedSource };
  xlsx?: XlsxSource;
  /** Set by retarget() when an opened workbook is saved as another workbook type. */
  convertedFrom?: FileType;
  /** Set by retarget() on a workbook made from a CSV, TSV or .mat file, which has no formatting a rebuild could drop. */
  bare?: boolean;
  /** The workbook's defined names, carried into a rewrite and adjusted by row and column moves. */
  names?: DefinedName[];
  /** Dates count from 1904, not 1900; a rewrite says so too, so its date serials mean the same days. */
  date1904?: boolean;
  /** Set when a restored backup did not say where rows and columns moved, so cells kept as they were (see KeptCells) are not known. */
  keptLost?: boolean;
  /** Set when an .xlsx cell's carriage return could not be read from the XML (see carriageReturnTexts): the grid shows it as a line feed. */
  lineBreaksLost?: boolean;
  /**
   * Set by retarget() when a .csv/.tsv is made from one sheet (or .mat
   * variable) of several: which one, and the names of the others, which the
   * file cannot hold.
   */
  oneOf?: { index: number; name: string; others: string[]; noun: "sheet" | "variable" };
  /**
   * Set by retarget() when a .csv/.tsv is made from a workbook: the cells
   * whose written text starts with "=", "+", "-" or "@" and is not a number,
   * which spreadsheet programs that open the file may run as formulas.
   */
  runnable?: string[];
  /** Set by retarget() with `runnable`: the true/false cells (not text), which the .csv/.tsv holds as TRUE and FALSE. */
  booleans?: string[];
}

/**
 * A question or note about cells. Each key is one cell and what the save
 * makes of it, "A1" then NUL and more; `text` says it for the keys it is
 * given, which may be only those not asked or told about before, so a cell
 * is never passed over because an earlier answer covered others.
 */
export interface CellNote {
  keys: string[];
  text: (keys: string[]) => string;
}

export type CellNoteName = "formula" | "text" | "value" | "type" | "formulaText" | "bool" | "char" | "reread";

/** The cell reference a CellNote key starts with. */
function refOf(key: string): string {
  const nul = key.indexOf("\u0000");
  return nul < 0 ? key : key.slice(0, nul);
}

function cellNote(keys: string[], text: (keys: string[]) => string | undefined): CellNote | undefined {
  return keys.length ? { keys, text: (k) => text(k) ?? "" } : undefined;
}

/** The bytes to write, plus warnings for formatting that was dropped and formulas saved as text. */
export interface SerializeResult {
  /**
   * The cell-by-cell form of the warnings below that name cells; the
   * provider asks or tells again when a later save adds a cell.
   */
  cellNotes?: { [name in CellNoteName]?: CellNote };
  bytes: Uint8Array;
  /** Set when the workbook was rewritten because its formatting could not be kept. */
  warning?: string;
  /** Set when some formulas were saved as plain text because Excel cannot read them. */
  formulaWarning?: string;
  /** Set when cell text was cut to the length Excel can hold. */
  textWarning?: string;
  /** Set when text from a CSV/TSV was saved as numbers or TRUE/FALSE that read back as other text ("007" as 7). Shown for each file. */
  typeWarning?: string;
  /** Set when cells were saved as text because the format cannot hold their value. */
  valueWarning?: string;
  /** Set when a .csv/.tsv holds workbook text that starts with "=", which other programs may run as a formula. Shown for each file. */
  formulaTextWarning?: string;
  /** Set when a .csv/.tsv holds one sheet of several (see Model.oneOf). The save must ask first. */
  sheetWarning?: string;
  /**
   * Set when cells hold an unpaired surrogate (a stray byte of a UTF-8 file,
   * or a broken character) that the format cannot store, so `bytes` has
   * U+FFFD there. The save must ask first.
   */
  charWarning?: string;
  /**
   * Set when edited cells hold characters the file's encoding cannot store, so
   * `bytes` is the file in UTF-8 instead. The save must ask first.
   */
  encodingWarning?: string;
  /**
   * Set when a CSV/TSV's `bytes` would not read back as the text that was
   * saved: opened again, the file would be read in another encoding, or
   * stray bytes would join into a character. The save must ask first.
   */
  rereadWarning?: string;
  /** The encoding `bytes` is in, when it is not the one the file was read in. */
  encoding?: TextEncodingName;
}

/** Longest text Excel keeps in one cell. */
const MAX_CELL_CHARS = 32767;

export { formulaProblem, shiftFormula, storedFormula } from "./xlsxPatch";
export { movedFormula } from "./formulaText";

export const FILE_TYPES = new Set<string>(["xlsx", "xlsm", "xlsb", "xls", "ods", "csv", "tsv", "mat"]);

export function fileTypeOf(path: string): FileType {
  const m = path.toLowerCase().match(/\.([^./\\]+)$/);
  const ext = m ? m[1] : "";
  return (FILE_TYPES.has(ext) ? ext : "xlsx") as FileType;
}

/**
 * Defence in depth against prototype pollution from a crafted workbook:
 * anything a parse adds to Object.prototype is removed again and the file is
 * refused. Parsing is synchronous, so nothing else can observe the pollution.
 */
export function withPrototypeGuard<T>(fn: () => T): T {
  const before = new Set(Object.getOwnPropertyNames(Object.prototype));
  const added: string[] = [];
  const clean = () => {
    for (const key of Object.getOwnPropertyNames(Object.prototype)) {
      if (before.has(key)) continue;
      added.push(key);
      try {
        delete (Object.prototype as any)[key];
      } catch {
        /* ignore */
      }
    }
  };
  let result: T;
  try {
    result = fn();
  } catch (err) {
    clean();
    throw added.length > 0 ? pollutionError(added) : err;
  }
  clean();
  if (added.length > 0) throw pollutionError(added);
  return result;
}

function pollutionError(keys: string[]): Error {
  return new Error(
    `This file tried to modify global JavaScript state while being parsed (${keys.join(", ")}) and was not opened. It is not an ordinary spreadsheet.`,
  );
}

/** Cached by format text: a workbook has few formats. */
const dateFormats = new Map<string, number>();

/** What a date number format shows, as dateText reads it (see dateText.ts); 0 for a format that is not a date. */
function dateKind(format: string | undefined): number {
  if (!format || format === "General") return 0;
  let kind = dateFormats.get(format);
  if (kind === undefined) {
    kind = 0;
    if (XLSX.SSF.is_date(format) === true) {
      // Quoted text, escaped characters, colours and locales are not date parts; [h], [m] and [s] (elapsed time) are.
      const f = format.replace(/"[^"]*"|\\.|\[(?![hms]+\])[^\]]*\]|AM\/PM|A\/P/gi, "");
      const time = /[hs]/i.test(f);
      if (/\[[hms]+\]/i.test(f)) kind = ELAPSED;
      else kind = (time ? TIME_PART : 0) | (/[ydeb]/i.test(f) || (/m/i.test(f) && !time) ? DATE_PART : 0);
      if (/s/i.test(f)) kind |= SECONDS;
      if (kind === 0) kind = DATE_PART;
      const places = /s\]?\.(0+)/i.exec(f);
      if (places) kind |= Math.min(3, places[1].length) * PLACES;
    }
    if (dateFormats.size > 1000) dateFormats.clear();
    dateFormats.set(format, kind);
  }
  return kind;
}

/**
 * The date texts of one workbook read. A date column repeats its values, and
 * each distinct one is formatted once and its text shared by the cells.
 */
class DateTexts {
  private readonly seen = new Map<string, Map<number, string>>();
  private count = 0;
  constructor(readonly date1904: boolean) {}
  text(serial: number, format: string, kind: number): string {
    let byValue = this.seen.get(format);
    if (!byValue) this.seen.set(format, (byValue = new Map()));
    let text = byValue.get(serial);
    if (text === undefined) {
      // Bounded: a column of distinct timestamps should not keep a second copy of itself while it is read.
      if (++this.count > 100_000) {
        this.seen.clear();
        this.count = 1;
        this.seen.set(format, (byValue = new Map()));
      }
      text = dateText(serial, kind, this.date1904);
      byValue.set(serial, text);
    }
    return text;
  }
}

const CONDITION = /\[(<=|>=|<>|<|>|=)\s*(-?\d*\.?\d+)\]/;

/**
 * The section of a number format with conditions that Excel shows `value`
 * with: the first whose condition holds, or the first without one after
 * them. Undefined for a format without conditions, or when no section fits.
 */
function conditionalSection(format: string, value: number): string | undefined {
  if (!CONDITION.test(format)) return undefined;
  const sections = format.match(/(?:"[^"]*"|\\.|[^;"\\])+/g) ?? [];
  for (const section of sections) {
    const m = CONDITION.exec(section);
    if (!m) return section;
    const n = Number(m[2]);
    const holds =
      m[1] === "<" ? value < n : m[1] === ">" ? value > n : m[1] === "=" ? value === n : m[1] === "<=" ? value <= n : m[1] === ">=" ? value >= n : value !== n;
    if (holds) return section;
  }
  return undefined;
}

/** A cell's grid text. Dates read as text in the same form in every time zone (see dateText). */
function cellText(cell: XLSX.CellObject, dates: DateTexts): string {
  const v = cell.v;
  switch (cell.t) {
    case "s":
      return typeof v === "string" ? v : String(v ?? "");
    case "n": {
      const kind = dateKind(cell.z as string | undefined);
      if (!kind) return String(v);
      // A format with conditions ("[<1]h:mm;m/d/yyyy") shows the value by the section its condition picks,
      // when that is a date or time section. A text or number section ("early") is not shown, since the .ods
      // writer keeps one section only: the value shows as the whole format's date, in the grid, a .csv and an .ods alike.
      const section = conditionalSection(cell.z as string, v as number);
      const own = section === undefined ? 0 : dateKind(section);
      return own ? dates.text(v as number, section!, own) : dates.text(v as number, cell.z as string, kind);
    }
    case "b":
      return v ? "TRUE" : "FALSE";
    case "d":
      // Not made with cellDates off; the UTC day is the stored one.
      return v instanceof Date ? (isNaN(v.getTime()) ? "" : v.toISOString().slice(0, 10)) : String(v ?? "");
    case "e":
      return cell.w || errorName(v as number);
    default:
      // Empty (styled) cells read as blank.
      return "";
  }
}

let errorNames: Map<number, string> | undefined;
/** Excel's text for an error code, such as "#N/A" for 42. */
function errorName(code: number): string {
  errorNames ??= new Map(Object.entries(Formula.ERRCODES).map(([name, n]) => [n, name]));
  return errorNames.get(code) ?? "#VALUE!";
}

/** True for the characters String.prototype.trim() removes, and other control characters. */
function isSpace(ch: number): boolean {
  return ch <= 32 || ch === 0xa0 || ch === 0x1680 || (ch >= 0x2000 && ch <= 0x200a) || ch === 0x2028 || ch === 0x2029 || ch === 0x202f || ch === 0x205f || ch === 0x3000 || ch === 0xfeff;
}

/** True when a rewrite would not write `text` back as text: typedValue() reads it as a number or TRUE/FALSE, or it reads as a formula. */
function retyped(text: string): boolean {
  const n = text.length;
  if (n === 0) return false;
  const a = text.charCodeAt(0);
  // Only text that starts with a digit, "-", T, t, F, f or "=", or starts or ends with a space, can be.
  const maybe = (a >= 48 && a <= 57) || a === 45 || a === 61 || a === 84 || a === 116 || a === 70 || a === 102 || isSpace(a) || isSpace(text.charCodeAt(n - 1));
  return maybe && (Formula.isFormula(text) || typeof typedValue(text) !== "string");
}

/**
 * The rows and columns of the grid for a used range of `rows` by `width`, no more
 * than MAX_SHEET_CELLS. The range a file states can be far past its cells (a 1.4 KB
 * file can claim all 17 billion), so a range over the limit shrinks to the cells
 * there are; when those still span more, only the first rows are shown, and
 * `truncated` says so.
 */
function gridSize(data: (XLSX.CellObject | undefined)[][], rows: number, width: number): { rows: number; width: number; truncated?: string } {
  if (rows * width <= MAX_SHEET_CELLS) return { rows, width };
  // The last row and column that hold a value or a formula. Keys, not indexes: the rows are
  // sparse arrays, and a walk over every index would take as long as the range claims.
  let lastRow = -1;
  let lastCol = -1;
  for (const rk in data) {
    const r = Number(rk);
    if (!(r < rows)) continue;
    const row = data[r];
    for (const ck in row) {
      const c = Number(ck);
      const cell = row[c];
      if (!(c < width) || !cell || (cell.v == null && !cell.f)) continue;
      if (r > lastRow) lastRow = r;
      if (c > lastCol) lastCol = c;
    }
  }
  if (lastRow < 0) return { rows: 0, width: 1 };
  const usedRows = lastRow + 1;
  const usedCols = lastCol + 1;
  if (usedRows * usedCols <= MAX_SHEET_CELLS) return { rows: usedRows, width: usedCols };
  const shownCols = Math.min(usedCols, MAX_SHEET_CELLS);
  const shownRows = Math.max(1, Math.floor(MAX_SHEET_CELLS / shownCols));
  const what =
    shownCols < usedCols
      ? `the first ${countText(shownRows)} rows and ${countText(shownCols)} columns of ${countText(usedRows)} by ${countText(usedCols)}`
      : `the first ${countText(shownRows)} of ${countText(usedRows)} rows`;
  return {
    rows: shownRows,
    width: shownCols,
    truncated: `This sheet is too large to edit here: only ${what} are shown, because the grid holds at most ${countText(MAX_SHEET_CELLS)} cells. The workbook is read-only, so the rows not shown stay in the file.`,
  };
}

/**
 * Why the editor shows `model` read-only, or undefined when it can be edited. A workbook
 * with a sheet that shows only part of itself (see Sheet.truncated) cannot be saved, so it
 * takes no edits at all: the user is never led into changes that cannot be kept.
 */
export function readOnlyReason(model: Model): string | undefined {
  const cut = model.sheets.find((s) => s.truncated);
  return cut && `This workbook is read-only: its sheet "${cut.name}" is too large to edit here. Only part of it is shown, and a save would drop the rest.`;
}

/** Throws when a sheet of `sheets` shows only part of itself (see Sheet.truncated): a save would drop the rest. */
function refuseTruncated(sheets: readonly Sheet[]): void {
  const cut = sheets.find((s) => s.truncated);
  if (!cut) return;
  throw new Error(
    `Sheet Editor cannot save this workbook: the sheet "${cut.name}" is larger than the grid holds and only part of it is shown, so a save would drop the rest. The file was left unchanged.`,
  );
}

/**
 * The grid of a sheet read with `dense: true`: every row from row 1 to the
 * end of the used range, each as wide as the range from column A, within the
 * limit gridSize sets. Built from the cells directly (not sheet_to_json, which
 * turns date-formatted numbers into local-time Dates). Also lists the cells a
 * rewrite must keep (see KeptCells), or none.
 */
function gridOf(ws: XLSX.WorkSheet, data: (XLSX.CellObject | undefined)[][], dates: DateTexts): { cells: string[][]; kept?: KeptCells; truncated?: string } {
  const ref = ws["!ref"];
  if (!ref) return { cells: [] };
  const end = XLSX.utils.decode_range(ref).e;
  const size = gridSize(data, end.r + 1, Math.max(1, end.c + 1));
  const { width, truncated } = size;
  const cells: string[][] = new Array(size.rows);
  // Gathered in plain arrays, then kept in exact-size typed arrays.
  const textAt: number[] = [];
  const text: string[] = [];
  const valueAt: number[] = [];
  const valueText: string[] = [];
  const value: number[] = [];
  const format: number[] = [];
  const formulaAt: number[] = [];
  const formulaFormat: number[] = [];
  const formats = new Map<string, number>([["", 0]]);
  const formatIndex = (z: string) => {
    let index = formats.get(z);
    if (index === undefined) formats.set(z, (index = formats.size));
    return index;
  };
  for (let r = 0; r < size.rows; r++) {
    // Sized up front: a pushed row keeps spare capacity for its whole life.
    const out: string[] = new Array(width);
    const row = data[r];
    for (let c = 0; c < width; c++) {
      const cell = row ? row[c] : undefined;
      if (!cell || cell.v == null) {
        out[c] = "";
        continue;
      }
      const t = cellText(cell, dates);
      out[c] = t;
      // A formula is written from its text; only its date format is kept.
      if (cell.f) {
        if (dateKind(cell.z as string | undefined)) {
          formulaAt.push(r * width + c);
          formulaFormat.push(formatIndex(cell.z as string));
        }
        continue;
      }
      if (cell.t === "s") {
        if (retyped(t)) {
          textAt.push(r * width + c);
          text.push(t);
        }
      } else if (cell.t === "e" || (cell.t === "n" && dateKind(cell.z as string | undefined))) {
        valueAt.push(r * width + c);
        valueText.push(t);
        value.push(cell.v as number);
        format.push(formatIndex(cell.t === "e" ? "" : (cell.z as string)));
      }
    }
    cells[r] = out;
  }
  if (textAt.length + valueAt.length + formulaAt.length === 0) return truncated ? { cells, truncated } : { cells };
  // Positions fit 32 bits unless the grid is over 4 billion cells (MAX_SHEET_CELLS keeps it far below).
  const At = size.rows * width <= 0xffffffff ? Uint32Array : Float64Array;
  return {
    ...(truncated ? { truncated } : {}),
    cells,
    kept: {
      width,
      textAt: At.from(textAt),
      text: text.slice(),
      valueAt: At.from(valueAt),
      valueText: valueText.slice(),
      value: Float64Array.from(value),
      format: formats.size <= 0xffff ? Uint16Array.from(format) : Uint32Array.from(format),
      formats: [...formats.keys()],
      formulaAt: At.from(formulaAt),
      formulaFormat: formats.size <= 0xffff ? Uint16Array.from(formulaFormat) : Uint32Array.from(formulaFormat),
    },
  };
}

/** Where row or column `pos` (as opened) is after `moves`, or -1 once it was deleted. */
function follow(pos: number, moves: readonly SheetMove[], axis: "row" | "col"): number {
  for (const m of moves) {
    if (m.axis !== axis) continue;
    if (m.insert) {
      if (pos >= m.at) pos++;
    } else if (pos === m.at) return -1;
    else if (pos > m.at) pos--;
  }
  return pos;
}

/**
 * Visit the kept cells of `sheet` (see KeptCells) that still hold the text
 * they were opened with, where they are now: `onText` for text, `onValue`
 * for dates and errors. A cell whose text changed was edited and is not
 * visited. `extra` is a move already made on the grid but not yet logged.
 */
function eachKept(
  sheet: Sheet,
  onText: ((r: number, c: number, text: string) => void) | null,
  onValue: ((r: number, c: number, value: number, format: string, text: string) => void) | null,
  extra?: SheetMove,
): void {
  const kept = sheet.kept;
  if (!kept) return;
  const moves = extra ? [...(sheet.moves ?? []), extra] : sheet.moves ?? [];
  const cells = sheet.cells;
  const visit = (at: number, text: string, then: (r: number, c: number) => void) => {
    const r0 = Math.floor(at / kept.width);
    const r = moves.length ? follow(r0, moves, "row") : r0;
    const c = moves.length ? follow(at - r0 * kept.width, moves, "col") : at - r0 * kept.width;
    if (r >= 0 && c >= 0 && cells[r]?.[c] === text) then(r, c);
  };
  if (onText) for (let i = 0; i < kept.textAt.length; i++) visit(kept.textAt[i], kept.text[i], (r, c) => onText(r, c, kept.text[i]));
  if (onValue) {
    for (let i = 0; i < kept.valueAt.length; i++) {
      visit(kept.valueAt[i], kept.valueText[i], (r, c) => onValue(r, c, kept.value[i], kept.formats[kept.format[i]], kept.valueText[i]));
    }
  }
}

/** Visit the formula cells of `sheet` that were shown as dates (see KeptCells) and still hold a formula, where they are now. */
function eachKeptFormula(sheet: Sheet, then: (r: number, c: number, format: string) => void): void {
  const kept = sheet.kept;
  if (!kept || kept.formulaAt.length === 0) return;
  const moves = sheet.moves ?? [];
  for (let i = 0; i < kept.formulaAt.length; i++) {
    const at = kept.formulaAt[i];
    const r0 = Math.floor(at / kept.width);
    const r = moves.length ? follow(r0, moves, "row") : r0;
    const c = moves.length ? follow(at - r0 * kept.width, moves, "col") : at - r0 * kept.width;
    if (r >= 0 && c >= 0 && Formula.isFormula(sheet.cells[r]?.[c])) then(r, c, kept.formats[kept.formulaFormat[i]]);
  }
}

/**
 * Where the formula cells of `sheet` shown as dates are now, with what each
 * shows (see dateKind), as flat [row, col, kind] triples in row-major
 * order; null for none. The grid and Save As .csv show their number results
 * as dates, as the file does.
 */
export function keptFormulaKinds(sheet: Sheet | undefined): number[] | null {
  const kf: number[] = [];
  if (sheet) eachKeptFormula(sheet, (r, c, format) => kf.push(r, c, dateKind(format)));
  return kf.length ? kf : null;
}

/**
 * Where the dates and error values among the kept cells of `sheet` are now,
 * with their serial numbers and error codes, as the formula engine reads
 * them: their text alone would make "2023-03-15" and "#N/A" strings. Null
 * for none. Built per engine; the grid gets `kv` with each model it is sent.
 */
export function keptValues(sheet: Sheet | undefined): KeptValues | null {
  if (!sheet?.kept || (sheet.kept.valueAt.length === 0 && sheet.kept.textAt.length === 0)) return null;
  const cells: { r: number; c: number; value: number; text: string }[] = [];
  // Text that reads like a number or TRUE/FALSE is text to formulas too: NaN, which JSON sends as null.
  eachKept(
    sheet,
    (r, c, text) => void (Formula.readsAsValue(text) && cells.push({ r, c, value: NaN, text })),
    (r, c, value, _format, text) => void cells.push({ r, c, value, text }),
  );
  if (cells.length === 0) return null;
  cells.sort((a, b) => a.r - b.r || a.c - b.c);
  const kv: number[] = [];
  const texts: string[] = [];
  for (const { r, c, value, text } of cells) {
    kv.push(r, c, value);
    texts.push(text);
  }
  return { kv, texts };
}

/** A formula engine over the model's cells, with Excel's stored results for functions it does not know. */
function engineOf(model: Model): FormulaEngine {
  return Formula.createEngine(model.sheets, { fallback: storedFallback(model), kept: (si) => keptValues(model.sheets[si]), date1904: model.date1904 });
}

/** "row:col" of the kept text cells of `sheet` that read like a formula ("=x") but are text, or null for none. */
function textNotFormulas(sheet: Sheet | undefined, extra?: SheetMove): Set<string> | null {
  if (!sheet?.kept || !sheet.kept.text.some((t) => t.charCodeAt(0) === 61)) return null;
  const out = new Set<string>();
  eachKept(sheet, (r, c, text) => void (Formula.isFormula(text) && out.add(`${r}:${c}`)), null, extra);
  return out;
}

/** Prefix of a hot-exit backup of an .xlsx/.xlsm; see backupBytes(). */
const BACKUP_MAGIC = new TextEncoder().encode("SEBKUP01");
const BACKUP_HEADER_BYTES = BACKUP_MAGIC.length + 4;

/**
 * Prefix of a hot-exit backup of a CSV/TSV that is not UTF-8, or that holds
 * an unpaired surrogate. The backup holds the text in UTF-8, which can hold
 * any edit, and names the file's encoding on the first line, so a restored
 * file is still saved in that encoding. Text with an unpaired surrogate,
 * which UTF-8 cannot hold, is kept as UTF-16LE code units instead, and the
 * first line says so after a space: "utf-16le". "stray-bytes" there marks a
 * UTF-8 file with bytes that are not UTF-8, and "mixed-utf8" a Windows-1252
 * file that also holds UTF-8 characters (see DelimitedFormat).
 */
const CSV_BACKUP_MAGIC = new TextEncoder().encode("\0SVE-CSV-BACKUP\0");

export function parseModel(bytes: Uint8Array, fileType: FileType): Model {
  if ((fileType === "xlsx" || fileType === "xlsm") && startsWith(bytes, BACKUP_MAGIC)) {
    return parseBackup(bytes, fileType);
  }
  if ((fileType === "csv" || fileType === "tsv") && startsWith(bytes, CSV_BACKUP_MAGIC)) {
    const eol = bytes.indexOf(0x0a, CSV_BACKUP_MAGIC.length);
    const [name, ...flags] = new TextDecoder().decode(bytes.subarray(CSV_BACKUP_MAGIC.length, eol)).split(" ");
    const known = ["utf-16le", "stray-bytes", "mixed-utf8"];
    if (eol < 0 || !["utf-8", "windows-1252", "utf-16le", "utf-16be"].includes(name) || flags.some((f) => !known.includes(f))) {
      throw new Error("This Sheet Editor backup is damaged and cannot be restored.");
    }
    const model = parseDelimitedModel(bytes.subarray(eol + 1), fileType, flags.includes("utf-16le") ? "utf-16le" : "utf-8");
    model.delimited!.format.encoding = name as TextEncodingName;
    if (flags.includes("stray-bytes")) model.delimited!.format.strayBytes = true;
    if (flags.includes("mixed-utf8")) model.delimited!.format.mixedUtf8 = true;
    return model;
  }
  return withPrototypeGuard(() => parse(bytes, fileType));
}

function startsWith(bytes: Uint8Array, prefix: Uint8Array): boolean {
  return bytes.length >= prefix.length && prefix.every((b, i) => bytes[i] === b);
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

function parseDelimitedModel(bytes: Uint8Array, fileType: "csv" | "tsv", backup?: "utf-8" | "utf-16le"): Model {
  const delimiter = fileType === "tsv" ? "\t" : ",";
  const parsed = parseDelimited(bytes, delimiter, backup);
  return {
    fileType,
    delimited: {
      delimiter,
      format: {
        bom: parsed.bom,
        eol: parsed.eol,
        trailingNewline: parsed.trailingNewline,
        encoding: parsed.encoding,
        ...(parsed.strayBytes && { strayBytes: true }),
        ...(parsed.mixedUtf8 && { mixedUtf8: true }),
      },
      source: parsed.source,
    },
    sheets: [{ name: fileType.toUpperCase(), cells: parsed.rows, editable: true }],
  };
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

function parse(bytes: Uint8Array, fileType: FileType): Model {
  if (fileType === "mat") return parseMatModel(bytes);
  if (fileType === "csv" || fileType === "tsv") return parseDelimitedModel(bytes, fileType);

  // xlfn keeps the _xlfn. prefix on formulas, so they can be written back as Excel stores them.
  // Dense sheets (rows of cell arrays) read faster and use less memory than one key per cell.
  // Dates stay serial numbers (cellDates off) and keep their number format (cellNF), so they read the same in every time zone.
  // A zip whose directory claims more entries than it holds is refused with a plain message
  // before SheetJS or the readers below see it (see zipGuard.ts).
  if (fileType === "xlsx" || fileType === "xlsm" || fileType === "xlsb" || fileType === "ods") checkZipDirectory(bytes);
  // SheetJS would copy each shared formula into every cell it covers (see limits.ts).
  if (fileType === "xlsx" || fileType === "xlsm") checkSharedFormulas(bytes);
  const read = fileType === "ods" ? odsForSheetJS(bytes) : bytes;
  const wb = XLSX.read(read, { type: "array", cellDates: false, cellNF: true, xlfn: true, dense: true } as XLSX.ParsingOptions);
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
  // SheetJS reads a CR LF in cell text as LF; the cells that had one get their text from the XML.
  const sstTexts = Array.isArray(sst) ? sst.map((x) => (typeof x?.t === "string" ? x.t : "")) : undefined;
  const lineBreaks = layout ? carriageReturnTexts(parts, layout, sstTexts) : null;
  parts.clear();
  const formulas: Map<string, string>[] = [];
  const sheets: Sheet[] = wb.SheetNames.map((name, si) => {
    const ws = wb.Sheets[name];
    const data = denseRows(ws);
    // Starts at A1 even if the used range doesn't, so references stay right.
    const { cells, kept, truncated } = gridOf(ws, data, dates);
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
    formulas.push(rawFormulas);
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
    return sheet;
  });
  // SheetJS holds the last shared-string table in a module variable until the next read.
  const strings = (wb as { Strings?: unknown }).Strings;
  if (Array.isArray(strings)) strings.length = 0;
  if (sheets.length === 0) sheets.push({ name: "Sheet1", cells: [[""]], editable: true });
  const model: Model = { fileType, sheets };
  if (date1904) model.date1904 = true;
  const names = definedNames(wb);
  if (names.length > 0) model.names = names;
  if (lineBreaks?.unreadable) model.lineBreaksLost = true;
  if (fileType === "xlsx" || fileType === "xlsm") {
    model.xlsx = openedPackage(bytes, fileType, sheets, formulas, layout, layoutError);
  }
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
    if (typeof n.Sheet === "number") name.Sheet = n.Sheet;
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
  return {
    fileType,
    bytes,
    // Without a readable layout the names SheetJS read still guard against a renamed sheet.
    sheetNames: layout?.sheetNames ?? sheets.map((s) => s.name),
    sheetParts: layout?.sheetParts ?? [],
    workbookPart: layout?.workbookPart ?? "",
    layoutError,
    // A truncated sheet is never saved (see Sheet.truncated), so it needs no copy to compare with.
    snapshot: sheets.map((s) => (s.truncated ? [] : s.cells.map((row) => row.slice()))),
    formulas,
  };
}

/**
 * Hot-exit backup bytes. An .xlsx/.xlsm backup holds the original package and
 * the grid text, so restoring it gives back exactly the model that was backed
 * up, including numeric-looking text and sheets whose formatting cannot be
 * patched. Other formats back up as a normal save.
 */
export function backupBytes(model: Model): Uint8Array {
  if (model.fileType === "csv" || model.fileType === "tsv") {
    const { text, format } = delimitedText(model);
    // Never refused: an unpaired surrogate the save would refuse is kept, so the edit is not lost.
    const utf8 = encodeText(text, "utf-8", format.bom);
    if (utf8 && format.encoding === "utf-8") return utf8;
    const body = utf8 ?? new Uint8Array(Buffer.from(format.bom ? "\ufeff" + text : text, "utf16le"));
    const flags = (utf8 ? "" : " utf-16le") + (format.strayBytes ? " stray-bytes" : "") + (format.mixedUtf8 ? " mixed-utf8" : "");
    const head = new TextEncoder().encode(`${format.encoding}${flags}\n`);
    const out = new Uint8Array(CSV_BACKUP_MAGIC.length + head.length + body.length);
    out.set(CSV_BACKUP_MAGIC, 0);
    out.set(head, CSV_BACKUP_MAGIC.length);
    out.set(body, CSV_BACKUP_MAGIC.length + head.length);
    return out;
  }
  const source = model.xlsx;
  if (!source || source.fileType !== model.fileType) return serializeModel(model).bytes;
  const json = new TextEncoder().encode(
    // Defined names are saved too: a row or column move adjusts them, and the package still holds the old ones.
    // The moves too: they say where each cell the rewrite keeps (see KeptCells) is now.
    JSON.stringify({ sheets: model.sheets.map((s) => ({ cells: s.cells, shifts: s.shifts ?? 0, moves: s.moves ?? [] })), names: model.names }),
  );
  const out = new Uint8Array(BACKUP_HEADER_BYTES + json.length + source.bytes.length);
  out.set(BACKUP_MAGIC, 0);
  new DataView(out.buffer).setUint32(BACKUP_MAGIC.length, json.length, true);
  out.set(json, BACKUP_HEADER_BYTES);
  out.set(source.bytes, BACKUP_HEADER_BYTES + json.length);
  return out;
}

function parseBackup(bytes: Uint8Array, fileType: "xlsx" | "xlsm"): Model {
  const damaged = () => new Error("This Sheet Editor backup is damaged and cannot be restored.");
  if (bytes.length < BACKUP_HEADER_BYTES) throw damaged();
  const jsonLength = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength).getUint32(BACKUP_MAGIC.length, true);
  const jsonEnd = BACKUP_HEADER_BYTES + jsonLength;
  if (jsonEnd > bytes.length) throw damaged();
  let saved: unknown;
  try {
    saved = JSON.parse(new TextDecoder("utf-8", { fatal: true }).decode(bytes.subarray(BACKUP_HEADER_BYTES, jsonEnd)));
  } catch {
    throw new Error("This Sheet Editor backup is damaged and cannot be restored.");
  }
  const model = parseModel(bytes.subarray(jsonEnd), fileType);
  const savedSheets = (saved as { sheets?: unknown })?.sheets;
  if (!Array.isArray(savedSheets) || savedSheets.length !== model.sheets.length) {
    throw new Error("This Sheet Editor backup does not match its file and cannot be restored.");
  }
  savedSheets.forEach((entry: { cells?: unknown; shifts?: unknown; moves?: unknown }, i) => {
    if (!isGrid(entry?.cells)) throw new Error("This Sheet Editor backup is damaged and cannot be restored.");
    const sheet = model.sheets[i];
    sheet.cells = entry.cells;
    if (typeof entry.shifts === "number" && entry.shifts > 0) sheet.shifts = entry.shifts;
    // Each logged move is one shift; a backup whose moves do not account for its shifts lost track of them.
    if (isMoves(entry.moves) && entry.moves.length === (sheet.shifts ?? 0)) {
      if (entry.moves.length > 0) sheet.moves = entry.moves.map((m) => ({ axis: m.axis, at: m.at, insert: m.insert }));
    } else if (sheet.shifts) {
      // A backup that does not say where rows and columns moved: the kept cells cannot be found.
      sheet.kept = undefined;
      model.keptLost = true;
    }
  });
  const names = (saved as { names?: unknown }).names;
  if (Array.isArray(names) && names.every((n) => typeof n?.Name === "string" && typeof n?.Ref === "string")) {
    model.names = names.map((n: DefinedName) => {
      const name: DefinedName = { Name: n.Name, Ref: n.Ref };
      if (typeof n.Sheet === "number") name.Sheet = n.Sheet;
      if (typeof n.Comment === "string") name.Comment = n.Comment;
      return name;
    });
  }
  return model;
}

function isMoves(value: unknown): value is SheetMove[] {
  return (
    Array.isArray(value) &&
    value.every((m) => (m?.axis === "row" || m?.axis === "col") && Number.isSafeInteger(m.at) && m.at >= 0 && typeof m.insert === "boolean")
  );
}

function isGrid(value: unknown): value is string[][] {
  return Array.isArray(value) && value.every((row) => Array.isArray(row) && row.every((v) => typeof v === "string"));
}

export type StructuralOp = "addRow" | "addCol" | "delRow" | "delCol";

/**
 * One undoable change to a grid that remembers only what it touches, so an
 * undo stack of many steps on a large sheet holds no copies of the sheet.
 * `redo` and `undo` change `cells` in place and must be called in turn.
 */
export interface GridStep {
  /** True when cells that held content move to another row or column. */
  movesCells: boolean;
  /** The row or column insert or delete, for a structural step. */
  move?: SheetMove;
  redo(cells: string[][]): void;
  undo(cells: string[][]): void;
}

/**
 * A row or column insert or delete at `index` (an insert with no index
 * appends). Returns null when the op changes nothing. Appending, or deleting
 * the last row or column, moves no cells.
 */
export function structuralStep(cells: string[][], op: StructuralOp, index: number | undefined): GridStep | null {
  const rows = cells.length;
  const width = cells.reduce((m, r) => Math.max(m, r.length), 1);
  switch (op) {
    case "addRow": {
      const at = Math.min(index ?? rows, rows);
      const rowWidth = cells[0]?.length || width;
      return {
        movesCells: at < rows,
        move: { axis: "row", at, insert: true },
        redo: (g) => void g.splice(at, 0, new Array(rowWidth).fill("")),
        undo: (g) => void g.splice(at, 1),
      };
    }
    case "addCol": {
      const at = Math.min(index ?? width, width);
      // Rows shorter than the insert point (ragged CSV rows) are left alone, then and on undo.
      const skipped = new Set<number>();
      cells.forEach((r, i) => {
        if (at > r.length) skipped.add(i);
      });
      return {
        movesCells: at < width,
        move: { axis: "col", at, insert: true },
        redo: (g) => g.forEach((r, i) => void (skipped.has(i) || r.splice(at, 0, ""))),
        undo: (g) => g.forEach((r, i) => void (skipped.has(i) || r.splice(at, 1))),
      };
    }
    case "delRow": {
      if (index === undefined || rows <= 1 || index >= rows) return null;
      let removed: string[] = [];
      return {
        movesCells: index < rows - 1,
        move: { axis: "row", at: index, insert: false },
        redo: (g) => void (removed = g.splice(index, 1)[0]),
        undo: (g) => void g.splice(index, 0, removed),
      };
    }
    case "delCol": {
      if (index === undefined || width <= 1 || index >= width) return null;
      // The removed value of each row; rows too short to have the column keep a hole.
      let removed: (string | undefined)[] = [];
      return {
        movesCells: index < width - 1,
        move: { axis: "col", at: index, insert: false },
        redo: (g) => {
          removed = g.map((r) => (index < r.length ? r.splice(index, 1)[0] : undefined));
        },
        undo: (g) =>
          g.forEach((r, i) => {
            if (removed[i] !== undefined) r.splice(index, 0, removed[i]!);
          }),
      };
    }
  }
}

/**
 * The grid after a row or column insert or delete at `index` (an insert with
 * no index appends). `movesCells` is true when cells that held content shift
 * position: appending or deleting the last row or column moves nothing.
 */
export function structuralEdit(
  cells: string[][],
  op: StructuralOp,
  index: number | undefined,
): { cells: string[][]; movesCells: boolean } {
  const after = cells.map((r) => r.slice());
  const step = structuralStep(after, op, index);
  step?.redo(after);
  return { cells: after, movesCells: step?.movesCells ?? false };
}

/**
 * Count a structural step that moved cells on the sheet (`forward` false for
 * its undo), so a save knows the original package cannot follow. A move that
 * takes back the one logged before it (insert then delete of the same row,
 * or the reverse) cancels it: the cells are back where the package has them.
 */
export function noteMove(sheet: Sheet, step: GridStep, forward: boolean): void {
  if (!step.movesCells || !step.move) return;
  const move: SheetMove = { ...step.move, insert: step.move.insert === forward };
  const log = (sheet.moves ??= []);
  const last = log[log.length - 1];
  if (last && last.axis === move.axis && last.at === move.at && last.insert !== move.insert) {
    log.pop();
    sheet.shifts = (sheet.shifts ?? 0) - 1;
  } else {
    log.push(move);
    sheet.shifts = (sheet.shifts ?? 0) + 1;
  }
}

/** Formula text, defined names and stored results a structural step changes, to apply after it and take back before its undo. */
export interface ReferenceStep {
  redo(model: Model): void;
  undo(model: Model): void;
}

/**
 * The formula changes that go with a row or column insert or delete on sheet
 * `si`: every formula on every sheet that points at a cell that moved is
 * adjusted the way Excel adjusts it, and so are the defined names. The
 * stored results move with their cells. Only the formulas that change are
 * remembered. CSV, TSV and .mat keep "=" as text and get no changes.
 */
export function referenceStep(model: Model, si: number, step: GridStep): ReferenceStep {
  const none: ReferenceStep = { redo: () => undefined, undo: () => undefined };
  const move = step.move;
  if (!move || model.fileType === "csv" || model.fileType === "tsv" || model.fileType === "mat") return none;
  // A row or column added after the last one is not an insert: nothing moves, so no reference changes.
  if (move.insert && !step.movesCells) return none;
  const sheetName = model.sheets[si]?.name ?? "";
  /**
   * The formulas the move changes, in flat arrays to keep the undo step small:
   * sheet, row and column of each (after the move) in `at`, and its texts.
   */
  let changes: { at: Int32Array; before: string[]; after: string[] } | null = null;
  let fcBefore: (Record<string, [string, unknown]> | undefined)[] = [];
  let fcAfter: (Record<string, [string, unknown]> | undefined)[] = [];
  let namesBefore: DefinedName[] | undefined;
  let namesAfter: DefinedName[] | undefined;
  // The cells and the formula cache hold the same texts, so each is adjusted once (per sheet kind).
  let memo: [Map<string, string>, Map<string, string>] | null = null;
  const moved = (text: string, local: boolean) => {
    const seen = memo![local ? 0 : 1];
    let out = seen.get(text);
    if (out === undefined) {
      const formula = text.slice(1);
      const after = movedFormula(formula, move, sheetName, local);
      out = after === formula ? text : "=" + after;
      seen.set(text, out);
    }
    return out;
  };
  return {
    redo(m) {
      if (changes === null) {
        const at: number[] = [];
        const before: string[] = [];
        const after: string[] = [];
        memo = [new Map(), new Map()];
        // Text that reads like a formula ("=A1 note") is not one, and does not change.
        const asText = m.sheets.map((s, k) => textNotFormulas(s, k === si ? move : undefined));
        fcBefore = m.sheets.map((s) => s.fc);
        fcAfter = m.sheets.map((s, k) => (s.fc ? movedCache(s.fc, k === si ? move : null, (t) => moved(t, k === si)) : undefined));
        m.sheets.forEach((s, k) => {
          s.cells.forEach((row, r) =>
            row.forEach((text, c) => {
              if (text.length < 2 || text[0] !== "=" || asText[k]?.has(`${r}:${c}`)) return;
              const next = moved(text, k === si);
              if (next === text) return;
              at.push(k, r, c);
              before.push(text);
              after.push(next);
            }),
          );
        });
        namesBefore = m.names;
        namesAfter = m.names?.map((n) => {
          const ref = movedFormula(n.Ref, move, sheetName, false);
          return ref === n.Ref ? n : { ...n, Ref: ref };
        });
        memo = null;
        changes = { at: Int32Array.from(at), before, after };
      }
      for (let i = 0; i < changes.before.length; i++) {
        const row = m.sheets[changes.at[3 * i]]?.cells[changes.at[3 * i + 1]];
        const c = changes.at[3 * i + 2];
        if (row && row[c] === changes.before[i]) row[c] = changes.after[i];
      }
      m.sheets.forEach((s, k) => {
        if (s.fc === fcBefore[k]) s.fc = fcAfter[k];
      });
      if (m.names === namesBefore) m.names = namesAfter;
    },
    undo(m) {
      for (let i = 0; changes && i < changes.before.length; i++) {
        const row = m.sheets[changes.at[3 * i]]?.cells[changes.at[3 * i + 1]];
        const c = changes.at[3 * i + 2];
        if (row && row[c] === changes.after[i]) row[c] = changes.before[i];
      }
      m.sheets.forEach((s, k) => {
        if (s.fc === fcAfter[k]) s.fc = fcBefore[k];
      });
      if (m.names === namesAfter) m.names = namesBefore;
    },
  };
}

/**
 * A sheet's formula cache after a move: keys follow their cells when `move`
 * is set (this is the moved sheet), and each formula text is adjusted.
 * Entries for deleted cells are dropped. The same object comes back when
 * nothing changes, so an undo step holds no copy of it.
 */
function movedCache(
  fc: Record<string, [string, unknown]>,
  move: SheetMove | null,
  adjust: (text: string) => string,
): Record<string, [string, unknown]> {
  const out: Record<string, [string, unknown]> = {};
  let changed = false;
  const rows = move?.axis === "row";
  for (const key in fc) {
    const entry = fc[key];
    let outKey = key;
    if (move) {
      const colon = key.indexOf(":");
      const pos = rows ? Number(key.slice(0, colon)) : Number(key.slice(colon + 1));
      const next = !move.insert && pos === move.at ? -1 : move.insert ? (pos >= move.at ? pos + 1 : pos) : pos > move.at ? pos - 1 : pos;
      if (next < 0) {
        changed = true;
        continue;
      }
      if (next !== pos) {
        changed = true;
        outKey = rows ? next + key.slice(colon) : key.slice(0, colon + 1) + next;
      }
    }
    const formula = adjust(entry[0]);
    if (formula !== entry[0]) changed = true;
    out[outKey] = formula === entry[0] ? entry : [formula, entry[1]];
  }
  return changed ? out : fc;
}

/**
 * Paste `block` with its top-left cell at (row, col). Rows and columns grow
 * to fit, unless `clip` keeps the grid its size (a .mat variable). The step
 * remembers only the values it overwrote and how long each row was.
 */
export function pasteStep(cells: string[][], row: number, col: number, block: string[][], clip: boolean): GridStep {
  const rowCount = cells.length;
  const width = cells[0]?.length || 1;
  /** Per pasted row that existed: its length before, and the values the paste replaced. */
  let before: { length: number; values: string[] }[] = [];
  return {
    movesCells: false,
    redo(g) {
      before = [];
      for (let i = 0; i < block.length; i++) {
        const r = row + i;
        if (clip && r >= g.length) break;
        while (g.length <= r) g.push(new Array(width).fill(""));
        const line = g[r];
        if (r < rowCount) before.push({ length: line.length, values: line.slice(col, col + block[i].length) });
        for (let j = 0; j < block[i].length; j++) {
          const c = col + j;
          if (clip && c >= line.length) break;
          while (line.length <= c) line.push("");
          line[c] = block[i][j];
        }
      }
    },
    undo(g) {
      before.forEach(({ length, values }, i) => {
        const line = g[row + i];
        if (!line) return;
        for (let j = 0; j < values.length; j++) line[col + j] = values[j];
        line.length = length;
      });
      g.length = rowCount;
    },
  };
}

function parseMatModel(bytes: Uint8Array): Model {
  const file = parseMat(bytes);
  const vars = file.variables.filter((v) => v.visible);
  const sheets: Sheet[] = vars.map((v) => ({
    name: v.name || "(unnamed)",
    cells: v.editable ? v.data.map((r) => r.slice()) : [[v.note || `${v.className}, read only`]],
    editable: v.editable,
    note: v.note,
  }));
  if (sheets.length === 0) {
    sheets.push({
      name: "(no variables)",
      cells: [[""]],
      editable: false,
      note: "No supported variables found in this .mat file.",
    });
  }
  // Saving re-encodes only the variables that changed, against the grids the parse made.
  // Those are never changed: the sheets hold copies of their rows.
  const original = vars.map((v) => v.data);
  return { fileType: "mat", sheets, mat: { file, sheetVars: vars, original } };
}

const CHAR_ROWS =
  "a char array is one text cell per row, in column A. Type or paste each row's whole text there; " +
  "a longer row widens the array and pads the other rows with spaces.";

/** Why a row or column op cannot be done on sheet `si` of a .mat file, or undefined when it can. */
export function matOpProblem(model: Model, si: number, op: string): string | undefined {
  const v = model.fileType === "mat" ? model.mat?.sheetVars[si] : undefined;
  if (v?.editable && v.className === "char" && op === "addCol") return `Sheet Editor did not add a column to ${v.name}: ${CHAR_ROWS}`;
  return undefined;
}

/**
 * Why `text` typed at (row, col) of sheet `si` of a .mat file cannot be
 * stored there, or undefined when it can (or the file is not a .mat).
 */
export function matCellProblem(model: Model, si: number, row: number, col: number, text: string): string | undefined {
  const v = model.fileType === "mat" ? model.mat?.sheetVars[si] : undefined;
  if (!v || !v.editable) return undefined;
  if (v.className === "char") return col > 0 ? `Sheet Editor did not change ${v.name}: ${CHAR_ROWS}` : undefined;
  const problem = matValueProblem(v.className, text);
  return problem && `Sheet Editor did not change ${v.name}(${row + 1},${col + 1}): ${problem}`;
}

/**
 * Why a paste of `block` at (row, col) of sheet `si` of a .mat file cannot
 * be taken, or undefined. Only the cells the paste keeps are checked: it is
 * clipped to the variable (see pasteStep).
 */
export function matPasteProblem(model: Model, si: number, row: number, col: number, block: string[][]): string | undefined {
  const v = model.fileType === "mat" ? model.mat?.sheetVars[si] : undefined;
  const cells = model.sheets[si]?.cells;
  if (!v || !v.editable || !cells) return undefined;
  if (v.className === "char") {
    // Clipping would drop the text pasted past column A without a word.
    const past = block.some((line, i) => row + i < cells.length && col + line.length > 1);
    return past ? `Sheet Editor did not paste into ${v.name}: ${CHAR_ROWS}` : undefined;
  }
  const refs: string[] = [];
  let first: string | undefined;
  for (let i = 0; i < block.length && row + i < cells.length; i++) {
    const width = cells[row + i].length;
    for (let j = 0; j < block[i].length && col + j < width; j++) {
      const problem = matValueProblem(v.className, block[i][j]);
      if (!problem) continue;
      first ??= problem;
      refs.push(XLSX.utils.encode_cell({ r: row + i, c: col + j }));
    }
  }
  return first && `Sheet Editor did not paste into ${v.name}: ${refs.length === 1 ? "cell" : "cells"} ${cellList(refs)} would not hold what was pasted there. ${first}`;
}

/** True when two grids have the same rows, each of the same length and text. */
function sameRows(a: string[][], b: string[][] | undefined): boolean {
  if (!b || a.length !== b.length) return false;
  for (let r = 0; r < a.length; r++) {
    const x = a[r];
    const y = b[r];
    if (x.length !== y.length) return false;
    for (let c = 0; c < x.length; c++) if (x[c] !== y[c]) return false;
  }
  return true;
}

/** Grid text to a typed SheetJS value. Numeric-looking text is stored as a number. */
function typedValue(text: string): string | number | boolean {
  if (text === "") return "";
  const t = text.trim();
  // Any case, as the formula engine and Excel read it: "True" is TRUE.
  if (/^true$/i.test(t)) return true;
  if (/^false$/i.test(t)) return false;
  if (/^-?\d+(\.\d+)?([eE][+-]?\d+)?$/.test(t)) {
    const n = Number(t);
    if (Number.isFinite(n)) return n;
  }
  return text;
}

function storedFallback(model: Model): Fallback {
  return (si, r, c, raw) => {
    const hit = model.sheets[si]?.fc?.[`${r}:${c}`];
    return hit && hit[0] === raw ? hit[1] : undefined;
  };
}

/**
 * Write each formula cell with its computed result (and the formula, where the format keeps it).
 * A formula Excel cannot read is left out, so its cell is saved as its text.
 */
function applyFormulas(
  ws: XLSX.WorkSheet,
  sheet: Sheet,
  si: number,
  engine: FormulaEngine,
  fileType: FileType,
  invalid: string[],
  asText: Set<string> | null,
  errorResults: string[],
) {
  const keepsFormula = fileType === "xlsx" || fileType === "xlsm" || fileType === "ods";
  // Formulas read from the file are written back even where the syntax check would doubt them.
  const trusted = lazy(() => fileFormulas(sheet));
  for (let r = 0; r < sheet.cells.length; r++) {
    const row = sheet.cells[r];
    for (let c = 0; c < row.length; c++) {
      const raw = row[c];
      if (!Formula.isFormula(raw) || asText?.has(`${r}:${c}`)) continue;
      if (refusedFormula(raw, trusted)) {
        invalid.push(`${sheet.name}!${XLSX.utils.encode_cell({ r, c })}`);
        continue;
      }
      const v = engine.value(si, r, c);
      let cell: XLSX.CellObject;
      if (v instanceof Formula.XlErr) {
        const code = Formula.ERRCODES[v.code];
        if (fileType === "ods") {
          // SheetJS's .ods writer leaves out an error cell, formula and all: the formula is kept with the error as its text.
          cell = { t: "s", v: v.code };
          errorResults.push(`${sheet.name}!${XLSX.utils.encode_cell({ r, c })}`);
        } else cell = code === undefined ? { t: "n", v: 0 } : { t: "e", v: code, w: v.code };
      } else if (typeof v === "number") cell = { t: "n", v };
      else if (typeof v === "boolean") cell = { t: "b", v };
      else cell = { t: "s", v: String(v) };
      const isPackage = fileType === "xlsx" || fileType === "xlsm";
      if (isPackage && cell.t === "s") cell.v = escapeEncodedUnderscores(String(cell.v));
      if (keepsFormula) {
        // Excel's own spelling of the formula (with _xlfn. prefixes) is written to xlsx/xlsm only.
        cell.f = isPackage ? escapeFormulaText(storedFormula(raw.slice(1))) : raw.slice(1);
      }
      // Dense: rows of cells, not one property per "A1" key.
      (ws["!data"]![r] ??= [])[c] = cell;
    }
  }
}

/** Where a delimited file's cells hold text `encoding` cannot store, as A1 references. */
function unrepresentableCells(cells: string[][], encoding: TextEncodingName, strayBytes = false): string[] {
  const refs: string[] = [];
  cells.forEach((row, r) =>
    row.forEach((v, c) => {
      if (v && !representable(v, encoding, strayBytes)) refs.push(XLSX.utils.encode_cell({ r, c }));
    }),
  );
  return refs;
}

function nameList(names: string[]): string {
  const shown = names.slice(0, 5).map((n) => `"${n}"`);
  return shown.join(", ") + (names.length > 5 ? ` and ${names.length - 5} more` : "");
}

function cellList(refs: string[]): string {
  return refs.slice(0, 5).join(", ") + (refs.length > 5 ? ` and ${refs.length - 5} more` : "");
}

const ENCODING_NAMES: Record<TextEncodingName, string> = {
  "utf-8": "UTF-8",
  "windows-1252": "Windows-1252",
  "utf-16le": "UTF-16LE",
  "utf-16be": "UTF-16BE",
};

/** True for a CSV/TSV read as Windows-1252 that also holds UTF-8 characters (see DelimitedFormat.mixedUtf8). */
export function mixedEncoding(model: Model): boolean {
  return !!model.delimited?.format.mixedUtf8;
}

/** Bytes a CSV/TSV read as UTF-8 had that are not UTF-8 (see DelimitedFormat.strayBytes); 0 for other files. */
export function strayByteCount(model: Model): number {
  const delimited = model.delimited;
  return delimited?.format.strayBytes && delimited.source ? countStrayBytes(delimited.source.text) : 0;
}

function delimitedText(model: Model, changes?: SourceChanges): { text: string; format: DelimitedFormat; cells: string[][] } {
  const delimiter = model.fileType === "tsv" ? "\t" : ",";
  const format: DelimitedFormat = model.delimited?.format ?? { bom: false, eol: "\n", trailingNewline: true, encoding: "utf-8" };
  const cells = model.sheets[0]?.cells ?? [[""]];
  return { text: serializeDelimited(cells, delimiter, format, model.delimited?.source, changes), format, cells };
}

/**
 * A CSV/TSV in the encoding it was read in. When edited cells hold characters
 * that encoding cannot store, the bytes are UTF-8 and `encodingWarning` says
 * so; text no encoding can write (an unpaired surrogate) is refused.
 */
function serializeDelimitedModel(model: Model): SerializeResult {
  const changes: SourceChanges = { fresh: [], dropped: [], inOrder: true };
  const { text, format, cells } = delimitedText(model, changes);
  const encoding = format.encoding;
  const one = model.oneOf;
  const sheetWarning = one
    ? `A .${model.fileType} file holds one ${one.noun}, so this writes only "${one.name}", the ${one.noun} on screen. ` +
      `The other ${one.others.length === 1 ? one.noun : `${one.others.length} ${one.noun}s`} (${nameList(one.others)}) will not be in it.`
    : undefined;
  // Workbook text that reads like a formula ("=x", "+A1", "@SUM(..)") is written as that text, which another program may run.
  const formulaText = cellNote(
    model.runnable ?? [],
    (keys) =>
      `Cell(s) ${cellList(keys)} hold text that starts with "=", "+", "-" or "@", and the .${model.fileType} file holds that text as it is. ` +
      "Excel and other spreadsheet programs that open it may run them as formulas.",
  );
  const formulaTextWarning = formulaText?.text(formulaText.keys);
  // Earlier versions wrote a workbook's true/false cells as true and false; say that they are now TRUE and FALSE.
  const bool = cellNote(
    model.booleans ?? [],
    (keys) => `Cell(s) ${cellList(keys)} hold true/false values, which the .${model.fileType} file holds as TRUE and FALSE, as Excel writes them.`,
  );
  let mixed = !!format.mixedUtf8;
  let bytes = encodeText(text, encoding, format.bom, format.strayBytes, mixed);
  // The open stops looking for UTF-8 characters early; when an edit needs one, look in the whole file.
  if (!bytes && encoding === "windows-1252" && !mixed && cp1252HoldsUtf8(text)) {
    mixed = true;
    bytes = encodeText(text, encoding, format.bom, false, true);
  }
  // Only a file whose encoding was a guess can read back otherwise; UTF-8 and UTF-16 files always read the same.
  if (bytes) {
    // A Windows-1252 file that gets no UTF-8 character reads back the same whenever it is read as Windows-1252 again.
    const sure = encoding === "windows-1252" && !mixed && readsAsCp1252(bytes, format.bom);
    let reread: CellNote | undefined;
    if (!sure && (encoding === "windows-1252" || format.strayBytes)) {
      // Most saves are known to read back the same from the rows written afresh alone.
      const quick = rereadsSame(bytes, { ...format, mixedUtf8: mixed }, model.delimited?.source, changes);
      if (quick !== true) reread = rereadNote(bytes, text, format.bom, model, quick);
    }
    return {
      bytes,
      sheetWarning,
      formulaTextWarning,
      rereadWarning: reread?.text(reread.keys),
      cellNotes: { formulaText, bool, reread },
    };
  }
  const utf8 = encodeText(text, "utf-8", format.bom);
  if (!utf8) {
    const refs = unrepresentableCells(cells, "utf-8", format.strayBytes);
    throw new Error(
      `Sheet Editor cannot save cell(s) ${cellList(refs)}: they hold a broken character (an unpaired UTF-16 surrogate) ` +
        "that no text encoding can store. Retype those cells, then save again.",
    );
  }
  const refs = unrepresentableCells(cells, encoding);
  return {
    bytes: utf8,
    sheetWarning,
    formulaTextWarning,
    cellNotes: { formulaText, bool },
    encoding: "utf-8",
    encodingWarning:
      `This file was read as ${ENCODING_NAMES[encoding]}, which cannot store the characters in cell(s) ${cellList(refs)}. ` +
      `Saving will write the whole file as UTF-8 instead, every character as the grid shows it, so check that its accented letters look right there; ` +
      `programs that expect ${ENCODING_NAMES[encoding]} may then show them wrongly.`,
  };
}

/** Text for the question to show, with each unpaired surrogate (a stray byte) as U+FFFD, the way the grid shows it. */
function shown(text: string): string {
  const short = text.length > 40 ? text.slice(0, 40) + "\u2026" : text;
  return short.replace(/[\ud800-\udbff](?![\udc00-\udfff])|(?<![\ud800-\udbff])[\udc00-\udfff]/g, "\ufffd");
}

/**
 * Says how a CSV/TSV whose encoding was guessed would read when opened again,
 * when that is not as `text` (with `bom`): the guess would come out another
 * way, or stray bytes would join into a character. Undefined when it reads back the same.
 */
function rereadNote(bytes: Uint8Array, text: string, bom: boolean, model: Model, differ?: Map<number, string>): CellNote | undefined {
  const delimiter = model.fileType === "tsv" ? "\t" : ",";
  const cells = model.sheets[0]?.cells ?? [];
  let back: { bom: boolean; strayBytes?: boolean; mixedUtf8?: boolean; encoding: TextEncodingName };
  // Row by row: the file reads the same way, and only these rows (as text) read otherwise.
  let readRow: (r: number) => string[];
  let nRows: number;
  if (differ) {
    const f = model.delimited!.format;
    back = { bom, strayBytes: f.strayBytes, encoding: f.encoding, mixedUtf8: f.mixedUtf8 };
    const read = new Map([...differ].map(([r, line]) => [r, parseDelimited(Buffer.from(line, "utf16le"), delimiter, "utf-16le").rows[0] ?? [""]]));
    readRow = (r) => read.get(r) ?? cells[r] ?? [];
    nRows = cells.length;
  } else {
    const decoded = decodeText(bytes);
    back = decoded;
    if (decoded.text === text && decoded.bom === bom) return undefined;
    const rows = parseDelimited(bytes, delimiter).rows;
    readRow = (r) => rows[r] ?? [];
    nRows = Math.max(rows.length, cells.length);
  }
  // Key: the cell, then what it holds now and what it will read as.
  const keys: string[] = [];
  for (let r = 0; r < nRows; r++) {
    if (differ && !differ.has(r)) continue;
    const a = cells[r] ?? [];
    const b = readRow(r);
    for (let c = 0; c < Math.max(a.length, b.length); c++) {
      if ((a[c] ?? "") === (b[c] ?? "")) continue;
      keys.push(`${XLSX.utils.encode_cell({ r, c })}\u0000${a[c] ?? ""}\u0000${b[c] ?? ""}`);
    }
  }
  const how = back.strayBytes
    ? "UTF-8 with bytes that are not UTF-8"
    : back.mixedUtf8
      ? "Windows-1252 (it holds UTF-8 characters too)"
      : ENCODING_NAMES[back.encoding];
  const mark = back.bom && !bom ? ", and its first character will be taken for a byte order mark and dropped" : "";
  const head = `When this file is opened again, it will not read as it does now: it will be read as ${how}${mark}.`;
  // A change no cell shows (the byte order mark alone) is one key of its own.
  if (keys.length === 0) keys.push(`\u0000${how}${mark}`);
  return {
    keys,
    text: (some) => {
      const named = some.filter((k) => refOf(k) !== "");
      if (named.length === 0) return head;
      const [ref, now, then] = named[0].split("\u0000");
      return `${head} Cell(s) ${cellList(named.map(refOf))} will read differently, so ${ref} will show "${shown(then)}" instead of "${shown(now)}".`;
    },
  };
}

export function serializeModel(model: Model): SerializeResult {
  refuseTruncated(model.sheets);
  if (model.fileType === "mat" && model.mat) {
    const { file, sheetVars, original } = model.mat;
    const edited = new Map<MatVariable, MatEdit>();
    model.sheets.forEach((sheet, i) => {
      const v = sheetVars[i];
      if (!v || !v.editable) return;
      const cells = v.className === "char" ? sheet.cells.map((r) => [r[0] ?? ""]) : sheet.cells;
      if (sameRows(cells, original[i])) return;
      const edit: MatEdit = { cells, original: original[i] };
      // Rows and columns that moved: the writer copies each unedited element to its new place.
      const moves = sheet.moves;
      if (moves?.length) {
        const cols0 = original[i][0]?.length ?? 0;
        edit.rowTo = Int32Array.from({ length: original[i].length }, (_, r) => follow(r, moves, "row"));
        edit.colTo = Int32Array.from({ length: cols0 }, (_, c) => follow(c, moves, "col"));
      }
      edited.set(v, edit);
    });
    return { bytes: writeMat(file, edited) };
  }
  if (model.fileType === "csv" || model.fileType === "tsv") return serializeDelimitedModel(model);

  // Same format as opened: patch the original package so only edited cells change.
  // `invalid` collects the cells whose formulas Excel cannot read; they are saved as text.
  const invalid: string[] = [];
  const truncated: string[] = [];
  const broken: string[] = [];
  const textErrors: string[] = [];
  const errorFormulas: string[] = [];
  const retypedText: string[] = [];
  const notes = () => {
    const from = model.delimited?.delimiter === "\t" ? "tsv" : "csv";
    const cellNotes = {
      // Key: the cell, the text and what it was saved as; only the named ones are spelled out.
      type: cellNote(retypedText, (keys) => {
        const named = keys.slice(0, 5).map((k) => {
          const [ref, raw, as] = k.split("\u0000");
          return `${ref} ("${raw}" as ${as})`;
        });
        return (
          `Sheet Editor saved ${keys.length} cell(s) of the .${from} text as numbers or TRUE/FALSE, ` +
          `which do not read back as the text they had: ${named.join(", ")}${keys.length > 5 ? ` and ${keys.length - 5} more` : ""}.`
        );
      }),
      formula: cellNote(invalid, invalidFormulaNote),
      text: cellNote(truncated, truncatedNote),
      char: cellNote(broken, (keys) => brokenNote(keys, model.fileType)),
      value: cellNote(
        [...textErrors.map((r) => `${r}\u0000value`), ...errorFormulas.map((r) => `${r}\u0000formula`)],
        (keys) =>
          errorTextNote(
            model.fileType,
            keys.filter((k) => k.endsWith("\u0000value")).map(refOf),
            keys.filter((k) => k.endsWith("\u0000formula")).map(refOf),
          ),
      ),
    };
    const all = (n?: CellNote) => n?.text(n.keys);
    return {
      cellNotes,
      typeWarning: all(cellNotes.type),
      formulaWarning: all(cellNotes.formula),
      textWarning: all(cellNotes.text),
      charWarning: all(cellNotes.char),
      valueWarning: all(cellNotes.value),
    };
  };
  // A restored backup that lost track of moved cells: their original types are not known (see KeptCells).
  const lost = model.keptLost
    ? " Cells that rows and columns moved before this window was restored are saved from their text, so text that looks like a number or a date may be saved as one."
    : "";
  // Cells whose CR LF the open could not read (see carriageReturnTexts) hold LF only: a save that writes them
  // from their text (a rebuild, or rows or columns moved) asks first, through the same question as other characters.
  const lineBreaksLost = () => void (model.lineBreaksLost && broken.push("\u0000linebreaks"));
  const source = model.xlsx;
  if (source && source.fileType === model.fileType) {
    try {
      const bytes = patchPackage(model, source, invalid, truncated);
      if (model.sheets.some((sh) => sh.moves?.length)) lineBreaksLost();
      return { bytes, ...notes() };
    } catch (err) {
      if (!(err instanceof XlsxPatchError)) throw err;
      invalid.length = 0;
      truncated.length = 0;
      lineBreaksLost();
      const warning =
        `Sheet Editor cannot keep the original formatting of this workbook (${err.message}), ` +
        `so saving rebuilds it from its cell values. ${rewriteNote(model.fileType)}` +
        lost;
      return { bytes: rewriteWorkbook(model, invalid, truncated, broken, textErrors, errorFormulas, retypedText), warning, ...notes() };
    }
  }
  const bytes = rewriteWorkbook(model, invalid, truncated, broken, textErrors, errorFormulas, retypedText);
  lineBreaksLost();
  // A workbook always loses its formatting here; a file made from a CSV or .mat has none to lose.
  const warning = model.convertedFrom
    ? `Saving the .${model.convertedFrom} workbook as .${model.fileType} rebuilds it from its cell values. ${rewriteNote(model.fileType)}` + lost
    : !model.bare && (model.fileType === "xls" || model.fileType === "xlsb" || model.fileType === "ods")
      ? `Saving rebuilds this .${model.fileType} file from its cell values. ${rewriteNote(model.fileType)}` + lost
      : undefined;
  return { bytes, warning, ...notes() };
}

/**
 * What a rewrite from cell values (rewriteWorkbook) keeps and drops in a
 * file of `fileType`, as checked by rewriting workbooks that had each.
 */
export function rewriteNote(fileType: FileType): string {
  const pkg = fileType === "xlsx" || fileType === "xlsm";
  // SheetJS writes formulas into .xlsx, .xlsm and .ods only, and defined names go into .xlsx and .xlsm only.
  const formulas = pkg || fileType === "ods";
  const kept = [`cell values (text, numbers, true/false, dates as dates${fileType === "ods" ? "" : " and error values"})`];
  if (formulas) kept.push("formulas");
  if (pkg) kept.push("defined names");
  const keptText = kept.length === 1 ? kept[0] : `${kept.slice(0, -1).join(", ")} and ${kept[kept.length - 1]}`;
  // The rewrite writes cells, defined names and the 1904 date flag, nothing else.
  return (
    `It keeps only the sheets, their ${keptText}. ` +
    "Everything else is dropped, including other number formats, fonts, colours, borders, rich text, column widths, " +
    "row heights, merged cells, hidden rows, columns and sheets (they become visible), frozen panes, autofilters, " +
    "comments, hyperlinks, data validation, conditional formatting, sheet protection, print settings, outline groups, " +
    `images, charts, tables, pivot tables${pkg ? "" : ", defined names"} and macros.` +
    (formulas
      ? " Array formulas become ordinary formulas, and the other cells of a multi-cell array keep only their values."
      : " Formulas are saved as their last values.") +
    (fileType === "ods" ? " Error values, and the error results of formulas, are saved as text." : "")
  );
}

/**
 * Warning text for the error values an .ods rebuild wrote as text: kept error
 * values (`values`) and formulas whose result is an error (`formulas`, kept
 * with the error as their text).
 */
function errorTextNote(fileType: FileType, values: string[], formulas: string[]): string | undefined {
  if (values.length === 0 && formulas.length === 0) return undefined;
  const parts: string[] = [];
  if (values.length) {
    parts.push(
      `Sheet Editor saved ${values.length} error value(s) as text, because an .${fileType} cell holds an error only as a formula's result: ${cellList(values)}.`,
    );
  }
  if (formulas.length) {
    parts.push(
      `The formula(s) in cell(s) ${cellList(formulas)} give an error; each is kept, with its error saved as its text.`,
    );
  }
  parts.push(
    "Formulas that test for errors (ISERROR, IFERROR, ISNA, IFNA) see such text, not an error, once the file is opened again, so their results can change.",
  );
  return parts.join(" ");
}

/** Warning text for cell text that was cut to Excel's limit. */
function truncatedNote(refs: string[]): string | undefined {
  if (refs.length === 0) return undefined;
  const shown = refs.slice(0, 5).join(", ");
  const more = refs.length > 5 ? ` and ${refs.length - 5} more` : "";
  return `Sheet Editor cut ${refs.length} cell(s) to Excel's limit of 32,767 characters: ${shown}${more}.`;
}

/** Characters an .ods cell cannot keep: a carriage return, and the control characters XML cannot hold. */
const ODS_LOST_CHAR = /[\x00-\x08\x0b-\x0d\x0e-\x1f\ufffe\uffff]/;

/**
 * Warning text for cells whose unpaired surrogates the format cannot store;
 * keys ending in NUL "control" are .ods cells with a carriage return or a control character.
 */
function brokenNote(keys: string[], fileType: FileType): string | undefined {
  const controls = keys.filter((k) => k.endsWith("\u0000control")).map(refOf);
  const refs = keys.filter((k) => !k.endsWith("\u0000control") && k !== "\u0000linebreaks");
  const parts: string[] = [];
  if (keys.includes("\u0000linebreaks")) {
    parts.push(
      "Some cells have a line break written as a carriage return and line feed that Sheet Editor could not read, " +
        "so this save writes them with a line feed only and the carriage return is lost.",
    );
  }
  if (controls.length) {
    parts.push(
      `Cell(s) ${cellList(controls)} hold a carriage return or another control character, which an .ods file cannot hold: ` +
        'saving writes each as text such as "_x000d_", and other programs read a carriage return there as a space.',
    );
  }
  const strays = strayNote(refs, fileType);
  if (strays) parts.push(strays);
  return parts.length ? parts.join(" ") : undefined;
}

function strayNote(refs: string[], fileType: FileType): string | undefined {
  if (refs.length === 0) return undefined;
  const what = `Cell(s) ${cellList(refs)} hold bytes that are not valid UTF-8, or a broken character, shown as \ufffd. `;
  if (fileType === "xls" || fileType === "xlsb") {
    return (
      what +
      `A .${fileType} file cannot store a byte that is not text: saving writes each as a broken character (an unpaired UTF-16 surrogate), not the byte, ` +
      "so the original bytes are lost and other programs may show or treat that character differently."
    );
  }
  return what + `A .${fileType} file cannot store them, so saving writes each as U+FFFD (\ufffd) and the original bytes are lost.`;
}

/** Text cut to the length Excel holds in a cell, without splitting a surrogate pair. */
function clampText(text: string, ref: () => string, truncated: string[]): string {
  if (text.length <= MAX_CELL_CHARS) return text;
  truncated.push(ref());
  const cut = text.slice(0, MAX_CELL_CHARS);
  return /[\uD800-\uDBFF]$/.test(cut) ? cut.slice(0, -1) : cut;
}

/** Warning text for formulas that were saved as plain text because Excel cannot read them. */
function invalidFormulaNote(refs: string[]): string | undefined {
  if (refs.length === 0) return undefined;
  const shown = refs.slice(0, 5).join(", ");
  const more = refs.length > 5 ? ` and ${refs.length - 5} more` : "";
  return `Sheet Editor saved ${refs.length} formula(s) as plain text because Excel cannot read them: ${shown}${more}.`;
}

/**
 * Write only the cells that differ from the opened snapshot. Returns the
 * original bytes when nothing changed. Throws XlsxPatchError when the
 * original package cannot be patched safely.
 */
function patchPackage(model: Model, source: XlsxSource, invalid: string[], truncated: string[]): Uint8Array {
  const sameSheets =
    model.sheets.length === source.sheetNames.length &&
    model.sheets.every((sheet, i) => sheet.name === source.sheetNames[i]);
  if (!sameSheets) throw new XlsxPatchError("the sheet list changed");
  // A moved cell keeps its formatting in the original package, so a shifted sheet is rewritten,
  // unless the grid is back as it was opened (an insert deleted again): then nothing changed.
  if (model.sheets.some((sheet) => (sheet.shifts ?? 0) > 0)) {
    if (model.sheets.every((sheet, si) => sameGrid(sheet.cells, source.snapshot[si] ?? []))) return source.bytes;
    throw new XlsxPatchError("rows or columns were inserted or deleted, and the formatting cannot follow them");
  }

  const engine = lazy(() => engineOf(model));
  const updates: CellUpdate[] = [];
  const sheetCount = Math.max(model.sheets.length, source.snapshot.length);
  for (let si = 0; si < sheetCount; si++) {
    const before = source.snapshot[si] ?? [];
    const after = model.sheets[si]?.cells ?? [];
    const trusted = lazy(() => fileFormulas(model.sheets[si]));
    const rows = Math.max(before.length, after.length);
    for (let r = 0; r < rows; r++) {
      const cols = Math.max(before[r]?.length ?? 0, after[r]?.length ?? 0);
      for (let c = 0; c < cols; c++) {
        const text = after[r]?.[c] ?? "";
        if (text === (before[r]?.[c] ?? "")) continue;
        const ref = () => `${model.sheets[si].name}!${XLSX.utils.encode_cell({ r, c })}`;
        const refused = refusedFormula(text, trusted);
        if (refused) invalid.push(ref());
        const kept = clampText(text, ref, truncated);
        updates.push({ sheet: si, row: r, col: c, content: cellContent(kept, si, r, c, engine, refused), text: kept });
      }
    }
  }
  if (updates.length === 0) return source.bytes;

  if (source.layoutError !== undefined) throw new XlsxPatchError(source.layoutError);
  return patchXlsx({
    bytes: source.bytes,
    workbookPart: source.workbookPart,
    sheetParts: source.sheetParts,
    formulas: source.formulas,
    updates,
  });
}

function lazy<T>(make: () => T): () => T {
  let value: T | undefined;
  let made = false;
  return () => {
    if (!made) {
      value = make();
      made = true;
    }
    return value as T;
  };
}

/** The XML content for one edited cell. Formulas carry their computed result. */
/** True when every cell of two grids holds the same text (missing cells count as empty). */
function sameGrid(a: string[][], b: string[][]): boolean {
  const rows = Math.max(a.length, b.length);
  for (let r = 0; r < rows; r++) {
    const x = a[r] ?? [];
    const y = b[r] ?? [];
    const cols = Math.max(x.length, y.length);
    for (let c = 0; c < cols; c++) if ((x[c] ?? "") !== (y[c] ?? "")) return false;
  }
  return true;
}

/** The formula texts a sheet held when it was read; these are never refused by the syntax check. */
function fileFormulas(sheet: Sheet | undefined): Set<string> {
  return new Set(Object.values(sheet?.fc ?? {}).map(([formula]) => formula));
}

/** True for a typed formula Excel would refuse; it is then saved as its text. */
function refusedFormula(text: string, trusted: () => Set<string>): boolean {
  return Formula.isFormula(text) && formulaProblem(text.slice(1)) !== null && !trusted().has(text);
}

function cellContent(
  text: string,
  si: number,
  r: number,
  c: number,
  engine: () => FormulaEngine,
  refused: boolean,
): CellContent {
  // A formula Excel cannot read is written as its text, so the file still opens.
  if (Formula.isFormula(text) && !refused) {
    return { kind: "formula", formula: text.slice(1), result: formulaResult(engine().value(si, r, c)) };
  }
  if (text === "") return { kind: "empty" };
  const typed = typedValue(text);
  if (typeof typed === "number") return { kind: "number", value: typed };
  if (typeof typed === "boolean") return { kind: "boolean", value: typed };
  return { kind: "text", value: text };
}

function formulaResult(v: unknown): FormulaResult {
  // Error codes Excel has no cell value for (such as #CIRC!) are written as 0, as the full rewrite does.
  if (v instanceof Formula.XlErr) {
    return Formula.ERRCODES[v.code] === undefined ? { type: "n", value: 0 } : { type: "e", value: v.code };
  }
  if (typeof v === "number") return Number.isFinite(v) ? { type: "n", value: v } : { type: "e", value: "#NUM!" };
  if (typeof v === "boolean") return { type: "b", value: v };
  return { type: "str", value: v == null ? "" : String(v) };
}

/**
 * Excel decodes "_xHHHH_" in string values, including the ones SheetJS writes,
 * so a literal "_x0041_" is written as "_x005F_x0041_" to show as typed. A
 * carriage return is written as "_x000D_": as itself, an XML reader turns it
 * (and CR LF) into a line feed.
 */
function escapeEncodedUnderscores(text: string): string {
  const escaped = text.replace(/_(?=[xX][0-9A-Fa-f]{4}_)/g, "_x005F_");
  return escaped.includes("\r") ? escaped.replace(/\r/g, "_x000D_") : escaped;
}

/**
 * Write the whole workbook from cell values with SheetJS. Loses formatting.
 * Edited cells are read from their text (typedValue); the cells whose text
 * does not say what they hold (see KeptCells) are written as they were.
 */
function rewriteWorkbook(
  model: Model,
  invalid: string[],
  truncated: string[],
  broken: string[],
  textErrors: string[],
  errorFormulas: string[] = [],
  retypedText: string[] = [],
): Uint8Array {
  const wb = XLSX.utils.book_new();
  const used = new Set<string>();
  const engine = engineOf(model);
  const packaged = model.fileType === "xlsx" || model.fileType === "xlsm";
  const fromText = !!model.delimited;
  model.sheets.forEach((sheet, si) => {
    // Sheet names are limited to 31 characters and must be unique.
    let name = sheet.name.slice(0, 31) || "Sheet";
    for (let n = 2; used.has(name); n++) name = `${sheet.name.slice(0, 28)} ${n}`;
    used.add(name);
    const cellValue = (raw: string, r: number, c: number) => {
      // An empty cell is left out, not written as an empty string that formulas would read as text.
      if (raw === "") return null;
      // XML text cannot hold an unpaired surrogate, and SheetJS writes U+FFFD for it; .xls and .xlsb store it as it is.
      if (!representable(raw, "utf-8")) broken.push(`${sheet.name}!${XLSX.utils.encode_cell({ r, c })}`);
      // An .ods holds no carriage return (ODF reads it as a space) or other control character, and SheetJS writes each as text such as "_x000d_".
      if (model.fileType === "ods" && ODS_LOST_CHAR.test(raw)) broken.push(`${sheet.name}!${XLSX.utils.encode_cell({ r, c })}\u0000control`);
      const v = typedValue(clampText(raw, () => `${sheet.name}!${XLSX.utils.encode_cell({ r, c })}`, truncated));
      // Text from a CSV stored as a number or TRUE/FALSE that does not read back as that text ("007", " 9", "1e3", "true").
      if (fromText && typeof v !== "string" && (typeof v === "number" ? String(v) : v ? "TRUE" : "FALSE") !== raw) {
        // A compact key for every cell: the note spells out only the five it names.
        retypedText.push(
          `${XLSX.utils.encode_cell({ r, c })}\u0000${raw.length > 20 ? raw.slice(0, 20) + "\u2026" : raw}\u0000${typeof v === "number" ? v : v ? "TRUE" : "FALSE"}`,
        );
      }
      return packaged && typeof v === "string" ? escapeEncodedUnderscores(v) : v;
    };
    const rows: unknown[][] = sheet.cells.map((row, r) => row.map((raw, c) => cellValue(raw, r, c)));
    eachKept(
      sheet,
      (r, c, text) => {
        const v = rows[r][c];
        if (typeof v !== "string") rows[r][c] = { t: "s", v: packaged ? escapeEncodedUnderscores(text) : text };
      },
      (r, c, value, format) => {
        if (format !== "") rows[r][c] = { t: "n", v: value, z: model.fileType === "ods" ? odsDateFormat(format, value) : format };
        // An .ods cell holds an error only as a formula's result: the error stays its text, and the save says so.
        else if (model.fileType === "ods") textErrors.push(`${sheet.name}!${XLSX.utils.encode_cell({ r, c })}`);
        else rows[r][c] = { t: "e", v: value };
      },
    );
    const ws = XLSX.utils.aoa_to_sheet(rows, { dense: true });
    applyFormulas(ws, sheet, si, engine, model.fileType, invalid, textNotFormulas(sheet), errorFormulas);
    // A formula's number result keeps the date format its cell had.
    eachKeptFormula(sheet, (r, c, format) => {
      const cell = ws["!data"]![r]?.[c];
      if (cell?.t === "n") cell.z = model.fileType === "ods" ? odsDateFormat(format, cell.v as number) : format;
    });
    XLSX.utils.book_append_sheet(wb, ws, name);
  });
  const props: NonNullable<XLSX.WorkBook["Workbook"]> = {};
  // Defined names go only into .xlsx/.xlsm, the formats checked against Excel.
  if (packaged && model.names && model.names.length > 0) props.Names = model.names.map((n) => ({ ...n }));
  // Kept date serials count from 1904 in such a workbook.
  if (model.date1904) props.WBProps = { date1904: true };
  if (props.Names || props.WBProps) wb.Workbook = props;
  const out = XLSX.write(wb, { type: "array", bookType: model.fileType as XLSX.BookType });
  return new Uint8Array(out);
}

/**
 * A number format for a date or time that SheetJS's .ods writer still
 * writes as a date or time. It does so only for a format that starts with
 * y, m or d (lower case) or with h, m or s (optionally in brackets), after
 * an optional quoted text, it reads only the first section, and it drops
 * characters it does not know. Excel's locale tags ("[$-409]"), colours and
 * conditions are dropped, the date codes lower-cased and other characters
 * quoted; a format that then shows another kind of value, or
 * that the writer still cannot read (such as an era year), becomes a plain
 * date, time or date and time of the same kind, so the cell stays a date.
 * With `value`, a format with conditions is first cut to the section that shows it.
 */
function odsDateFormat(format: string, value?: number): string {
  // The writer reads one section: a format with conditions gives the section that shows this value, when that is a date.
  if (value !== undefined) {
    const section = conditionalSection(format, value);
    if (section !== undefined && dateKind(section)) format = section;
  }
  let out = odsFormats.get(format);
  if (out !== undefined) return out;
  const kind = dateKind(format);
  const first = /^(?:"[^"]*"|\\.|[^";\\])*/.exec(format)![0];
  // Date codes and the characters the writer reads stay; other characters (spaces, commas, dashes) are
  // quoted, since it drops them otherwise.
  out = first
    .replace(/\[(?![hms]+\])[^\]]*\]/gi, "")
    .replace(/"[^"]*"|\\(.)|am\/pm|a\/p|\[[hms]+\](?:\.0+)?|s+\.0+|[ymdhs]+|[/:]|([^"])/gi, (t, escaped?: string, other?: string) =>
      t[0] === '"' ? t : escaped !== undefined || other !== undefined ? (t.endsWith('"') ? "" : `"${escaped ?? other}"`) : t.toLowerCase(),
    )
    // One quoted run, not adjacent ones: the writer reads "" inside quotes as a quote mark.
    .replace(/""/g, "");
  if (dateKind(out) !== kind || !/^(?:"[^"]*")?(?:[ymd]|\[?[hms])/.test(out)) {
    const time = kind & SECONDS ? "hh:mm:ss" : "hh:mm";
    out = kind & ELAPSED ? "[h]:mm:ss" : kind & DATE_PART ? (kind & TIME_PART ? `yyyy/mm/dd" "${time}` : "yyyy/mm/dd") : time;
  }
  if (odsFormats.size > 1000) odsFormats.clear();
  odsFormats.set(format, out);
  return out;
}
const odsFormats = new Map<string, string>();

/** True for text that spreadsheet programs run as a formula when they read it from a CSV: "=x", "+A1", "-A1", "@SUM(..)", not a number. */
function runsAsFormula(text: string): boolean {
  const first = text.charCodeAt(0);
  // = + - @
  if (text.length < 2 || (first !== 61 && first !== 43 && first !== 45 && first !== 64)) return false;
  return first === 61 || first === 64 || !/^[+-](\d+\.?\d*|\.\d+)([eE][+-]?\d+)?%?$/.test(text);
}

/**
 * Convert a model for "Save As" to another format. A .csv or .tsv holds one
 * sheet: `sheet` (the one on screen) of a workbook or .mat file.
 */
export function retarget(model: Model, target: string, sheet = 0): Model {
  if (target === model.fileType || !FILE_TYPES.has(target)) return model;
  // Refused before the values of a .csv are worked out: a .csv of a truncated sheet, or another
  // format of a workbook that holds one, would drop the rows not shown.
  const toText = (target === "csv" || target === "tsv") && model.fileType !== "csv" && model.fileType !== "tsv";
  refuseTruncated(toText ? [model.sheets[sheet < model.sheets.length ? sheet : 0]] : model.sheets);
  if (target === "mat") {
    throw new Error("Sheet Editor cannot save this file as .mat. Save it as .xlsx or .csv instead.");
  }
  if ((target === "csv" || target === "tsv") && model.fileType !== "csv" && model.fileType !== "tsv") {
    const si = sheet < model.sheets.length ? sheet : 0;
    const chosen = model.sheets[si];
    const noun = model.fileType === "mat" ? "variable" : "sheet";
    if (!chosen.editable) {
      // A read-only .mat variable shows a note, not its values.
      throw new Error(`Sheet Editor cannot save the ${noun} "${chosen.name}" as .${target}: it is read-only, so the grid does not hold its values.`);
    }
    // Delimited text has no formulas: write the calculated values.
    const engine = lazy(() => engineOf(model));
    // Text that reads like a formula ("=x") but was stored as text is written as its text.
    const asText = textNotFormulas(chosen);
    const formulas = model.fileType !== "mat";
    // A formula cell shown as a date writes its number result as a date, as the grid shows it.
    // The cells are visited in row-major order, the order of the list, so one cursor walks it.
    const kf = keptFormulaKinds(chosen);
    let k = 0;
    const shown = (v: unknown, r: number, c: number) => {
      if (kf && typeof v === "number") {
        while (k < kf.length && (kf[k] < r || (kf[k] === r && kf[k + 1] < c))) k += 3;
        if (kf[k] === r && kf[k + 1] === c) return dateText(v, kf[k + 2], !!model.date1904);
      }
      return Formula.display(v);
    };
    const cells = chosen.cells.map((row, ri) =>
      row.map((raw, ci) => (formulas && Formula.isFormula(raw) && !asText?.has(`${ri}:${ci}`) ? shown(engine().value(si, ri, ci), ri, ci) : raw)),
    );
    const others = model.sheets.filter((_, i) => i !== si).map((s) => s.name);
    const runnable: string[] = [];
    const booleans: string[] = [];
    if (model.fileType !== "mat") {
      // Text "TRUE" is listed among the kept text cells; a cell that shows TRUE and is not there holds true/false.
      const keptText = new Set<string>();
      eachKept(chosen, (r, c) => void keptText.add(`${r}:${c}`), null);
      cells.forEach((row, r) =>
        row.forEach((v, c) => {
          if (runsAsFormula(v)) runnable.push(XLSX.utils.encode_cell({ r, c }));
          const raw = chosen.cells[r][c];
          if ((raw === "TRUE" || raw === "FALSE") && !keptText.has(`${r}:${c}`)) booleans.push(XLSX.utils.encode_cell({ r, c }));
        }),
      );
    }
    return {
      ...model,
      fileType: target,
      mat: undefined,
      xlsx: undefined,
      delimited: undefined,
      sheets: [{ ...chosen, cells }],
      oneOf: others.length > 0 ? { index: si, name: chosen.name, others, noun } : undefined,
      runnable,
      booleans,
    };
  }
  // Another format never patches the original package; the save warns that the rewrite drops formatting.
  const fromWorkbook = model.fileType === "xls" || model.fileType === "xlsb" || model.fileType === "ods";
  const convertedFrom = model.xlsx ? model.xlsx.fileType : model.convertedFrom ?? (fromWorkbook ? model.fileType : undefined);
  // CSV <-> TSV keeps the encoding and line endings, in a copy: a save may change the copy's encoding.
  const delimited = model.delimited && { ...model.delimited, format: { ...model.delimited.format } };
  const bare = model.bare || model.fileType === "csv" || model.fileType === "tsv" || model.fileType === "mat";
  return { ...model, fileType: target as FileType, mat: undefined, xlsx: undefined, convertedFrom, delimited, bare };
}
