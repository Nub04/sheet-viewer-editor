// The spreadsheet model behind the grid: parse a file into sheets of cell
// text, and serialise them back. Built into its own file (dist/workbook.js)
// and loaded the first time a spreadsheet opens, so previews never load
// SheetJS.
import * as XLSX from "xlsx";
import { parseDelimited, serializeDelimited, encodeText, decodeText, readsAsCp1252, rereadsSame, SourceChanges, cp1252HoldsUtf8, representable, countStrayBytes, DelimitedFormat, DelimitedSource, TextEncodingName } from "./csv";
import { MatEdit, MatFile, MatVariable, matValueProblem, parseMat, writeMat } from "./mat";
import { SheetMove, movedFormula } from "./formulaText";
import {
  CellContent,
  CellUpdate,
  FormulaResult,
  XlsxPatchError,
  formulaProblem,
  patchXlsx,
  carriageReturnTexts,
  escapeFormulaText,
  storedFormula,
  withFullCalcOnLoad,
} from "./xlsxPatch";
import { DATE_PART, ELAPSED, PLACES, SECONDS, TIME_PART, dateText } from "./dateText";
import { MAX_DEFINED_NAMES, MAX_MAT_VARIABLES, MAX_PART_NAME, MAX_SHEET_CELLS, MAX_WORKBOOK_CELLS, MAX_WORKBOOK_SHEETS, countText } from "./limits";
import { ReadOptions, readInChild } from "./readProcess";
import { CHILD_WRITE_TYPES, ChildBookType, WriteJob, WriteSheet } from "./writeProcess";
export { writeInChild, stopAllWrites, writeState, setWriteHooks, setWriteDefaults, writeMessageError, writeEstimateMb, writeTimeMs, jobCells, WriteRefused, WriteCancelled, CHILD_WRITE_TYPES } from "./writeProcess";
import { shownText } from "../shown";

export {
  stopAllReads,
  readLimits,
  readHeapMb,
  readHeapCeilingMb,
  availableMb,
  totalMb,
  readState,
  setReadLimits,
  setReadHooks,
  readerAnswer,
  replyParts,
  ReadCancelled,
  ReadRefused,
  RELEASE_AFTER_KILL_MS,
} from "./readProcess";
export type { ReadOptions, MemoryReading } from "./readProcess";

// The formula engine is plain JS shared with the webview; it sits next to
// this file in dist/ and is not bundled.
// eslint-disable-next-line @typescript-eslint/no-var-requires
const Formula: FormulaModule = require("./formula.js");

interface FormulaEngine {
  value(sheet: number, row: number, col: number): unknown;
  /** True when the cell shows the result the file stores, as it could not be worked out here. */
  isStored(sheet: number, row: number, col: number): boolean;
  /**
   * isStored within a budget: null, the cell not known, once the engine has read more than
   * `endReads` cells in all (stats().reads) or the clock is past `endMs` (Date.now()).
   */
  storedWithin(sheet: number, row: number, col: number, endReads: number, endMs: number): boolean | null;
  /**
   * From the formula's text alone: false when the formula, reading no formula cell, is worked out
   * here whatever the cells it reads hold; true when it may show its stored result for a reason its
   * text tells.
   */
  staticStored(sheet: number, row: number, col: number): boolean;
  /** How often each speed-up answered, and the cells read so far (reads). */
  stats(): { reads: number };
  /** True when that is because the formula reads too many cells (or #NAME?, with none stored). */
  tooLarge(sheet: number, row: number, col: number): boolean;
  /**
   * The cells the formula in a cell reads, as written ([sheet, r1, c1, r2, c2]; another formula's
   * reads are not followed): [] without a formula, null when its text does not tell them.
   */
  refsOf(sheet: number, row: number, col: number): [number, number, number, number, number][] | null;
}
/** The cells of one sheet whose text is not what they hold, for the formula engine (see keptValues). */
export interface KeptValues {
  /** Flat [row, col, value] triples, in row-major order. */
  kv: number[];
  /** The text each triple was listed with. */
  texts: string[];
}
interface FormulaModule {
  createEngine(
    sheets: Sheet[],
    opts: { fallback: Fallback; kept?: (sheet: number) => KeptValues | null; date1904?: boolean; refNames?: readonly string[]; storedOnly?: boolean },
  ): FormulaEngine;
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
  /**
   * An .ods, .xls or .xlsb file as it was opened. Its hot-exit backup holds these bytes and the
   * grid, as an .xlsx/.xlsm backup holds its package (see backupBytes), so a backup never works
   * out formulas or runs a workbook writer.
   */
  opened?: { fileType: "ods" | "xls" | "xlsb"; bytes: Uint8Array };
  /**
   * The cells of each sheet as opened, for an .ods, .xls or .xlsb file with stored results (an
   * .xlsx keeps them in xlsx.snapshot): a save tells which stored results it writes read cells
   * changed since (see staleStored).
   */
  openedCells?: string[][][];
  /**
   * Set when the cells as opened are not the file's: a hot-exit backup in an older form (a save
   * of the edited workbook, without the file as opened) was restored. Every cell then counts as
   * changed since the file was opened (see staleStored).
   */
  openedLost?: boolean;
  /** Set by retarget() for a .csv/.tsv: the cells written with the result the file stored (see staleNote). */
  storedWritten?: string[];
  /** Set by retarget() when an opened workbook is saved as another workbook type. */
  convertedFrom?: FileType;
  /** Set by retarget() on a workbook made from a CSV, TSV or .mat file, which has no formatting a rebuild could drop. */
  bare?: boolean;
  /** The workbook's defined names, carried into a rewrite and adjusted by row and column moves. */
  names?: DefinedName[];
  /**
   * Set by the reader when the file has more defined names than MAX_DEFINED_NAMES: how many it
   * has. `names` holds the first ones; the workbook is read-only (see readOnlyReason).
   */
  namesCut?: number;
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

export type CellNoteName = "formula" | "text" | "value" | "type" | "formulaText" | "bool" | "char" | "reread" | "stale";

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
  /** Set (with `bytes` empty) when serializeModel was asked to leave the write to writeInChild: the job to send it. */
  pending?: WriteJob;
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
  /** Set when formula cells were saved with the result the file stored that may be out of date (see staleNote). */
  staleWarning?: string;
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
export function dateKind(format: string | undefined): number {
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
export class DateTexts {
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
export function cellText(cell: XLSX.CellObject, dates: DateTexts): string {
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
 * A bound on the rows a sheet may show, besides the cells: `rows`, and what the sheet says
 * when it cuts it, `why` after "because" when the first rows are shown, and `none(usedRows)`
 * when none are.
 */
export interface RowCap {
  rows: number;
  why: string;
  none: (usedRows: number) => string;
  /** Said after the cells the sheets before take, when they count formula cells as more than one (see FORMULA_CELL_WEIGHT). */
  cellsNote?: string;
}

/**
 * The rows and columns of the grid for a used range of `rows` by `width`, no more
 * than MAX_SHEET_CELLS, nor than the `left` cells the sheets before it left of
 * MAX_WORKBOOK_CELLS. The range a file states can be far past its cells (a 1.4 KB
 * file can claim all 17 billion), so a range over the limit shrinks to the cells
 * there are; when those still span more, only the first rows are shown, or none,
 * and `truncated` says so. `cap` bounds the rows the same way (see RowCap).
 */
function gridSize(
  data: (XLSX.CellObject | undefined)[][],
  rows: number,
  width: number,
  left: number,
  cap?: RowCap,
): { rows: number; width: number; truncated?: string } {
  const limit = Math.min(MAX_SHEET_CELLS, left);
  const rowLimit = cap ? cap.rows : Infinity;
  if (rows * width <= limit && rows <= rowLimit) return { rows, width };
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
  if (usedRows * usedCols <= limit && usedRows <= rowLimit) return { rows: usedRows, width: usedCols };
  // The rows the cells allow; when a row bound (see RowCap) allows fewer, it is what cuts.
  const cellCols = Math.min(usedCols, Math.max(limit, 1));
  const cellRows = usedRows * usedCols <= limit ? usedRows : limit < 1 ? 0 : Math.max(1, Math.floor(limit / cellCols));
  if (cap && rowLimit < cellRows) {
    if (rowLimit < 1) {
      return { rows: 0, width: 1, truncated: `This sheet is not shown: ${cap.none(usedRows)}. The workbook is read-only, so this sheet stays in the file as it is.` };
    }
    const what =
      cellCols < usedCols
        ? `the first ${countText(rowLimit)} rows and ${countText(cellCols)} columns of ${countText(usedRows)} by ${countText(usedCols)}`
        : `the first ${countText(rowLimit)} of ${countText(usedRows)} rows`;
    return {
      rows: rowLimit,
      width: cellCols,
      truncated: `This sheet is too large to edit here: only ${what} are shown, because ${cap.why}. The workbook is read-only, so the rows not shown stay in the file.`,
    };
  }
  const byWorkbook = limit < MAX_SHEET_CELLS;
  if (limit < 1) {
    const plural = (n: number, noun: string) => `${countText(n)} ${noun}${n === 1 ? "" : "s"}`;
    return {
      rows: 0,
      width: 1,
      truncated:
        `This sheet is not shown: it holds ${plural(usedRows, "row")} by ${plural(usedCols, "column")}, and the grid holds at most ${countText(MAX_WORKBOOK_CELLS)} cells ` +
        "for all the sheets of a workbook, which the sheets before this one take. The workbook is read-only, so this sheet stays in the file as it is.",
    };
  }
  const shownCols = Math.min(usedCols, limit);
  const shownRows = Math.max(1, Math.floor(limit / shownCols));
  const what =
    shownCols < usedCols
      ? `the first ${countText(shownRows)} rows and ${countText(shownCols)} columns of ${countText(usedRows)} by ${countText(usedCols)}`
      : `the first ${countText(shownRows)} of ${countText(usedRows)} rows`;
  const why = byWorkbook
    ? `the grid holds at most ${countText(MAX_WORKBOOK_CELLS)} cells for all the sheets of a workbook, and the sheets before this one take ${countText(MAX_WORKBOOK_CELLS - left)}${cap?.cellsNote ?? ""}`
    : `the grid holds at most ${countText(MAX_SHEET_CELLS)} cells`;
  return {
    rows: shownRows,
    width: shownCols,
    truncated: `This sheet is too large to edit here: only ${what} are shown, because ${why}. The workbook is read-only, so the rows not shown stay in the file.`,
  };
}

/** Said with a cut workbook's reason: the grid works formulas out from the rows it shows. */
const COMPUTED_NOTE = " Formulas that read cells not shown show results worked out from the cells shown, which may differ from the file's.";

/**
 * Why the editor shows `model` read-only, or undefined when it can be edited. A workbook
 * with a sheet that shows only part of itself (see Sheet.truncated) cannot be saved, so it
 * takes no edits at all: the user is never led into changes that cannot be kept.
 */
export function readOnlyReason(model: Model): string | undefined {
  const cut = model.sheets.find((s) => s.truncated);
  const names = model.namesCut === undefined ? "" : `${namesCutText(model)}, and a save would drop the rest`;
  if (!cut) return names ? `This workbook is read-only: ${names}.` : undefined;
  // Every bound passed is named: the names too when they were cut.
  const also = names ? ` It also ${names.replace(/^it has /, "has ")}.` : "";
  // A cut sheet with no rows shows nothing: the sheets before it took every cell, row or formula
  // the grid holds, or its first row alone passes a bound (the reader says which).
  if (cut.cells.length === 0) {
    if (/ of its first row alone pass /.test(cut.truncated!)) {
      return `This workbook is read-only: its sheet "${cut.name}" is not shown, because its first row alone passes what the grid holds, and a save would drop it.${also}${COMPUTED_NOTE}`;
    }
    // Cut by its formulas: the reader names the bound its first row passed (formulas, characters
    // of formula text, or cells with each formula cell weighted).
    const fits = / its first row does not fit in the (.+?) the sheets before this one leave/.exec(cut.truncated!);
    if (fits) {
      return `This workbook is read-only: its sheet "${cut.name}" is not shown, because its first row does not fit in the ${fits[1]} the sheets before it leave of what the grid holds, and a save would drop it.${also}${COMPUTED_NOTE}`;
    }
    const what = /at most [\d,]+ rows /.test(cut.truncated!) ? "rows" : "cells";
    return `This workbook is read-only: its sheet "${cut.name}" is not shown, because the sheets before it take all the ${what} the grid holds, and a save would drop it.${also}${COMPUTED_NOTE}`;
  }
  return `This workbook is read-only: its sheet "${cut.name}" is too large to edit here. Only part of it is shown, and a save would drop the rest.${also}${COMPUTED_NOTE}`;
}

/** "it has 100,001 defined names, more than the 100,000 the editor keeps": why `model`, which keeps fewer names than its file (see Model.namesCut), is read-only. */
function namesCutText(model: Model): string {
  return `it has ${countText(model.namesCut ?? 0)} defined names, more than the ${countText(model.names?.length ?? 0)} the editor keeps`;
}

/** Throws when `model` holds fewer defined names than its file (see Model.namesCut): a save would drop the rest. */
function refuseNamesCut(model: Model): void {
  if (model.namesCut === undefined) return;
  throw new Error(`Sheet Editor cannot save this workbook: ${namesCutText(model)}, so a save would drop the rest. The file was left unchanged.`);
}

/** Throws when a sheet of `sheets` shows only part of itself (see Sheet.truncated): a save would drop the rest. */
function refuseTruncated(sheets: readonly Sheet[]): void {
  const cut = sheets.find((s) => s.truncated);
  if (!cut) return;
  throw new Error(
    `Sheet Editor cannot save this workbook: the sheet "${shownText(cut.name, 80)}" is larger than the grid holds and only part of it is shown, so a save would drop the rest. The file was left unchanged.`,
  );
}

/** The rows and columns gridOf gives a sheet within `left` cells and `cap` (see gridSize), without building it. */
export function gridShape(ws: XLSX.WorkSheet, data: (XLSX.CellObject | undefined)[][], left: number, cap?: RowCap): { rows: number; width: number } {
  const ref = ws["!ref"];
  if (!ref) return { rows: 0, width: 1 };
  const end = XLSX.utils.decode_range(ref).e;
  const { rows, width } = gridSize(data, end.r + 1, Math.max(1, end.c + 1), left, cap);
  return { rows, width };
}

/**
 * The grid of a sheet read with `dense: true`: every row from row 1 to the
 * end of the used range, each as wide as the range from column A, within the
 * limits gridSize sets (`left` cells, and `cap` rows). Built from the cells directly (not sheet_to_json, which
 * turns date-formatted numbers into local-time Dates). Also lists the cells a
 * rewrite must keep (see KeptCells), or none.
 */
export function gridOf(
  ws: XLSX.WorkSheet,
  data: (XLSX.CellObject | undefined)[][],
  dates: DateTexts,
  left = MAX_WORKBOOK_CELLS,
  cap?: RowCap,
): { cells: string[][]; kept?: KeptCells; truncated?: string } {
  const ref = ws["!ref"];
  if (!ref) return { cells: [] };
  const end = XLSX.utils.decode_range(ref).e;
  const size = gridSize(data, end.r + 1, Math.max(1, end.c + 1), left, cap);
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
  const kept = sheet?.kept;
  if (!sheet || !kept || (kept.valueAt.length === 0 && kept.textAt.length === 0)) return null;
  // Built in arrays of numbers sized once, with no object or closure per cell: for a sheet of
  // millions of dates the host holds kv and texts, and little garbage besides (see eachKept for
  // which cells are visited and where they are now).
  const moves = sheet.moves ?? [];
  const cells = sheet.cells;
  /** Where the kept cell at `at` is now, as row * KEY_COLUMNS + column, or -1 when it moved out or no longer holds `text`. */
  const now = (at: number, text: string): number => {
    const r0 = Math.floor(at / kept.width);
    const r = moves.length ? follow(r0, moves, "row") : r0;
    const c = moves.length ? follow(at - r0 * kept.width, moves, "col") : at - r0 * kept.width;
    return r >= 0 && c >= 0 && cells[r]?.[c] === text ? r * KEY_COLUMNS + c : -1;
  };
  // Text that reads like a number or TRUE/FALSE is text to formulas too: NaN, which JSON sends as null.
  const textKey = new Float64Array(kept.textAt.length);
  const textIndex = new Uint32Array(kept.textAt.length);
  let nt = 0;
  for (let i = 0; i < kept.textAt.length; i++) {
    const key = now(kept.textAt[i], kept.text[i]);
    if (key < 0 || !Formula.readsAsValue(kept.text[i])) continue;
    textKey[nt] = key;
    textIndex[nt++] = i;
  }
  const valueKey = new Float64Array(kept.valueAt.length);
  const valueIndex = new Uint32Array(kept.valueAt.length);
  let nv = 0;
  for (let i = 0; i < kept.valueAt.length; i++) {
    const key = now(kept.valueAt[i], kept.valueText[i]);
    if (key < 0) continue;
    valueKey[nv] = key;
    valueIndex[nv++] = i;
  }
  const n = nt + nv;
  if (n === 0) return null;
  const kv: number[] = new Array(3 * n).fill(NaN);
  const texts: string[] = new Array(n).fill("");
  let o = 0;
  const put = (key: number, value: number, text: string) => {
    const r = Math.floor(key / KEY_COLUMNS);
    kv[3 * o] = r;
    kv[3 * o + 1] = key - r * KEY_COLUMNS;
    kv[3 * o + 2] = value;
    texts[o++] = text;
  };
  const putText = (j: number) => put(textKey[j], NaN, kept.text[textIndex[j]]);
  const putValue = (j: number) => put(valueKey[j], kept.value[valueIndex[j]], kept.valueText[valueIndex[j]]);
  // Each list is in row-major order as the reader builds it, and a row or column move keeps the
  // order of the cells it keeps: the two are merged. Otherwise they are sorted together.
  const ordered = (keys: Float64Array, count: number) => {
    for (let j = 1; j < count; j++) if (keys[j] <= keys[j - 1]) return false;
    return true;
  };
  if (ordered(textKey, nt) && ordered(valueKey, nv)) {
    let i = 0;
    let j = 0;
    while (i < nt || j < nv) {
      if (j >= nv || (i < nt && textKey[i] < valueKey[j])) putText(i++);
      else putValue(j++);
    }
  } else {
    const order = new Uint32Array(n).map((_, k) => k);
    const keyOf = (k: number) => (k < nt ? textKey[k] : valueKey[k - nt]);
    order.sort((x, y) => keyOf(x) - keyOf(y));
    for (const k of order) {
      if (k < nt) putText(k);
      else putValue(k - nt);
    }
  }
  return { kv, texts };
}

/** More than any sheet's columns: a cell's key in keptValues is row * KEY_COLUMNS + column, exact in a double. */
const KEY_COLUMNS = 2 ** 26;

/**
 * A formula engine over the model's cells. A formula it cannot work out (a defined name, a
 * function it does not have) shows the result the file stores; in a workbook with a cut sheet,
 * every formula does (see the engine's storedOnly). Exported for tests.
 */
export function engineOf(model: Model): FormulaEngine {
  return Formula.createEngine(model.sheets, {
    fallback: storedFallback(model),
    kept: (si) => keptValues(model.sheets[si]),
    date1904: model.date1904,
    refNames: refNamesOf(model),
    storedOnly: model.sheets.some((s) => s.truncated !== undefined),
  });
}

/**
 * The workbook's defined names spelled like a cell ("TAX2023", which an old .xls may have), for
 * the formula engine and the grid's (see the engine's refNames), or undefined for none.
 */
export function refNamesOf(model: Model): string[] | undefined {
  const out = model.names?.filter((n) => /^[A-Za-z]{1,3}[0-9]+$/.test(n.Name)).map((n) => n.Name);
  return out && out.length > 0 ? [...new Set(out)] : undefined;
}

/** "row:col" of the kept text cells of `sheet` that read like a formula ("=x") but are text, or null for none. */
function textNotFormulas(sheet: Sheet | undefined, extra?: SheetMove): Set<string> | null {
  if (!sheet?.kept || !sheet.kept.text.some((t) => t.charCodeAt(0) === 61)) return null;
  const out = new Set<string>();
  eachKept(sheet, (r, c, text) => void (Formula.isFormula(text) && out.add(`${r}:${c}`)), null, extra);
  return out;
}

/** Prefix of a hot-exit backup of an .xlsx/.xlsm/.ods/.xls/.xlsb; see backupBytes(). */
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

/** The file types SheetJS reads: in a child process, never in the extension host (see readProcess.ts). */
export type LibraryFileType = "xlsx" | "xlsm" | "xlsb" | "xls" | "ods";

/**
 * The model of the file `bytes`. A .csv, .tsv or .mat file, or a .csv/.tsv backup, is read
 * here. The others are read by SheetJS in a child process with a heap limit and a time limit,
 * one read at a time (see readProcess.ts), and so is the package inside an .xlsx/.xlsm backup.
 * Rejects with a message for the user when the file cannot be read, and when `options.signal`
 * aborts first.
 */
export async function parseModel(bytes: Uint8Array, fileType: FileType, options: ReadOptions = {}): Promise<Model> {
  const own = parseOwnFormat(bytes, fileType);
  if (own) return own;
  const backup = backupParts(bytes, fileType);
  // A copy of the backup's file, in a buffer of its own: a view would keep the whole backup, grid
  // JSON and all, while the file is open. (A Buffer's slice() is a view, so not that.)
  const source = backup ? new Uint8Array(backup.packageBytes) : bytes;
  const model = receivedModel(await readInChild(source, fileType as LibraryFileType, options), source);
  return backup ? restoredBackup(model, backup.saved) : model;
}

/** The model of a .csv, .tsv or .mat file or a .csv/.tsv backup, which SheetJS does not read; undefined for the others. */
export function parseOwnFormat(bytes: Uint8Array, fileType: FileType): Model | undefined {
  if (fileType === "mat") return withPrototypeGuard(() => parseMatModel(bytes));
  if (fileType !== "csv" && fileType !== "tsv") return undefined;
  if (startsWith(bytes, CSV_BACKUP_MAGIC)) {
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
  return withPrototypeGuard(() => parseDelimitedModel(bytes, fileType));
}

/** A text at least this long crosses from the reader once, however many cells hold it (see sentModel). */
const SHARED_TEXT = 64;

/**
 * What the reader sends (see sentModel). In the cells, the formula caches and the formula
 * texts, a number is the index of a text in `strings`; a value of another kind than a string
 * is wrapped in a one-element array; and in a formula cache or a formula text, null stands
 * for what the cell itself holds (the cell's text, or that text without its "=").
 */
export interface SentModel {
  model: Model;
  strings: string[];
}

/** The row and column of a "row:col" key of a formula cache or a formula text. */
function cellAt(key: string): [number, number] {
  const colon = key.indexOf(":");
  return [Number(key.slice(0, colon)), Number(key.slice(colon + 1))];
}

/**
 * What crosses from the reader's process to the extension host, which receivedModel turns
 * back into the model. Serialization does not share strings: a formula held by its cell, its
 * formula cache and its formula text would cross three times, and be held three times in the
 * host, and a long text in many cells once for each. So the cache and the formula text cross
 * as null when they hold what the cell holds, and each text of SHARED_TEXT characters or more
 * crosses once, in `strings`. The bytes the host already holds, and the opened copy of the
 * cells, which receivedModel makes again, do not cross. Changes `model`. Gives undefined, and
 * stops, once the texts come to more than `maxChars` characters.
 */
export function sentModel(model: Model, maxChars = Infinity): SentModel | undefined {
  if (model.xlsx) model.xlsx = { ...model.xlsx, bytes: new Uint8Array(0), snapshot: [] };
  // The host holds the bytes it sent to the reader (see receivedModel).
  delete model.opened;
  const strings: string[] = [];
  const index = new Map<string, number>();
  let chars = 0;
  const packed = (v: unknown): unknown => {
    if (typeof v !== "string") return [v];
    if (v.length < SHARED_TEXT) {
      chars += v.length;
      return v;
    }
    let i = index.get(v);
    if (i === undefined) {
      i = strings.push(v) - 1;
      index.set(v, i);
      chars += v.length;
    }
    return i;
  };
  const formulas = (model.xlsx?.formulas ?? []) as Map<string, unknown>[];
  for (const [n, sheet] of model.sheets.entries()) {
    const cells = sheet.cells as unknown[][];
    // Before the cells are packed, while they can be compared.
    for (const [key, cached] of Object.entries(sheet.fc ?? {}) as [string, unknown[]][]) {
      const [r, c] = cellAt(key);
      cached[0] = cached[0] === cells[r]?.[c] ? null : packed(cached[0]);
    }
    const texts = formulas[n];
    for (const [key, text] of texts ?? []) {
      const [r, c] = cellAt(key);
      const cell = cells[r]?.[c];
      const same = typeof text === "string" && typeof cell === "string" && cell.length === text.length + 1 && cell.charCodeAt(0) === 61 && cell.endsWith(text);
      texts!.set(key, same ? null : packed(text));
    }
    if (chars > maxChars) return undefined;
    for (const row of cells) {
      for (let c = 0; c < row.length; c++) if (c in row) row[c] = packed(row[c]);
      if (chars > maxChars) return undefined;
    }
  }
  // Formula texts of a sheet the model does not have, if any.
  for (const texts of formulas.slice(model.sheets.length)) for (const [key, text] of texts) texts.set(key, packed(text));
  if (chars > maxChars) return undefined;
  return { model, strings };
}

const isObject = (v: unknown): v is Record<string, unknown> => typeof v === "object" && v !== null;


/**
 * Throws unless `sent` has the form sentModel gives, with every length and index in range: at
 * most MAX_WORKBOOK_CELLS cells in all the grids, formula caches and formula texts at cells of
 * the grid, and the kept cells' arrays of matching lengths. The reader sends only this form,
 * whatever the file holds, so this is cheap rather than complete: it looks at lengths, not
 * at each cell (receivedModel checks each text index, and the cell of
 * each formula cache and formula text, as it unpacks them). Without it a 39-byte row of
 * 4,294,967,295 cells would hold the host for minutes.
 */
function checkSent(sent: SentModel): void {
  const bad = (why: string): never => {
    throw new Error(`Sheet Editor could not read this file: its reader's answer could not be read (${why}).`);
  };
  const s = sent as unknown as Record<string, unknown>;
  if (!isObject(s) || !Array.isArray(s.strings) || !isObject(s.model) || !Array.isArray(s.model.sheets)) bad("it holds no model");
  // Lengths before walks: a sparse list of billions of entries takes a minute to walk.
  if ((s.model as { sheets: unknown[] }).sheets.length > MAX_WORKBOOK_SHEETS) bad(`it has more than ${countText(MAX_WORKBOOK_SHEETS)} sheets`);
  for (const t of sent.strings) if (typeof t !== "string") bad("a shared text is not text");
  const { model } = sent;
  if (!["xlsx", "xlsm", "xlsb", "xls", "ods"].includes(model.fileType)) bad("its file type is not one the reader reads");
  let all = 0;
  for (const sheet of model.sheets as unknown[]) {
    if (!isObject(sheet) || typeof sheet.name !== "string" || !Array.isArray(sheet.cells)) bad("a sheet has no name or no cells");
    const cells = (sheet as { cells: unknown[] }).cells;
    // The length first: a walk over a sparse array of billions of rows would take minutes.
    if (cells.length > MAX_WORKBOOK_CELLS) bad("a sheet has more rows than the grid holds");
    let width = 0;
    for (let r = 0; r < cells.length; r++) {
      const row = cells[r];
      if (!Array.isArray(row)) return bad("a row is not a row");
      if (row.length > width) width = row.length;
      if (width > MAX_WORKBOOK_CELLS) bad("a row has more cells than the grid holds");
    }
    all += cells.length * width;
    if (all > MAX_WORKBOOK_CELLS) bad("its sheets have more cells than the grid holds");
    const fc = (sheet as Sheet).fc;
    if (fc !== undefined && !isObject(fc)) bad("a formula cache is not one");
    const kept = (sheet as Sheet).kept;
    // Every kept cell inside the grid as opened: a position is row * width + col.
    const inGrid = (at: ArrayLike<number>) => {
      const end = cells.length * (kept?.width ?? 0);
      for (let i = 0; i < at.length; i++) if (!(Number.isInteger(at[i]) && at[i] >= 0 && at[i] < end)) return false;
      return true;
    };
    if (kept !== undefined) {
      const typed = (a: unknown) => ArrayBuffer.isView(a) && !(a instanceof DataView);
      const texts = (a: unknown) => Array.isArray(a) && a.every((t) => typeof t === "string");
      if (
        !isObject(kept) ||
        !Number.isInteger(kept.width) ||
        kept.width < 1 ||
        ![kept.textAt, kept.valueAt, kept.value, kept.format, kept.formulaAt, kept.formulaFormat].every(typed) ||
        ![kept.text, kept.valueText, kept.formats].every(Array.isArray) ||
        // The lists' lengths against the typed arrays' (which hold their memory) before the lists are walked.
        kept.textAt.length !== kept.text.length ||
        kept.valueAt.length !== kept.valueText.length ||
        kept.formats.length > kept.valueAt.length + kept.formulaAt.length + 1 ||
        ![kept.text, kept.valueText, kept.formats].every(texts) ||
        kept.value.length !== kept.valueAt.length ||
        kept.format.length !== kept.valueAt.length ||
        kept.formulaFormat.length !== kept.formulaAt.length ||
        kept.format.some((i) => i >= kept.formats.length) ||
        kept.formulaFormat.some((i) => i >= kept.formats.length) ||
        ![kept.textAt, kept.valueAt, kept.formulaAt].every(inGrid)
      ) {
        bad("its kept cells do not match");
      }
    }
  }
  const xlsx = model.xlsx as unknown;
  if (xlsx !== undefined) {
    if (!isObject(xlsx) || !Array.isArray(xlsx.formulas) || xlsx.formulas.length > MAX_WORKBOOK_SHEETS || !xlsx.formulas.every((m) => m instanceof Map)) {
      bad("its formula texts are not a list of at most one for each sheet");
    }
  }
}

/**
 * The fields of `sent` that the reader sends (see readWorkbook), and no others: a field the
 * host would walk or save (a sheet's moves, a model's runnable cells) cannot come from a reader.
 * The defined names are checked here, the rest by checkSent and receivedModel.
 */
function takenFields(sent: Model, bad: (why: string) => never): Model {
  const model: Model = {
    fileType: sent.fileType,
    sheets: sent.sheets.map((s) => {
      const sheet: Sheet = { name: s.name, cells: s.cells, editable: s.editable === true };
      if (s.fc !== undefined) sheet.fc = s.fc;
      if (s.kept !== undefined) sheet.kept = s.kept;
      if (typeof s.truncated === "string") sheet.truncated = s.truncated;
      return sheet;
    }),
  };
  if (sent.date1904 === true) model.date1904 = true;
  if (sent.lineBreaksLost === true) model.lineBreaksLost = true;
  if (sent.namesCut !== undefined) {
    if (!Number.isSafeInteger(sent.namesCut) || sent.namesCut <= (Array.isArray(sent.names) ? sent.names.length : 0)) bad("its count of defined names is not one");
    model.namesCut = sent.namesCut;
  }
  if (sent.names !== undefined) {
    const named = (n: unknown): n is DefinedName =>
      isObject(n) &&
      typeof n.Name === "string" &&
      typeof n.Ref === "string" &&
      // A name local to a sheet: a whole number. It may name a sheet the workbook does not have
      // (a damaged file); nothing here looks the sheet up, and a save writes the name back.
      (n.Sheet === undefined || (Number.isSafeInteger(n.Sheet) && (n.Sheet as number) >= 0)) &&
      (n.Comment === undefined || typeof n.Comment === "string");
    if (!Array.isArray(sent.names) || sent.names.length > MAX_DEFINED_NAMES || !sent.names.every(named)) bad("its defined names are not names");
    model.names = sent.names.map(({ Name, Ref, Sheet, Comment }) => ({ Name, Ref, ...(Sheet !== undefined && { Sheet }), ...(Comment !== undefined && { Comment }) }));
  }
  const x = sent.xlsx;
  if (x !== undefined) {
    // Part names of the package, which a save reads (see patchPackage): one that is not there
    // throws XlsxPatchError, and the save rebuilds the workbook from its cells instead. Here
    // only their form: texts of a part name's length, and one part for each sheet name, or
    // none when the layout could not be read.
    const partName = (p: unknown) => typeof p === "string" && p.length <= MAX_PART_NAME;
    const texts = (a: unknown) => Array.isArray(a) && a.every((t) => typeof t === "string" && t.length <= MAX_PART_NAME);
    if (
      (x.fileType !== "xlsx" && x.fileType !== "xlsm") ||
      !texts(x.sheetNames) ||
      x.sheetNames.length > MAX_WORKBOOK_SHEETS ||
      !Array.isArray(x.sheetParts) ||
      (x.sheetParts.length !== 0 && x.sheetParts.length !== x.sheetNames.length) ||
      !x.sheetParts.every((p) => p === null || partName(p)) ||
      !partName(x.workbookPart) ||
      (x.layoutError !== undefined && (typeof x.layoutError !== "string" || x.layoutError.length > MAX_PART_NAME))
    ) {
      bad("its package layout is not one");
    }
    model.xlsx = {
      fileType: x.fileType,
      bytes: new Uint8Array(0),
      sheetNames: x.sheetNames,
      sheetParts: x.sheetParts,
      workbookPart: x.workbookPart,
      layoutError: x.layoutError,
      snapshot: [],
      formulas: x.formulas,
    };
  }
  return model;
}

/** The model the reader sent (see sentModel), with its texts and what it left out put back; `bytes` are the ones it read. Throws a plain message when it is not in that form (see checkSent). */
export function receivedModel(sent: SentModel, bytes: Uint8Array): Model {
  checkSent(sent);
  const { strings } = sent;
  const bad = (why: string): never => {
    throw new Error(`Sheet Editor could not read this file: its reader's answer could not be read (${why}).`);
  };
  const model = takenFields(sent.model, bad);
  const unpacked = (v: unknown): unknown => {
    if (typeof v !== "number") return Array.isArray(v) ? v[0] : v;
    if (!(Number.isInteger(v) && v >= 0 && v < strings.length)) bad("a text index is past its table");
    return strings[v];
  };
  const formulas = (model.xlsx?.formulas ?? []) as Map<string, unknown>[];
  for (const [n, sheet] of model.sheets.entries()) {
    // A typed array read from a message is a view of the whole message, which it would keep
    // alive while the file is open (up to the reply limit for a few MB of arrays): a copy of
    // its own instead.
    const kept = sheet.kept;
    if (kept) {
      kept.textAt = kept.textAt.slice();
      kept.valueAt = kept.valueAt.slice();
      kept.value = kept.value.slice();
      kept.format = kept.format.slice();
      kept.formulaAt = kept.formulaAt.slice();
      kept.formulaFormat = kept.formulaFormat.slice();
    }
    const cells = sheet.cells as unknown[][];
    for (const row of cells) {
      for (let c = 0; c < row.length; c++) {
        if (!(c in row)) continue;
        const text = unpacked(row[c]);
        if (typeof text !== "string") bad("a cell is not text");
        row[c] = text;
      }
    }
    // The cell a key names, or undefined when it is outside the grid.
    const at = (key: string): [number, number] | undefined => {
      const [r, c] = cellAt(key);
      return Number.isInteger(r) && r >= 0 && r < cells.length && Number.isInteger(c) && c >= 0 && c < cells[r].length ? [r, c] : undefined;
    };
    for (const [key, cached] of Object.entries(sheet.fc ?? {}) as [string, unknown[]][]) {
      const cell = at(key);
      if (!cell || !Array.isArray(cached) || cached.length !== 2) return bad("a formula cache is outside the grid");
      cached[0] = cached[0] !== null ? unpacked(cached[0]) : cells[cell[0]][cell[1]];
    }
    const texts = formulas[n];
    for (const [key, text] of texts ?? []) {
      const cell = at(key);
      if (!cell) return bad("a formula text is outside the grid");
      texts!.set(key, text !== null ? unpacked(text) : (cells[cell[0]][cell[1]] as string).slice(1));
    }
  }
  for (const texts of formulas.slice(model.sheets.length)) for (const [key, text] of texts) texts.set(key, unpacked(text));
  if (model.xlsx) {
    model.xlsx.bytes = bytes;
    model.xlsx.snapshot = snapshotOf(model.sheets);
  }
  const type = model.fileType;
  if (type === "ods" || type === "xls" || type === "xlsb") {
    model.opened = { fileType: type, bytes };
    if (model.sheets.some((s) => hasEntries(s.fc))) model.openedCells = snapshotOf(model.sheets);
  }
  return model;
}

function hasEntries(o: object | undefined): boolean {
  for (const _ in o) return true;
  return false;
}

/** The cells of each sheet as opened, to compare with on save. A truncated sheet is never saved (see Sheet.truncated), so it needs no copy. */
export function snapshotOf(sheets: readonly Sheet[]): string[][][] {
  return sheets.map((s) => (s.truncated ? [] : s.cells.map((row) => row.slice())));
}

function startsWith(bytes: Uint8Array, prefix: Uint8Array): boolean {
  return bytes.length >= prefix.length && prefix.every((b, i) => bytes[i] === b);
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
 * Hot-exit backup bytes. An .xlsx/.xlsm/.ods/.xls/.xlsb backup holds the file
 * as opened and the grid text, so restoring it gives back exactly the model
 * that was backed up, including numeric-looking text and sheets whose
 * formatting cannot be patched, and taking it works out no formula and runs no
 * workbook writer. A .csv/.tsv backs up as its text; others as a normal save.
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
  const source = model.xlsx ?? model.opened;
  if (!source || source.fileType !== model.fileType) return serializeModel(model).bytes;
  const json = new TextEncoder().encode(
    // Defined names are saved too: a row or column move adjusts them, and the package still holds the old ones.
    // The moves too: they say where each cell the rewrite keeps (see KeptCells) is now.
    // And what was cut (see readOnlyReason), so a restore keeps the workbook read-only whatever a later read gives.
    // And the stored results where the formulas are now (fc, null for none): the read's are where they were opened.
    JSON.stringify({
      sheets: model.sheets.map((s) => ({ cells: s.cells, shifts: s.shifts ?? 0, moves: s.moves ?? [], fc: s.fc ?? null, ...(s.truncated !== undefined && { truncated: s.truncated }) })),
      names: model.names,
      ...(model.namesCut !== undefined && { namesCut: model.namesCut }),
    }),
  );
  const out = new Uint8Array(BACKUP_HEADER_BYTES + json.length + source.bytes.length);
  out.set(BACKUP_MAGIC, 0);
  new DataView(out.buffer).setUint32(BACKUP_MAGIC.length, json.length, true);
  out.set(json, BACKUP_HEADER_BYTES);
  out.set(source.bytes, BACKUP_HEADER_BYTES + json.length);
  return out;
}

/** Whether `bytes` are a backup in this version's form (see backupBytes), which holds the file as it was opened. */
export function isBackupForm(bytes: Uint8Array): boolean {
  return startsWith(bytes, BACKUP_MAGIC) || startsWith(bytes, CSV_BACKUP_MAGIC);
}

/**
 * The saved grid and the file of an .xlsx/.xlsm/.ods/.xls/.xlsb backup; undefined for bytes that
 * are not one, such as a backup an earlier version wrote as a normal save of the file.
 */
export function backupParts(bytes: Uint8Array, fileType: FileType): { saved: unknown; packageBytes: Uint8Array } | undefined {
  const types: FileType[] = ["xlsx", "xlsm", "ods", "xls", "xlsb"];
  if (!types.includes(fileType) || !startsWith(bytes, BACKUP_MAGIC)) return undefined;
  const damaged = () => new Error("This Sheet Editor backup is damaged and cannot be restored.");
  if (bytes.length < BACKUP_HEADER_BYTES) throw damaged();
  const jsonLength = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength).getUint32(BACKUP_MAGIC.length, true);
  const jsonEnd = BACKUP_HEADER_BYTES + jsonLength;
  if (jsonEnd > bytes.length) throw damaged();
  let saved: unknown;
  try {
    saved = JSON.parse(new TextDecoder("utf-8", { fatal: true }).decode(bytes.subarray(BACKUP_HEADER_BYTES, jsonEnd)));
  } catch {
    throw damaged();
  }
  return { saved, packageBytes: bytes.subarray(jsonEnd) };
}

/**
 * The model of a backup's package (see backupParts) with the backup's grid on it. What was cut
 * stays cut: a sheet the backup records as cut (see Sheet.truncated) keeps its notice even when
 * the new read shows it whole, and a sheet the new read cuts takes no more of the backup's grid
 * than the read shows (a backup from before the bound, or from a build with a higher one). The
 * defined names likewise: no more than MAX_DEFINED_NAMES, and the count the backup records.
 */
/**
 * A backup that cannot be restored without dropping part of it: its unsaved changes were made
 * under other limits than this version's (see restoredBackup). The open fails, so VS Code keeps
 * the backup, and the editor tells the user (see provider.ts).
 */
export class BackupRefused extends Error {
  constructor(sheet: string, rows: number, width: number, why: string) {
    const shows =
      rows === 0
        ? `which do not show the sheet "${shownText(sheet, 80)}"`
        : `which show ${countText(rows)} row${rows === 1 ? "" : "s"} by ${countText(width)} column${width === 1 ? "" : "s"} of the sheet "${shownText(sheet, 80)}"`;
    super(
      `Sheet Editor cannot restore the unsaved changes to this workbook: they were made under other limits than this version's, ${shows}, and ${why}. ` +
        "The changes are still in VS Code's backup, and the version of Sheet Editor they were made with can open them. " +
        "This version cannot open the file with them; opening it here without them means discarding that backup, which loses the changes.",
    );
    this.name = "BackupRefused";
  }
}

/** Stored results as a backup holds them (see Sheet.fc): an object of "row:col" to [formula, value]. */
function isStoredResults(fc: unknown): fc is Record<string, [string, unknown]> {
  if (fc === null || typeof fc !== "object" || Array.isArray(fc)) return false;
  for (const [key, v] of Object.entries(fc)) {
    if (!/^\d+:\d+$/.test(key) || !Array.isArray(v) || v.length !== 2 || typeof v[0] !== "string") return false;
    if (v[1] !== null && typeof v[1] === "object") return false;
  }
  return true;
}

export function restoredBackup(model: Model, saved: unknown): Model {
  const savedSheets = (saved as { sheets?: unknown })?.sheets;
  if (!Array.isArray(savedSheets) || savedSheets.length !== model.sheets.length) {
    throw new Error("This Sheet Editor backup does not match its file and cannot be restored.");
  }
  savedSheets.forEach((entry: { cells?: unknown; shifts?: unknown; moves?: unknown; truncated?: unknown }, i) => {
    if (!isGrid(entry?.cells)) throw new Error("This Sheet Editor backup is damaged and cannot be restored.");
    const sheet = model.sheets[i];
    // The stored results as the backup has them, each [formula, value] at its "row:col"; a backup
    // without them (before 0.5.6) keeps the read's.
    const fc = (entry as { fc?: unknown }).fc;
    if (fc === null) sheet.fc = undefined;
    else if (isStoredResults(fc)) sheet.fc = fc;
    const recorded = typeof entry.truncated === "string" ? entry.truncated : undefined;
    const cells = entry.cells;
    if (sheet.truncated !== undefined) {
      // The read cuts this sheet. The backup is taken only when it fits in what the read shows,
      // and when the notice above the grid describes what it holds: else it is refused, and VS
      // Code keeps it (see BackupRefused).
      const rows = sheet.cells.length;
      const width = sheet.cells[0]?.length ?? 0;
      const moved = (typeof entry.shifts === "number" && entry.shifts > 0) || (Array.isArray(entry.moves) && entry.moves.length > 0);
      if (cells.length > rows || cells.some((row) => row.length > width)) {
        throw new BackupRefused(sheet.name, rows, width, "it holds rows or columns this version does not show, which would be dropped");
      }
      if (moved || (recorded === undefined && cells.length !== rows)) {
        // Rows or columns inserted, moved or deleted (logged, or counted as shifts), or a backup of
        // the sheet whole with fewer rows than the read shows: the notice of a part shown would
        // not describe what it holds.
        throw new BackupRefused(sheet.name, rows, width, "rows or columns were inserted, moved or deleted in it, which this version cannot keep on a sheet it shows only in part");
      }
    }
    const backupWidth = cells.reduce((w, row) => Math.max(w, row.length), 0);
    const sameGrid = cells.length === sheet.cells.length && backupWidth === (sheet.cells[0]?.length ?? 0);
    // A backup of the sheet cut to another grid than the read's (fewer rows, or fewer columns): its
    // own notice says what it holds.
    if (recorded !== undefined && (sheet.truncated === undefined || !sameGrid)) sheet.truncated = recorded;
    if (sheet.truncated !== undefined && !sameGrid) {
      // The read's kept cells and formula caches are of another grid: none is taken outside the backup's.
      sheet.kept = undefined;
      if (sheet.fc) {
        for (const key of Object.keys(sheet.fc)) {
          const [r, c] = cellAt(key);
          if (r >= cells.length || c >= backupWidth) delete sheet.fc[key];
        }
      }
    }
    sheet.cells = cells;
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
    model.names = names.slice(0, MAX_DEFINED_NAMES).map((n: DefinedName) => {
      const name: DefinedName = { Name: n.Name, Ref: n.Ref };
      if (typeof n.Sheet === "number") name.Sheet = n.Sheet;
      if (typeof n.Comment === "string") name.Comment = n.Comment;
      return name;
    });
    if (names.length > MAX_DEFINED_NAMES) model.namesCut = Math.max(names.length, model.namesCut ?? 0);
  }
  const namesCut = (saved as { namesCut?: unknown }).namesCut;
  if (Number.isSafeInteger(namesCut) && (namesCut as number) > (model.names?.length ?? 0)) model.namesCut = Math.max(namesCut as number, model.namesCut ?? 0);
  if (model.namesCut !== undefined && model.namesCut <= (model.names?.length ?? 0)) model.namesCut = undefined;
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
  // The variables after the most read (see MAX_MAT_VARIABLES): listed as not read, on a last sheet.
  if (file.unread > 0) {
    const note = `This file has ${countText(file.unread)} more variables, which are not read: a file shows at most ${countText(MAX_MAT_VARIABLES)} sheets here. They are kept as they are, and saved back unchanged.`;
    sheets.push({ name: "(not read)", cells: [[note]], editable: false, note });
  }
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
 * Cells a save that writes every formula's value (a rebuild, Save As another type) may read to work
 * out the formulas the user did not type, at most: past it, each of those is written with the result
 * the file stored (see saveValues). Counted in reads, not time, in a fixed order, so the same file
 * and edits always save the same bytes. 20,000,000: MAXREADS, so one formula of the largest size the
 * engine works out always fits, and over 100 times the most any workbook of the Apache POI corpus
 * reads in a full pass (174,334). Saves of 50,000 rows of a wildcard criterion, the slowest common
 * reads, took 4.3 to 5.1 s here with 40,000,000 and take 2.0 to 3.4 s with this. An object, so tests
 * can give a smaller one.
 */
export const saveLimits = { valueReads: 20_000_000 };

/** The key a note's list holds for formulas a save wrote past saveLimits (see staleNote): how many, and how many of those had no stored result. */
const PAST = "\u0000past\u0000";

/**
 * What a save writes for one formula: its value, whether it is the file's stored result, and whether
 * it was written so as past the budget (counted by the budget's own note, not as a formula the engine
 * cannot work out).
 */
interface SaveValue {
  v: unknown;
  stored: boolean;
  past?: boolean;
}

/**
 * The values a save that writes every formula's value writes, asked for cell by cell in the save's
 * order (sheets in order, each row by row). The formulas the user typed or edited are worked out
 * first, in that order, within saveLimits.valueReads reads (a typed formula may read many others);
 * then the others within as many reads again, counted from the first of them. A typed formula past
 * its budget has no stored result: it gives undefined, and is counted in past.count and past.none. A formula already worked out (by then, in this engine)
 * costs nothing. Past the budget a formula gives the result the file stored (stored: true), or
 * undefined for none; past.count and past.none count them. A formula counts as typed when the file
 * stored no result for its text and it is not as the file had it (when that is known).
 */
function saveValues(model: Model, engine: () => FormulaEngine, cells?: (si: number) => boolean) {
  const opened = model.openedLost ? undefined : openedCellsOf(model);
  const typed = new Set<number>();
  model.sheets.forEach((sheet, si) => {
    if (cells && !cells(si)) return;
    const before = opened?.[si] && !(sheet.moves?.length ?? 0) ? opened[si] : undefined;
    sheet.cells.forEach((row, r) =>
      row.forEach((raw, c) => {
        if (!Formula.isFormula(raw)) return;
        const hit = sheet.fc?.[`${r}:${c}`];
        if (hit && hit[0] === raw) return;
        if (before && (before[r]?.[c] ?? "") === raw) return;
        typed.add(keyOfCell(si, r, c));
      }),
    );
  });
  // The typed formulas, within a budget of their own: what they read can be many other formulas.
  const typedPast = new Set<number>();
  if (typed.size > 0) {
    const typedEnd = engine().stats().reads + saveLimits.valueReads;
    for (const key of typed) {
      const c = key % 16384;
      const rest = (key - c) / 16384;
      if (engine().storedWithin(Math.floor(rest / 1048576), rest % 1048576, c, typedEnd, Infinity) === null) typedPast.add(key);
    }
  }
  const stored = storedFallback(model);
  let end = -1;
  const past = { count: 0, none: 0 };
  const get = (si: number, r: number, c: number, raw: string): SaveValue | undefined => {
    const e = engine();
    const key = keyOfCell(si, r, c);
    if (typedPast.has(key)) {
      // Typed past its budget: there is no stored result to write.
      past.count++;
      past.none++;
      return undefined;
    }
    if (!typed.has(key)) {
      if (end < 0) end = e.stats().reads + saveLimits.valueReads;
      if (e.storedWithin(si, r, c, end, Infinity) === null) {
        past.count++;
        const v = stored(si, r, c, raw);
        if (v === undefined || v === null) {
          past.none++;
          return undefined;
        }
        // As the engine reads a stored result: an error as the file spells it is that error.
        return { v: typeof v === "string" && Object.prototype.hasOwnProperty.call(Formula.ERRCODES, v) ? new Formula.XlErr(v) : v, stored: true, past: true };
      }
    }
    return { v: e.value(si, r, c), stored: e.isStored(si, r, c) };
  };
  return { get, past };
}

/** The key that counts the formulas written past saveLimits, for staleNote. */
function pastKey(past: { count: number; none: number }): string[] {
  return past.count > 0 ? [`${PAST}${past.count}:${past.none}`] : [];
}

/**
 * Write each formula cell with its computed result (and the formula, where the format keeps it).
 * A formula Excel cannot read is left out, so its cell is saved as its text.
 */
function applyFormulas(
  ws: XLSX.WorkSheet,
  sheet: Sheet,
  si: number,
  fileType: FileType,
  invalid: string[],
  asText: Set<string> | null,
  errorResults: string[],
  storedOut: [number, number, number][],
  values: ReturnType<typeof saveValues>["get"],
) {
  const keepsFormula = keepsFormulas(fileType);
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
      const got = values(si, r, c, raw);
      const isPackage = fileType === "xlsx" || fileType === "xlsm";
      if (got === undefined) {
        // Past the budget, with no stored result: the formula with an empty text result, where the format keeps formulas.
        if (keepsFormula) (ws["!data"]![r] ??= [])[c] = { t: "s", v: "", f: isPackage ? escapeFormulaText(storedFormula(raw.slice(1))) : raw.slice(1) } as XLSX.CellObject;
        else if (ws["!data"]![r]) delete ws["!data"]![r][c];
        continue;
      }
      const v = got.v;
      if (got.stored && !got.past) storedOut.push([si, r, c]);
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
      `Cell(s) ${cellList(keys)} hold text that starts with "=", "+", "-" or "@" (after any spaces), a tab or a carriage return, and the .${model.fileType} file holds that text as it is. ` +
      "Excel and other spreadsheet programs that open it may run them as formulas.",
  );
  const formulaTextWarning = formulaText?.text(formulaText.keys);
  // Earlier versions wrote a workbook's true/false cells as true and false; say that they are now TRUE and FALSE.
  const bool = cellNote(
    model.booleans ?? [],
    (keys) => `Cell(s) ${cellList(keys)} hold true/false values, which the .${model.fileType} file holds as TRUE and FALSE, as Excel writes them.`,
  );
  const stale = cellNote(model.storedWritten ?? [], (keys) => staleNote(keys, model.fileType));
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
      staleWarning: stale?.text(stale.keys),
      cellNotes: { formulaText, bool, reread, stale },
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
    staleWarning: stale?.text(stale.keys),
    cellNotes: { formulaText, bool, stale },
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

/**
 * How serializeModel writes a workbook it rebuilds: "host" here, with SheetJS (tests, and the
 * byte-for-byte check of the writer); "child" leaves .ods, .xls and .xlsb to writeInChild: the
 * result's `pending` is the job, and its bytes are empty (see writeProcess.ts).
 */
export interface SerializeOptions {
  writer?: "host" | "child";
}

export function serializeModel(model: Model, options: SerializeOptions = {}): SerializeResult {
  let pending: WriteJob | undefined;
  const write = (wb: XLSX.WorkBook, bookType: string): Uint8Array => {
    if (options.writer === "child" && CHILD_WRITE_TYPES.has(bookType)) {
      pending = {
        bookType: bookType as ChildBookType,
        sheets: wb.SheetNames.map((name) => ({ name, sheet: wb.Sheets[name] as unknown as WriteSheet })),
        date1904: !!wb.Workbook?.WBProps?.date1904,
      };
      return new Uint8Array(0);
    }
    return new Uint8Array(XLSX.write(wb, { type: "array", bookType: bookType as XLSX.BookType }));
  };
  const result = serializeWith(model, write);
  return pending ? { ...result, pending } : result;
}

function serializeWith(model: Model, write: (wb: XLSX.WorkBook, bookType: string) => Uint8Array): SerializeResult {
  refuseTruncated(model.sheets);
  refuseNamesCut(model);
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
  const staleCells: string[] = [];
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
      stale: cellNote(staleCells, (keys) => staleNote(keys, model.fileType)),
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
      staleWarning: all(cellNotes.stale),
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
      const bytes = patchPackage(model, source, invalid, truncated, staleCells);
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
      staleCells.length = 0;
      return { bytes: rewriteWorkbook(model, invalid, truncated, broken, textErrors, errorFormulas, retypedText, staleCells, write), warning, ...notes() };
    }
  }
  const bytes = rewriteWorkbook(model, invalid, truncated, broken, textErrors, errorFormulas, retypedText, staleCells, write);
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
function patchPackage(model: Model, source: XlsxSource, invalid: string[], truncated: string[], staleCells: string[]): Uint8Array {
  // A layout the reader dropped (a name in it too long, see MAX_PART_NAME) comes with no sheet
  // names: then the sheets are counted against the ones opened, and any change rebuilds below.
  const dropped = source.layoutError !== undefined && source.sheetNames.length === 0;
  const sameSheets = dropped
    ? model.sheets.length === source.snapshot.length
    : model.sheets.length === source.sheetNames.length && model.sheets.every((sheet, i) => sheet.name === source.sheetNames[i]);
  if (!sameSheets) throw new XlsxPatchError("the sheet list changed");
  // A moved cell keeps its formatting in the original package, so a shifted sheet is rewritten,
  // unless the grid is back as it was opened (an insert deleted again): then nothing changed.
  if (model.sheets.some((sheet) => (sheet.shifts ?? 0) > 0)) {
    if (model.sheets.every((sheet, si) => sameGrid(sheet.cells, source.snapshot[si] ?? []))) return source.bytes;
    throw new XlsxPatchError("rows or columns were inserted or deleted, and the formatting cannot follow them");
  }

  const engine = lazy(() => engineOf(model));
  const updates: CellUpdate[] = [];
  const storedOut: [number, number, number][] = [];
  // The edited formulas are worked out within saveLimits.valueReads reads (one may read many other
  // formulas); one past it is written as its formula only, which Excel works out when it opens the file.
  let end = -1;
  const past = { count: 0, none: 0 };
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
        if (Formula.isFormula(kept) && !refused) {
          if (end < 0) end = engine().stats().reads + saveLimits.valueReads;
          if (engine().storedWithin(si, r, c, end, Infinity) === null) {
            past.count++;
            past.none++;
            updates.push({ sheet: si, row: r, col: c, content: { kind: "formula", formula: kept.slice(1), result: null }, text: kept });
            continue;
          }
        }
        const content = cellContent(kept, si, r, c, engine, refused);
        if (content.kind === "formula" && engine().isStored(si, r, c)) storedOut.push([si, r, c]);
        updates.push({ sheet: si, row: r, col: c, content, text: kept });
      }
    }
  }
  if (updates.length === 0) return source.bytes;

  if (source.layoutError !== undefined) throw new XlsxPatchError(source.layoutError);
  // A formula cell the patch leaves as it was keeps the result the file stores, which may be out of
  // date as well: those that show their stored result here, and read a changed cell, are named too
  // (see staleLeft).
  const left: [number, number, number][] = [];
  model.sheets.forEach((sheet, si) => {
    for (const key in sheet.fc ?? {}) {
      const [r, c] = cellAt(key);
      const text = sheet.cells[r]?.[c];
      if (Formula.isFormula(text) && text === (source.snapshot[si]?.[r]?.[c] ?? "")) left.push([si, r, c]);
    }
  });
  const found = staleLeft(model, engine(), storedOut, left);
  const stale = found.stale.sort((a, b) => a[0] - b[0] || a[1] - b[1] || a[2] - b[2]);
  staleCells.push(...staleKeys(model, stale, found.unchecked.length), ...pastKey(past));
  return patchXlsx({
    bytes: source.bytes,
    workbookPart: source.workbookPart,
    sheetParts: source.sheetParts,
    formulas: source.formulas,
    updates,
  });
}

/** True for the workbook formats that keep a formula with its result (.xls and .xlsb keep the result only). */
function keepsFormulas(fileType: FileType): boolean {
  return fileType === "xlsx" || fileType === "xlsm" || fileType === "ods";
}

/** The cells of each sheet as opened (see Model.openedCells), or undefined when they are not known. */
function openedCellsOf(model: Model): string[][][] | undefined {
  return model.openedCells ?? (model.xlsx && model.xlsx.snapshot.length > 0 ? model.xlsx.snapshot : undefined);
}

/** Steps a staleness check may take, at most, for one save (see staleStored). */
const STALE_LOOKS = 20_000_000;

/**
 * The cells an in-place save may read, at most, and the time it may take, to find out which formulas
 * it leaves as they were show their stored result (see staleLeft). About half a second here for the
 * slowest common reads (a wildcard criterion over 4,000,000 cells, 9 million cells a second).
 */
const SAVE_CHECK_READS = 4_000_000;
const SAVE_CHECK_MS = 500;

/**
 * The stale formulas of an in-place save (see staleStored): of `written` (formulas the save writes,
 * each known to show its stored result) and `left` (formulas it leaves as they were, each with a
 * stored result in the file), those that show the stored result and read a changed cell.
 *
 * A formula that reads no formula cell, and whose text the engine works out (staticStored false),
 * never shows its stored result: it is not worked out to find that out. The others are followed
 * (staleStored, which works nothing out), and only those that read a changed cell are then worked
 * out, within SAVE_CHECK_READS cells and SAVE_CHECK_MS in all; when the walk runs out of a tenth of
 * its steps, the formulas found within that budget not to show their stored result are left out and
 * it walks again with all of them. Past the budget, those not yet known are `unchecked`, neither named nor counted as checked,
 * as are the ones the walk did not answer. Exported for tests, which give a smaller budget.
 */
export function staleLeft(
  model: Model,
  engine: FormulaEngine,
  written: [number, number, number][],
  left: [number, number, number][],
  reads = SAVE_CHECK_READS,
  ms = SAVE_CHECK_MS,
): { stale: [number, number, number][]; unchecked: [number, number, number][] } {
  const mayShow = mayShowStored(model, engine);
  // Worked out within the budget, which starts at the first cell worked out: true or false, or null
  // once it is spent (and from then on).
  let endReads = -1;
  let endMs = 0;
  const answers = new Map<string, boolean | null>(written.map(([si, r, c]) => [`${si}:${r}:${c}`, true]));
  let spent = false;
  const shows = ([si, r, c]: [number, number, number]): boolean | null => {
    const key = `${si}:${r}:${c}`;
    let v = answers.get(key);
    if (v !== undefined) return v;
    if (endReads < 0) {
      endReads = engine.stats().reads + reads;
      endMs = Date.now() + ms;
    }
    v = spent ? null : engine.storedWithin(si, r, c, endReads, endMs);
    if (v === null) spent = true;
    answers.set(key, v);
    return v;
  };
  const maybe = left.filter(mayShow);
  // The formulas that read a changed cell, followed forward from the changed cells: those of
  // `written` and `maybe` among them are stale when they show their stored result.
  const reading = formulasReadingChanged(model, engine);
  if (reading !== null) {
    const stale: [number, number, number][] = [];
    const unchecked: [number, number, number][] = [];
    for (const cell of [...written, ...maybe]) {
      if (!reading.has(keyOfCell(...cell))) continue;
      const v = shows(cell);
      if (v === true) stale.push(cell);
      else if (v === null) unchecked.push(cell);
    }
    return { stale, unchecked };
  }
  // A first walk of a tenth of the steps. When it runs out (many formulas that read formulas, most of
  // them worked out here), those found within the budget not to show their stored result are left
  // out, and it walks again with all the steps.
  let found = staleStored(model, engine, [...written, ...maybe], STALE_LOOKS / 10);
  if (found.unchecked.length > 0) found = staleStored(model, engine, [...written, ...maybe.filter((cell) => shows(cell) !== false)]);
  const stale: [number, number, number][] = [];
  const unchecked: [number, number, number][] = [];
  for (const cell of found.stale) {
    const v = shows(cell);
    if (v === true) stale.push(cell);
    else if (v === null) unchecked.push(cell);
  }
  for (const cell of found.unchecked) if (shows(cell) !== false) unchecked.push(cell);
  return { stale, unchecked };
}

/**
 * Whether a formula cell may show its stored result, from the text of the formulas alone: false
 * when the formula reads no formula cell and the engine works out its text (staticStored false);
 * true otherwise. Exported for tests: a cell that shows its stored result is always one of these.
 */
export function mayShowStored(model: Model, engine: FormulaEngine): (cell: [number, number, number]) => boolean {
  // The formula cells of each sheet, by column.
  const formulaCells: CellIndex[] = [];
  const formulasIn = (si: number): CellIndex => {
    let ix = formulaCells[si];
    if (ix) return ix;
    ix = cellIndex();
    const rows = model.sheets[si]?.cells ?? [];
    for (let r = 0; r < rows.length; r++) for (let c = 0; c < rows[r].length; c++) if (Formula.isFormula(rows[r][c])) addCell(ix, r, c);
    return (formulaCells[si] = sortIndex(ix));
  };
  const readsFormula = (refs: [number, number, number, number, number][]) =>
    refs.some(([ti, r1, c1, r2, c2]) => {
      const ix = formulasIn(ti);
      for (let k = lowerBound(ix.cols, c1); k < ix.cols.length && ix.cols[k] <= c2; k++) {
        const rows = ix.rows.get(ix.cols[k])!;
        const i = lowerBound(rows, r1);
        if (i < rows.length && rows[i] <= r2) return true;
      }
      return false;
    });
  return ([si, r, c]) => {
    if (engine.staticStored(si, r, c)) return true;
    const refs = engine.refsOf(si, r, c);
    return refs === null || readsFormula(refs);
  };
}

const keyOfCell = (si: number, r: number, c: number) => (si * 1048576 + r) * 16384 + c;

/**
 * The formula cells (keyOfCell) that read a cell changed since the file was opened, directly or
 * through other formulas, followed forward from the changed cells; a formula whose cells its text
 * does not tell counts as reading one when any cell changed (as in staleStored). Null when the cells
 * as opened are not known, a sheet counts as changed throughout, or the work would pass STALE_LOOKS
 * steps: then the caller walks back from each formula instead (staleStored).
 */
function formulasReadingChanged(model: Model, engine: FormulaEngine): Set<number> | null {
  const opened = openedCellsOf(model);
  if (!opened || model.openedLost) return null;
  let looks = STALE_LOOKS;
  // Each sheet's changed cells, and its formula cells.
  const todo: [number, number, number][] = [];
  const formulas: [number, number, number][] = [];
  for (let si = 0; si < model.sheets.length; si++) {
    const sheet = model.sheets[si];
    const before = opened[si];
    if (!before || (sheet.moves?.length ?? 0) > 0) return null;
    const rows = Math.max(sheet.cells.length, before.length);
    for (let r = 0; r < rows; r++) {
      const a = sheet.cells[r] ?? [];
      const b = before[r] ?? [];
      const cols = Math.max(a.length, b.length);
      for (let c = 0; c < cols; c++) {
        if (a !== b && (a[c] ?? "") !== (b[c] ?? "")) todo.push([si, r, c]);
        if (Formula.isFormula(a[c])) formulas.push([si, r, c]);
      }
    }
    looks -= rows;
  }
  const reading = new Set<number>();
  if (todo.length === 0) return reading;
  // What each formula reads, by sheet and column: [r1, r2, formula] for each column a range covers.
  const readers = new Map<number, number[]>();
  const add = (key: number, r1: number, r2: number, f: number) => {
    let list = readers.get(key);
    if (!list) readers.set(key, (list = []));
    list.push(r1, r2, f);
  };
  for (const [si, r, c] of formulas) {
    const f = keyOfCell(si, r, c);
    const refs = engine.refsOf(si, r, c);
    if (refs === null) {
      // Reads a changed cell, as one changed.
      if (!reading.has(f)) {
        reading.add(f);
        todo.push([si, r, c]);
      }
      continue;
    }
    for (const [ti, r1, c1, r2, c2] of refs) {
      if ((looks -= c2 - c1 + 1) < 0) return null;
      for (let cc = c1; cc <= c2; cc++) add(ti * 16384 + cc, r1, r2, f);
    }
  }
  // Forward from each changed cell, then from each formula found to read one.
  while (todo.length > 0) {
    const [si, r, c] = todo.pop()!;
    const list = readers.get(si * 16384 + c);
    if (!list) continue;
    if ((looks -= list.length / 3) < 0) return null;
    for (let i = 0; i < list.length; i += 3) {
      if (r < list[i] || r > list[i + 1]) continue;
      const f = list[i + 2];
      if (reading.has(f)) continue;
      reading.add(f);
      const fc = f % 16384;
      const rest = (f - fc) / 16384;
      todo.push([Math.floor(rest / 1048576), rest % 1048576, fc]);
    }
  }
  return reading;
}

/** True when a formula of `model` reads a cell of `changed` (by sheet) itself, or its text does not tell what it reads. */
function readsChanged(model: Model, engine: FormulaEngine, changed: (si: number) => CellIndex): boolean {
  for (let si = 0; si < model.sheets.length; si++) {
    const rows = model.sheets[si].cells;
    for (let r = 0; r < rows.length; r++) {
      const row = rows[r];
      for (let c = 0; c < row.length; c++) {
        if (!Formula.isFormula(row[c])) continue;
        const refs = engine.refsOf(si, r, c);
        if (refs === null) return true;
        for (const [ti, r1, c1, r2, c2] of refs) {
          const ix = changed(ti);
          for (let k = lowerBound(ix.cols, c1); k < ix.cols.length && ix.cols[k] <= c2; k++) {
            const at = ix.rows.get(ix.cols[k])!;
            const i = lowerBound(at, r1);
            if (i < at.length && at[i] <= r2) return true;
          }
        }
      }
    }
  }
  return false;
}

/** Cells of a sheet by column: each column's rows, in order, and the columns, in order. */
interface CellIndex {
  rows: Map<number, number[]>;
  cols: number[];
}

function cellIndex(): CellIndex {
  return { rows: new Map(), cols: [] };
}

/** Adds (r, c) to `ix`; cells come row by row, left to right (see sortIndex). */
function addCell(ix: CellIndex, r: number, c: number): void {
  const rows = ix.rows.get(c);
  if (rows) rows.push(r);
  else ix.rows.set(c, [r]);
}

function sortIndex(ix: CellIndex): CellIndex {
  ix.cols = [...ix.rows.keys()].sort((a, b) => a - b);
  return ix;
}

/** The first index of `a` (ascending) whose value is at least `x`. */
function lowerBound(a: number[], x: number): number {
  let lo = 0;
  let hi = a.length;
  while (lo < hi) {
    const mid = (lo + hi) >>> 1;
    if (a[mid] < x) lo = mid + 1;
    else hi = mid;
  }
  return lo;
}

/**
 * Of the formula cells `written` ([sheet, row, col]) that a save writes with the result the file
 * stored, the ones that may be out of date (stale): each reads a cell changed since the file was
 * opened, directly or through the formulas it reads, however long the chain. A sheet whose rows
 * or columns moved, or whose cells as opened are not known (a sheet added since, or a backup that
 * does not hold the file as opened: see Model.openedLost), counts as changed throughout; a formula
 * whose cells cannot be told from its text (a defined name, INDIRECT, OFFSET) as reading a changed
 * cell when any cell changed. Formulas that read each other in a circle, with no changed cell
 * among what they read, are not stale. Without the cells as opened, none is listed.
 *
 * The check follows each formula's ranges once (a range's answer is kept for every formula that
 * reads it) and looks only at the formula cells and changed cells inside a range. Past STALE_LOOKS
 * steps it stops: the formulas it has not answered by then are `unchecked`, neither named stale
 * nor counted as checked. Exported for tests, which give a smaller `limit`.
 */
export function staleStored(
  model: Model,
  engine: FormulaEngine,
  written: [number, number, number][],
  limit = STALE_LOOKS,
): { stale: [number, number, number][]; unchecked: [number, number, number][] } {
  const none = { stale: [], unchecked: [] };
  const opened = openedCellsOf(model);
  if (!opened || written.length === 0) return none;
  // Per sheet: all (changed throughout), or the changed cells.
  const changes: { all: boolean; cells: CellIndex }[] = [];
  const changesOf = (si: number): { all: boolean; cells: CellIndex } => {
    let ch = changes[si];
    if (ch) return ch;
    const sheet = model.sheets[si];
    const before = opened[si];
    ch = { all: false, cells: cellIndex() };
    if (!sheet) return (changes[si] = ch);
    if (!before || model.openedLost || (sheet.moves?.length ?? 0) > 0) ch.all = true;
    else {
      const rows = Math.max(sheet.cells.length, before.length);
      for (let r = 0; r < rows; r++) {
        const a = sheet.cells[r] ?? [];
        const b = before[r] ?? [];
        if (a === b) continue;
        const cols = Math.max(a.length, b.length);
        for (let c = 0; c < cols; c++) if ((a[c] ?? "") !== (b[c] ?? "")) addCell(ch.cells, r, c);
      }
      sortIndex(ch.cells);
    }
    return (changes[si] = ch);
  };
  if (!model.sheets.some((_, si) => changesOf(si).all || changesOf(si).cells.cols.length > 0)) return none;
  // When no formula reads a changed cell itself (each one's cells told by its text), none reads one
  // through others either: nothing is stale, and no walk is needed (an edit no formula reads).
  if (!model.sheets.some((_, si) => changesOf(si).all) && !readsChanged(model, engine, (ti) => changesOf(ti).cells)) return none;
  // Per sheet: its formula cells.
  const formulas: CellIndex[] = [];
  const formulasOf = (si: number): CellIndex => {
    let ix = formulas[si];
    if (ix) return ix;
    ix = cellIndex();
    const rows = model.sheets[si]?.cells ?? [];
    for (let r = 0; r < rows.length; r++) {
      const row = rows[r];
      for (let c = 0; c < row.length; c++) if (Formula.isFormula(row[c])) addCell(ix, r, c);
    }
    return (formulas[si] = sortIndex(ix));
  };
  let looks = limit;
  // Whether ix holds a cell inside the range.
  const holds = (ix: CellIndex, r1: number, c1: number, r2: number, c2: number): boolean => {
    for (let k = lowerBound(ix.cols, c1); k < ix.cols.length && ix.cols[k] <= c2; k++) {
      looks--;
      const rows = ix.rows.get(ix.cols[k])!;
      const i = lowerBound(rows, r1);
      if (i < rows.length && rows[i] <= r2) return true;
    }
    return false;
  };
  // What is known of a formula cell (by its key) or a range (by its text): true (stale), false (not),
  // or GRAY (on the path the check is following now). FINISHED: followed to its end in this formula's
  // check, without finding a changed cell, but having met a formula on the path (a circle), so its
  // answer waits on that formula's: false when the formula checked first ends without one.
  const GRAY = 1;
  const FINISHED = 2;
  const known = new Map<number | string, boolean | number>();
  type Frame =
    | { range: false; id: number; refs: [number, number, number, number, number][]; i: number; cut: boolean }
    | { range: true; id: string; si: number; r1: number; c1: number; r2: number; c2: number; k: number; j: number; cut: boolean };
  const keyOf = (si: number, r: number, c: number) => (si * 1048576 + r) * 16384 + c;
  const check = (root: [number, number, number]): boolean | undefined => {
    const rootKey = keyOf(...root);
    const was = known.get(rootKey);
    if (was === true || was === false) return was;
    const finished: (number | string)[] = [];
    const stack: Frame[] = [];
    // Starts following formula cell (si, r, c): undefined, or its answer when it has one at once.
    const enterFormula = (si: number, r: number, c: number): boolean | undefined => {
      const refs = engine.refsOf(si, r, c);
      if (refs === null) return true;
      const id = keyOf(si, r, c);
      known.set(id, GRAY);
      stack.push({ range: false, id, refs, i: 0, cut: false });
      return undefined;
    };
    // An answer already known for id: true/false, or "cut" (on the path, or waiting), or undefined.
    const lookUp = (id: number | string): boolean | "cut" | undefined => {
      const k = known.get(id);
      if (k === undefined) return undefined;
      if (k === true || k === false) return k;
      return "cut";
    };
    let found = enterFormula(...root);
    while (found === undefined && stack.length > 0) {
      if (--looks < 0) return undefined;
      const top = stack[stack.length - 1];
      let next: boolean | "cut" | "go" | "done" = "done";
      if (!top.range) {
        if (top.i < top.refs.length) {
          const [ti, r1, c1, r2, c2] = top.refs[top.i++];
          if (r1 === r2 && c1 === c2) {
            // One cell: changed, a formula to follow, or neither.
            const ch = changesOf(ti);
            if (ch.all || holds(ch.cells, r1, c1, r1, c1)) next = true;
            else if (Formula.isFormula(model.sheets[ti]?.cells[r1]?.[c1])) {
              const k = lookUp(keyOf(ti, r1, c1));
              if (k === true) next = true;
              else if (k === "cut") next = "cut";
              else if (k === false) next = "go";
              else {
                const at = enterFormula(ti, r1, c1);
                next = at === undefined ? "go" : at;
              }
            } else next = "go";
            if (next === true) found = true;
            else if (next === "cut") top.cut = true;
            continue;
          }
          const ch = changesOf(ti);
          if (ch.all || holds(ch.cells, r1, c1, r2, c2)) next = true;
          else if (!holds(formulasOf(ti), r1, c1, r2, c2)) next = "go";
          else {
            // A range with formulas inside: followed once, its answer kept for every formula that reads it.
            const id = `${ti}:${r1}:${c1}:${r2}:${c2}`;
            const k = lookUp(id);
            if (k === true) next = true;
            else if (k === "cut") next = "cut";
            else if (k === false) next = "go";
            else {
              known.set(id, GRAY);
              stack.push({ range: true, id, si: ti, r1, c1, r2, c2, k: lowerBound(formulasOf(ti).cols, c1), j: -1, cut: false });
              next = "go";
            }
          }
        }
      } else {
        // The next formula cell inside the range, column by column.
        const ix = formulasOf(top.si);
        let cell: [number, number] | undefined;
        while (top.k < ix.cols.length && ix.cols[top.k] <= top.c2) {
          const rows = ix.rows.get(ix.cols[top.k])!;
          top.j = top.j < 0 ? lowerBound(rows, top.r1) : top.j + 1;
          if (top.j < rows.length && rows[top.j] <= top.r2) {
            cell = [rows[top.j], ix.cols[top.k]];
            break;
          }
          top.k++;
          top.j = -1;
          looks--;
        }
        if (cell) {
          const k = lookUp(keyOf(top.si, cell[0], cell[1]));
          if (k === true) next = true;
          else if (k === "cut") next = "cut";
          else if (k === false) next = "go";
          else {
            const at = enterFormula(top.si, cell[0], cell[1]);
            next = at === undefined ? "go" : at;
          }
        }
      }
      if (next === true) found = true;
      else if (next === "cut") top.cut = true;
      else if (next === "done") {
        // Followed to its end without a changed cell.
        stack.pop();
        if (top.cut) {
          known.set(top.id, FINISHED);
          finished.push(top.id);
          if (stack.length > 0) stack[stack.length - 1].cut = true;
        } else known.set(top.id, false);
      }
    }
    if (found === true) {
      // Every formula and range on the path reads the changed cell; those finished wait no more.
      for (const f of stack) known.set(f.id, true);
      for (const id of finished) known.delete(id);
      known.set(rootKey, true);
      return true;
    }
    // The root's check ended without a changed cell: nothing it followed reads one.
    for (const id of finished) known.set(id, false);
    known.set(rootKey, false);
    return false;
  };
  const stale: [number, number, number][] = [];
  const unchecked: [number, number, number][] = [];
  let cleared = false;
  for (const cell of written) {
    const answer = looks >= 0 ? check(cell) : (() => {
      const k = known.get(keyOf(...cell));
      return k === true || k === false ? k : undefined;
    })();
    if (answer === true) stale.push(cell);
    else if (answer === undefined) {
      unchecked.push(cell);
      // The check cut short left its path and what waited on it undecided: let them go, once.
      if (!cleared) for (const [id, k] of known) if (k !== true && k !== false) known.delete(id);
      cleared = true;
    }
  }
  return { stale, unchecked };
}

/** The note keys of the stale cells (see staleNote), and of `unchecked` more that the check did not answer. */
function staleKeys(model: Model, stale: [number, number, number][], unchecked: number): string[] {
  const keys = stale.map(([si, r, c]) => `${model.sheets[si].name}!${XLSX.utils.encode_cell({ r, c })}`);
  if (unchecked > 0) keys.push(`${UNCHECKED}${unchecked}`);
  return keys;
}

/** The key that counts the stored results a save wrote without finding out whether they are stale (see staleStored). */
const UNCHECKED = "\u0000unchecked\u0000";

/**
 * The note for formula cells saved with the result the file stored (keys: their cells, and the
 * count of those not checked; see staleStored and staleKeys).
 */
function staleNote(keys: string[], fileType: FileType): string | undefined {
  const cells = keys.filter((k) => !k.startsWith(UNCHECKED) && !k.startsWith(PAST));
  const unchecked = keys.filter((k) => k.startsWith(UNCHECKED)).reduce((n, k) => n + Number(k.slice(UNCHECKED.length)), 0);
  // Formulas written past saveLimits, and those of them with no stored result, over every save of the list.
  const [past, none] = keys
    .filter((k) => k.startsWith(PAST))
    .map((k) => k.slice(PAST.length).split(":").map(Number))
    .reduce(([a, b], [x, y]) => [a + x, b + y], [0, 0]);
  const notes: string[] = [];
  if (past > 0) {
    const kept = keepsFormulas(fileType);
    const asStored = past - none;
    const parts: string[] = [];
    if (asStored > 0) parts.push(`saved ${asStored} formula result(s) as the file stored them`);
    if (none > 0)
      parts.push(
        `saved ${none} formula(s) with no stored result ${kept ? "as the formula with an empty text result" : "as empty cells"}`,
      );
    notes.push(
      `Sheet Editor stopped working out formulas for this save after ${saveLimits.valueReads.toLocaleString("en-US")} cell reads: it ${parts.join(", and ")}. ` +
        (kept
          ? "Such a formula's result may be out of date, or missing, until a spreadsheet program works it out again."
          : `A .${fileType} file keeps no formula, so each value stays as saved.`),
    );
  }
  if (cells.length > 0) {
    const first = `${refOf(cells[0])}${cells.length > 1 ? ` and ${cells.length - 1} more` : ""}`;
    notes.push(
      keepsFormulas(fileType)
        ? `Sheet Editor saved ${cells.length} formula result(s) as the file stored them, as it cannot work those formulas out here, ` +
            `though cells they read have changed since the file was opened: ${first}. Such a result may be out of date until a spreadsheet program works the formula out again.`
        : `Sheet Editor saved ${cells.length} formula result(s) as the file stored them, as it cannot work those formulas out here: ${first}. ` +
            `A .${fileType} file keeps no formula, so each value stays as saved, even after the cells its formula read change.`,
    );
  }
  if (unchecked > 0) {
    notes.push(
      `Sheet Editor ${cells.length > 0 ? "also " : ""}saved ${unchecked} formula result(s) as the file stored them without checking whether they are out of date: ` +
        `it stops after ${STALE_LOOKS.toLocaleString("en-US")} steps through the cells formulas read, and after working out ` +
        `${SAVE_CHECK_READS.toLocaleString("en-US")} cells or for ${SAVE_CHECK_MS} ms to find the formulas it cannot work out here. ` +
        `Such a result may be out of date, if a cell its formula reads has changed since the file was opened, until a spreadsheet program works the formula out again.`,
    );
  }
  return notes.length > 0 ? notes.join(" ") : undefined;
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
  staleCells: string[] = [],
  write: (wb: XLSX.WorkBook, bookType: string) => Uint8Array = (wb, bookType) => new Uint8Array(XLSX.write(wb, { type: "array", bookType: bookType as XLSX.BookType })),
): Uint8Array {
  const wb = XLSX.utils.book_new();
  const used = new Set<string>();
  const engine = engineOf(model);
  const storedOut: [number, number, number][] = [];
  const values = saveValues(model, () => engine);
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
    applyFormulas(ws, sheet, si, model.fileType, invalid, textNotFormulas(sheet), errorFormulas, storedOut, values.get);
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
  // The stored results written that may be out of date: in a format that keeps no formula, all of them.
  const found = keepsFormulas(model.fileType) ? staleStored(model, engine, storedOut) : { stale: storedOut, unchecked: [] };
  staleCells.push(...staleKeys(model, found.stale, found.unchecked.length), ...pastKey(values.past));
  const out = write(wb, model.fileType);
  // The results written are the engine's, and the stored ones of formulas it cannot work out:
  // Excel works every formula out again when it opens the file, as after a patch.
  return packaged ? withFullCalcOnLoad(out) : out;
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

/**
 * True for text that spreadsheet programs may run as a formula when they read it from a CSV:
 * "=x", "+A1", "-A1", "@SUM(..)", not a number; and, as OWASP's list of CSV injection starts has
 * them, text that starts with a tab or a carriage return. Leading spaces before = + - @ count too:
 * whether a program skips them was not checked here, so they are named as well.
 */
function runsAsFormula(text: string): boolean {
  if (text.length < 2) return false;
  const lead = text.charCodeAt(0);
  // Tab, carriage return
  if (lead === 9 || lead === 13) return true;
  const t = lead === 32 ? text.replace(/^ +/, "") : text;
  const first = t.charCodeAt(0);
  // = + - @
  if (t.length < 2 || (first !== 61 && first !== 43 && first !== 45 && first !== 64)) return false;
  return first === 61 || first === 64 || !/^[+-](\d+\.?\d*|\.\d+)([eE][+-]?\d+)?%?$/.test(t);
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
  // A .csv or .tsv holds no defined names: one made from a workbook that kept fewer than its file drops none.
  if (!toText) refuseNamesCut(model);
  if (target === "mat") {
    throw new Error("Sheet Editor cannot save this file as .mat. Save it as .xlsx or .csv instead.");
  }
  if ((target === "csv" || target === "tsv") && model.fileType !== "csv" && model.fileType !== "tsv") {
    const si = sheet < model.sheets.length ? sheet : 0;
    const chosen = model.sheets[si];
    const noun = model.fileType === "mat" ? "variable" : "sheet";
    if (!chosen.editable) {
      // A read-only .mat variable shows a note, not its values.
      throw new Error(`Sheet Editor cannot save the ${noun} "${shownText(chosen.name, 80)}" as .${target}: it is read-only, so the grid does not hold its values.`);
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
    // In a workbook with a cut sheet the engine reads only the rows shown, so a formula over the
    // rest would be worked out wrong: each formula writes the result the file stores instead,
    // and one with none is refused.
    const cut = model.sheets.some((s) => s.truncated !== undefined);
    const stored = cut ? storedFallback(model) : undefined;
    const unstored: string[] = [];
    // The cells written with the result the file stored: a .csv/.tsv keeps no formula (see staleNote).
    const storedWritten: string[] = [];
    const values = stored || !formulas ? undefined : saveValues(model, engine, (k) => k === si);
    const valueOf = (raw: string, ri: number, ci: number) => {
      if (values) {
        // Past the budget with no stored result: an empty cell.
        const got = values.get(si, ri, ci, raw);
        if (got === undefined) return null;
        if (got.stored && !got.past) storedWritten.push(`${chosen.name}!${XLSX.utils.encode_cell({ r: ri, c: ci })}`);
        return got.v;
      }
      const v = stored!(si, ri, ci, raw);
      if (v === undefined) unstored.push(XLSX.utils.encode_cell({ r: ri, c: ci }));
      else storedWritten.push(`${chosen.name}!${XLSX.utils.encode_cell({ r: ri, c: ci })}`);
      return v;
    };
    const cells = chosen.cells.map((row, ri) =>
      row.map((raw, ci) => (formulas && Formula.isFormula(raw) && !asText?.has(`${ri}:${ci}`) ? shown(valueOf(raw, ri, ci), ri, ci) : raw)),
    );
    if (values) storedWritten.push(...pastKey(values.past));
    if (unstored.length > 0) {
      throw new Error(
        `Sheet Editor cannot save the ${noun} "${shownText(chosen.name, 80)}" as .${target}: another sheet of this workbook is too large and only part of it is shown, so formulas cannot be worked out here, ` +
          `and the file stores no result for ${unstored.length === 1 ? "the formula in" : "the formulas in"} ${cellList(unstored)}.`,
      );
    }
    const others = model.sheets.filter((_, i) => i !== si).map((s) => s.name);
    // Text that another program may run as a formula, from any source: a .mat char array can hold "=x" too.
    const runnable = runnableCells(cells);
    const booleans: string[] = [];
    if (model.fileType !== "mat") {
      // Text "TRUE" is listed among the kept text cells; a cell that shows TRUE and is not there holds true/false.
      const keptText = new Set<string>();
      eachKept(chosen, (r, c) => void keptText.add(`${r}:${c}`), null);
      cells.forEach((row, r) =>
        row.forEach((_, c) => {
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
      opened: undefined,
      delimited: undefined,
      namesCut: undefined,
      sheets: [{ ...chosen, cells }],
      oneOf: others.length > 0 ? { index: si, name: chosen.name, others, noun } : undefined,
      runnable,
      booleans,
      storedWritten,
    };
  }
  // Another format never patches the original package; the save warns that the rewrite drops formatting.
  const fromWorkbook = model.fileType === "xls" || model.fileType === "xlsb" || model.fileType === "ods";
  const convertedFrom = model.xlsx ? model.xlsx.fileType : model.convertedFrom ?? (fromWorkbook ? model.fileType : undefined);
  // CSV <-> TSV keeps the encoding and line endings, in a copy: a save may change the copy's encoding.
  const delimited = model.delimited && { ...model.delimited, format: { ...model.delimited.format } };
  const bare = model.bare || model.fileType === "csv" || model.fileType === "tsv" || model.fileType === "mat";
  // A .csv saved as .tsv (or back) holds its "=x" cells as text too, which the other program may run.
  const text = target === "csv" || target === "tsv";
  const runnable = text ? runnableCells(model.sheets[0]?.cells ?? []) : undefined;
  // The cells as opened go with it, so its save can tell which stored results read cells changed since.
  const openedCells = openedCellsOf(model);
  return { ...model, fileType: target as FileType, mat: undefined, xlsx: undefined, opened: undefined, openedCells, convertedFrom, delimited, bare, ...(text ? { runnable } : {}) };
}

/** The cells, by address, whose text spreadsheet programs run as a formula when they read it from a .csv or .tsv. */
function runnableCells(cells: string[][]): string[] {
  const out: string[] = [];
  cells.forEach((row, r) => row.forEach((v, c) => void (runsAsFormula(v) && out.push(XLSX.utils.encode_cell({ r, c })))));
  return out;
}
