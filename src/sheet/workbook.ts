// The spreadsheet model behind the grid: parse a file into sheets of cell
// text, and serialise them back. Built into its own file (dist/workbook.js)
// and loaded the first time a spreadsheet opens, so previews never load
// SheetJS.
import * as XLSX from "xlsx";
import { parseDelimited, serializeDelimited, DelimitedFormat } from "./csv";
import { MatFile, MatVariable, parseMat, writeMat } from "./mat";
import {
  CellContent,
  CellUpdate,
  FormulaResult,
  SheetLayout,
  XlsxPatchError,
  formulaProblem,
  patchXlsx,
  readSheetLayout,
  sharedFormulaTexts,
  storedFormula,
} from "./xlsxPatch";

// The formula engine is plain JS shared with the webview; it sits next to
// this file in dist/ and is not bundled.
// eslint-disable-next-line @typescript-eslint/no-var-requires
const Formula: FormulaModule = require("./formula.js");

interface FormulaEngine {
  value(sheet: number, row: number, col: number): unknown;
}
interface FormulaModule {
  createEngine(sheets: Sheet[], opts: { fallback: Fallback }): FormulaEngine;
  display(v: unknown): string;
  isFormula(s: unknown): s is string;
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
  mat?: { file: MatFile; sheetVars: MatVariable[]; original: string[] };
  delimited?: { delimiter: string; format: DelimitedFormat };
  xlsx?: XlsxSource;
}

/** The bytes to write, plus warnings for formatting that was dropped and formulas saved as text. */
export interface SerializeResult {
  bytes: Uint8Array;
  /** Set when the workbook was rewritten because its formatting could not be kept. */
  warning?: string;
  /** Set when some formulas were saved as plain text because Excel cannot read them. */
  formulaWarning?: string;
}

export { formulaProblem, shiftFormula, storedFormula } from "./xlsxPatch";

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

function cellText(v: unknown): string {
  return v instanceof Date ? v.toISOString().slice(0, 10) : String(v);
}

/** Make every row the same width and turn values into text. */
function rectangular(rows: unknown[][]): string[][] {
  let width = 1;
  for (const r of rows) width = Math.max(width, r ? r.length : 0);
  return rows.map((r) => {
    const out: string[] = [];
    for (let c = 0; c < width; c++) {
      const v = r ? r[c] : undefined;
      out.push(v == null ? "" : cellText(v));
    }
    return out;
  });
}

/** Prefix of a hot-exit backup of an .xlsx/.xlsm; see backupBytes(). */
const BACKUP_MAGIC = new TextEncoder().encode("SEBKUP01");
const BACKUP_HEADER_BYTES = BACKUP_MAGIC.length + 4;

export function parseModel(bytes: Uint8Array, fileType: FileType): Model {
  if ((fileType === "xlsx" || fileType === "xlsm") && startsWith(bytes, BACKUP_MAGIC)) {
    return parseBackup(bytes, fileType);
  }
  return withPrototypeGuard(() => parse(bytes, fileType));
}

function startsWith(bytes: Uint8Array, prefix: Uint8Array): boolean {
  return bytes.length >= prefix.length && prefix.every((b, i) => bytes[i] === b);
}

/** Excel writes newer functions with a prefix (`_xlfn.CONCAT`); the grid shows the plain name. */
function cleanFormula(f: unknown): string {
  return String(f).replace(/_xlfn\.|_xlws\./g, "");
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

function parse(bytes: Uint8Array, fileType: FileType): Model {
  if (fileType === "mat") return parseMatModel(bytes);
  if (fileType === "csv" || fileType === "tsv") {
    const delimiter = fileType === "tsv" ? "\t" : ",";
    const parsed = parseDelimited(bytes, delimiter);
    return {
      fileType,
      delimited: {
        delimiter,
        format: { bom: parsed.bom, eol: parsed.eol, trailingNewline: parsed.trailingNewline },
      },
      sheets: [{ name: fileType.toUpperCase(), cells: parsed.rows, editable: true }],
    };
  }

  // xlfn keeps the _xlfn. prefix on formulas, so they can be written back as Excel stores them.
  const wb = XLSX.read(bytes, { type: "array", cellDates: true, xlfn: true } as XLSX.ParsingOptions);
  const { layout, error: layoutError } = readLayout(bytes, fileType);
  // SheetJS shifts shared-formula text wrongly when it contains string literals or
  // sheet names that look like cell references, so dependents are read from the XML.
  const sharedTexts = layout ? sharedFormulaTexts(bytes, layout.sheetParts) : [];
  const formulas: Map<string, string>[] = [];
  const sheets: Sheet[] = wb.SheetNames.map((name, si) => {
    const ws = wb.Sheets[name];
    const ref = ws["!ref"];
    const range = ref ? XLSX.utils.decode_range(ref) : null;
    const opts: XLSX.Sheet2JSONOpts = { header: 1, raw: true, defval: "", blankrows: true };
    // Start at A1 even if the used range doesn't, so references stay right.
    if (range) opts.range = { s: { r: 0, c: 0 }, e: range.e };
    const cells = rectangular(XLSX.utils.sheet_to_json<unknown[]>(ws, opts));
    const fc: Record<string, [string, unknown]> = {};
    const rawFormulas = new Map<string, string>();
    const setFormula = (r: number, c: number, text: string, cell: XLSX.CellObject | undefined) => {
      const formula = "=" + cleanFormula(text);
      cells[r][c] = formula;
      rawFormulas.set(`${r}:${c}`, text);
      const stored = cell?.t === "e" ? cell.w || "#VALUE!" : cell?.v instanceof Date ? cellText(cell.v) : cell?.v;
      fc[`${r}:${c}`] = [formula, stored];
    };
    for (const addr of Object.keys(ws)) {
      if (addr[0] === "!") continue;
      const cell = ws[addr] as XLSX.CellObject;
      if (!cell || cell.f == null || cell.f === "") continue;
      const { r, c } = XLSX.utils.decode_cell(addr);
      if (!cells[r] || c >= cells[r].length) continue;
      setFormula(r, c, String(cell.f), cell);
    }
    for (const [key, text] of sharedTexts[si] ?? []) {
      const [r, c] = key.split(":").map(Number);
      if (!cells[r] || c >= cells[r].length) continue;
      setFormula(r, c, text, ws[XLSX.utils.encode_cell({ r, c })] as XLSX.CellObject | undefined);
    }
    formulas.push(rawFormulas);
    return { name, cells, editable: true, fc };
  });
  if (sheets.length === 0) sheets.push({ name: "Sheet1", cells: [[""]], editable: true });
  const model: Model = { fileType, sheets };
  if (fileType === "xlsx" || fileType === "xlsm") {
    model.xlsx = openedPackage(bytes, fileType, sheets, formulas, layout, layoutError);
  }
  return model;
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
    snapshot: sheets.map((s) => s.cells.map((row) => row.slice())),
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
  const source = model.xlsx;
  if (!source || source.fileType !== model.fileType) return serializeModel(model).bytes;
  const json = new TextEncoder().encode(
    JSON.stringify({ sheets: model.sheets.map((s) => ({ cells: s.cells, shifts: s.shifts ?? 0 })) }),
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
  savedSheets.forEach((entry: { cells?: unknown; shifts?: unknown }, i) => {
    if (!isGrid(entry?.cells)) throw new Error("This Sheet Editor backup is damaged and cannot be restored.");
    model.sheets[i].cells = entry.cells;
    if (typeof entry.shifts === "number" && entry.shifts > 0) model.sheets[i].shifts = entry.shifts;
  });
  return model;
}

function isGrid(value: unknown): value is string[][] {
  return Array.isArray(value) && value.every((row) => Array.isArray(row) && row.every((v) => typeof v === "string"));
}

export type StructuralOp = "addRow" | "addCol" | "delRow" | "delCol";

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
  const rows = cells.length;
  const width = cells.reduce((m, r) => Math.max(m, r.length), 1);
  switch (op) {
    case "addRow": {
      const at = Math.min(index ?? rows, rows);
      after.splice(at, 0, new Array(cells[0]?.length || width).fill(""));
      return { cells: after, movesCells: at < rows };
    }
    case "addCol": {
      const at = Math.min(index ?? width, width);
      for (const r of after) if (at <= r.length) r.splice(at, 0, "");
      return { cells: after, movesCells: at < width };
    }
    case "delRow": {
      if (index === undefined || rows <= 1 || index >= rows) return { cells: after, movesCells: false };
      after.splice(index, 1);
      return { cells: after, movesCells: index < rows - 1 };
    }
    case "delCol": {
      if (index === undefined || width <= 1 || index >= width) return { cells: after, movesCells: false };
      for (const r of after) if (index < r.length) r.splice(index, 1);
      return { cells: after, movesCells: index < width - 1 };
    }
  }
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
  // Snapshot each variable so saving re-encodes only the ones that changed.
  const original = vars.map((v) => JSON.stringify(v.data));
  return { fileType: "mat", sheets, mat: { file, sheetVars: vars, original } };
}

/** Grid text to a typed SheetJS value. Numeric-looking text is stored as a number. */
function typedValue(text: string): string | number | boolean {
  if (text === "") return "";
  const t = text.trim();
  if (t === "TRUE" || t === "true") return true;
  if (t === "FALSE" || t === "false") return false;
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
) {
  const keepsFormula = fileType === "xlsx" || fileType === "xlsm" || fileType === "ods";
  for (let r = 0; r < sheet.cells.length; r++) {
    const row = sheet.cells[r];
    for (let c = 0; c < row.length; c++) {
      const raw = row[c];
      if (!Formula.isFormula(raw)) continue;
      const problem = formulaProblem(raw.slice(1));
      if (problem) {
        invalid.push(`${sheet.name}!${XLSX.utils.encode_cell({ r, c })}`);
        continue;
      }
      const v = engine.value(si, r, c);
      let cell: XLSX.CellObject;
      if (v instanceof Formula.XlErr) {
        const code = Formula.ERRCODES[v.code];
        cell = code === undefined ? { t: "n", v: 0 } : { t: "e", v: code, w: v.code };
      } else if (typeof v === "number") cell = { t: "n", v };
      else if (typeof v === "boolean") cell = { t: "b", v };
      else cell = { t: "s", v: String(v) };
      const isPackage = fileType === "xlsx" || fileType === "xlsm";
      if (isPackage && cell.t === "s") cell.v = escapeEncodedUnderscores(String(cell.v));
      if (keepsFormula) {
        // Excel's own spelling of the formula (with _xlfn. prefixes) is written to xlsx/xlsm only.
        cell.f = isPackage ? storedFormula(raw.slice(1)) : raw.slice(1);
      }
      ws[XLSX.utils.encode_cell({ r, c })] = cell;
    }
  }
}

export function serializeModel(model: Model): SerializeResult {
  if (model.fileType === "mat" && model.mat) {
    const { file, sheetVars, original } = model.mat;
    const edited = new Set<MatVariable>();
    model.sheets.forEach((sheet, i) => {
      const v = sheetVars[i];
      if (!v || !v.editable) return;
      const data = v.className === "char" ? sheet.cells.map((r) => [r[0] ?? ""]) : sheet.cells.map((r) => r.slice());
      if (JSON.stringify(data) !== original[i]) {
        v.data = data;
        edited.add(v);
      }
    });
    return { bytes: writeMat(file, edited) };
  }
  if (model.fileType === "csv" || model.fileType === "tsv") {
    const delimiter = model.fileType === "tsv" ? "\t" : ",";
    const format = model.delimited?.format ?? { bom: false, eol: "\n", trailingNewline: true };
    return { bytes: serializeDelimited(model.sheets[0]?.cells ?? [[""]], delimiter, format) };
  }

  // Same format as opened: patch the original package so only edited cells change.
  // `invalid` collects the cells whose formulas Excel cannot read; they are saved as text.
  const invalid: string[] = [];
  const source = model.xlsx;
  if (source && source.fileType === model.fileType) {
    try {
      return { bytes: patchPackage(model, source, invalid), formulaWarning: invalidFormulaNote(invalid) };
    } catch (err) {
      if (!(err instanceof XlsxPatchError)) throw err;
      invalid.length = 0;
      const warning =
        `Sheet Editor could not keep the original formatting when saving (${err.message}). ` +
        "The file was rewritten from its cell values, so styles, charts, comments and macros may be lost. " +
        "Keep a backup of the original file.";
      return { bytes: rewriteWorkbook(model, invalid), warning, formulaWarning: invalidFormulaNote(invalid) };
    }
  }
  return { bytes: rewriteWorkbook(model, invalid), formulaWarning: invalidFormulaNote(invalid) };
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
function patchPackage(model: Model, source: XlsxSource, invalid: string[]): Uint8Array {
  const sameSheets =
    model.sheets.length === source.sheetNames.length &&
    model.sheets.every((sheet, i) => sheet.name === source.sheetNames[i]);
  if (!sameSheets) throw new XlsxPatchError("the sheet list changed");
  // A moved cell keeps its formatting in the original package, so a shifted sheet must be rewritten.
  if (model.sheets.some((sheet) => (sheet.shifts ?? 0) > 0)) {
    throw new XlsxPatchError("rows or columns were inserted or deleted, and the formatting cannot follow them");
  }

  const engine = lazy(() => Formula.createEngine(model.sheets, { fallback: storedFallback(model) }));
  const updates: CellUpdate[] = [];
  const sheetCount = Math.max(model.sheets.length, source.snapshot.length);
  for (let si = 0; si < sheetCount; si++) {
    const before = source.snapshot[si] ?? [];
    const after = model.sheets[si]?.cells ?? [];
    const rows = Math.max(before.length, after.length);
    for (let r = 0; r < rows; r++) {
      const cols = Math.max(before[r]?.length ?? 0, after[r]?.length ?? 0);
      for (let c = 0; c < cols; c++) {
        const text = after[r]?.[c] ?? "";
        if (text === (before[r]?.[c] ?? "")) continue;
        if (Formula.isFormula(text) && formulaProblem(text.slice(1)) !== null) {
          invalid.push(`${model.sheets[si].name}!${XLSX.utils.encode_cell({ r, c })}`);
        }
        updates.push({ sheet: si, row: r, col: c, content: cellContent(text, si, r, c, engine) });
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
function cellContent(text: string, si: number, r: number, c: number, engine: () => FormulaEngine): CellContent {
  // A formula Excel cannot read is written as its text, so the file still opens.
  if (Formula.isFormula(text) && formulaProblem(text.slice(1)) === null) {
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
 * so a literal "_x0041_" is written as "_x005F_x0041_" to show as typed.
 */
function escapeEncodedUnderscores(text: string): string {
  return text.replace(/_(?=x[0-9A-Fa-f]{4}_)/g, "_x005F_");
}

/** Write the whole workbook from cell values with SheetJS. Loses formatting. */
function rewriteWorkbook(model: Model, invalid: string[]): Uint8Array {
  const wb = XLSX.utils.book_new();
  const used = new Set<string>();
  const engine = Formula.createEngine(model.sheets, { fallback: storedFallback(model) });
  const packaged = model.fileType === "xlsx" || model.fileType === "xlsm";
  const cellValue = (raw: string) => {
    const v = typedValue(raw);
    return packaged && typeof v === "string" ? escapeEncodedUnderscores(v) : v;
  };
  model.sheets.forEach((sheet, si) => {
    // Sheet names are limited to 31 characters and must be unique.
    let name = sheet.name.slice(0, 31) || "Sheet";
    for (let n = 2; used.has(name); n++) name = `${sheet.name.slice(0, 28)} ${n}`;
    used.add(name);
    const ws = XLSX.utils.aoa_to_sheet(sheet.cells.map((r) => r.map(cellValue)));
    applyFormulas(ws, sheet, si, engine, model.fileType, invalid);
    XLSX.utils.book_append_sheet(wb, ws, name);
  });
  const out = XLSX.write(wb, { type: "array", bookType: model.fileType as XLSX.BookType });
  return new Uint8Array(out);
}

/** Convert a model for "Save As" to another format. */
export function retarget(model: Model, target: string): Model {
  if (target === model.fileType || !FILE_TYPES.has(target)) return model;
  if (target === "mat") {
    throw new Error("Sheet Editor cannot save this file as .mat. Save it as .xlsx or .csv instead.");
  }
  const fromWorkbook = ["xlsx", "xlsm", "ods", "xlsb", "xls"].includes(model.fileType);
  if (fromWorkbook && (target === "csv" || target === "tsv")) {
    // Delimited text has no formulas: write the calculated values.
    const engine = Formula.createEngine(model.sheets, { fallback: storedFallback(model) });
    return {
      ...model,
      fileType: target,
      mat: undefined,
      xlsx: undefined,
      sheets: model.sheets.map((sheet, si) => ({
        ...sheet,
        cells: sheet.cells.map((row, ri) =>
          row.map((raw, ci) => (Formula.isFormula(raw) ? Formula.display(engine.value(si, ri, ci)) : raw)),
        ),
      })),
    };
  }
  // Another format never patches the original package.
  return { ...model, fileType: target as FileType, mat: undefined, xlsx: undefined };
}
