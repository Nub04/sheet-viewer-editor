// The spreadsheet model behind the grid: parse a file into sheets of cell
// text, and serialise them back. Built into its own file (dist/workbook.js)
// and loaded the first time a spreadsheet opens, so previews never load
// SheetJS.
import * as XLSX from "xlsx";
import { parseDelimited, serializeDelimited, DelimitedFormat } from "./csv";
import { MatFile, MatVariable, parseMat, writeMat } from "./mat";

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
}

export interface Model {
  fileType: FileType;
  sheets: Sheet[];
  mat?: { file: MatFile; sheetVars: MatVariable[]; original: string[] };
  delimited?: { delimiter: string; format: DelimitedFormat };
}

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

export function parseModel(bytes: Uint8Array, fileType: FileType): Model {
  return withPrototypeGuard(() => parse(bytes, fileType));
}

/** Excel writes newer functions with a prefix (`_xlfn.CONCAT`); the grid shows the plain name. */
function cleanFormula(f: unknown): string {
  return String(f).replace(/_xlfn\.|_xlws\./g, "");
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

  const wb = XLSX.read(bytes, { type: "array", cellDates: true });
  const sheets: Sheet[] = wb.SheetNames.map((name) => {
    const ws = wb.Sheets[name];
    const ref = ws["!ref"];
    const range = ref ? XLSX.utils.decode_range(ref) : null;
    const opts: XLSX.Sheet2JSONOpts = { header: 1, raw: true, defval: "", blankrows: true };
    // Start at A1 even if the used range doesn't, so references stay right.
    if (range) opts.range = { s: { r: 0, c: 0 }, e: range.e };
    const cells = rectangular(XLSX.utils.sheet_to_json<unknown[]>(ws, opts));
    const fc: Record<string, [string, unknown]> = {};
    for (const addr of Object.keys(ws)) {
      if (addr[0] === "!") continue;
      const cell = ws[addr] as XLSX.CellObject;
      if (!cell || cell.f == null || cell.f === "") continue;
      const { r, c } = XLSX.utils.decode_cell(addr);
      if (!cells[r] || c >= cells[r].length) continue;
      const formula = "=" + cleanFormula(cell.f);
      cells[r][c] = formula;
      const stored = cell.t === "e" ? cell.w || "#VALUE!" : cell.v instanceof Date ? cellText(cell.v) : cell.v;
      fc[`${r}:${c}`] = [formula, stored];
    }
    return { name, cells, editable: true, fc };
  });
  if (sheets.length === 0) sheets.push({ name: "Sheet1", cells: [[""]], editable: true });
  return { fileType, sheets };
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
    if (!Number.isNaN(n)) return n;
  }
  return text;
}

function storedFallback(model: Model): Fallback {
  return (si, r, c, raw) => {
    const hit = model.sheets[si]?.fc?.[`${r}:${c}`];
    return hit && hit[0] === raw ? hit[1] : undefined;
  };
}

/** Write each formula cell with its computed result (and the formula, where the format keeps it). */
function applyFormulas(ws: XLSX.WorkSheet, sheet: Sheet, si: number, engine: FormulaEngine, fileType: FileType) {
  const keepsFormula = fileType === "xlsx" || fileType === "xlsm" || fileType === "ods";
  for (let r = 0; r < sheet.cells.length; r++) {
    const row = sheet.cells[r];
    for (let c = 0; c < row.length; c++) {
      const raw = row[c];
      if (!Formula.isFormula(raw)) continue;
      const v = engine.value(si, r, c);
      let cell: XLSX.CellObject;
      if (v instanceof Formula.XlErr) {
        const code = Formula.ERRCODES[v.code];
        cell = code === undefined ? { t: "n", v: 0 } : { t: "e", v: code, w: v.code };
      } else if (typeof v === "number") cell = { t: "n", v };
      else if (typeof v === "boolean") cell = { t: "b", v };
      else cell = { t: "s", v: String(v) };
      if (keepsFormula) cell.f = raw.slice(1);
      ws[XLSX.utils.encode_cell({ r, c })] = cell;
    }
  }
}

export function serializeModel(model: Model): Uint8Array {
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
    return writeMat(file, edited);
  }
  if (model.fileType === "csv" || model.fileType === "tsv") {
    const delimiter = model.fileType === "tsv" ? "\t" : ",";
    const format = model.delimited?.format ?? { bom: false, eol: "\n", trailingNewline: true };
    return serializeDelimited(model.sheets[0]?.cells ?? [[""]], delimiter, format);
  }

  const wb = XLSX.utils.book_new();
  const used = new Set<string>();
  const engine = Formula.createEngine(model.sheets, { fallback: storedFallback(model) });
  model.sheets.forEach((sheet, si) => {
    // Sheet names are limited to 31 characters and must be unique.
    let name = sheet.name.slice(0, 31) || "Sheet";
    for (let n = 2; used.has(name); n++) name = `${sheet.name.slice(0, 28)} ${n}`;
    used.add(name);
    const ws = XLSX.utils.aoa_to_sheet(sheet.cells.map((r) => r.map(typedValue)));
    applyFormulas(ws, sheet, si, engine, model.fileType);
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
      sheets: model.sheets.map((sheet, si) => ({
        ...sheet,
        cells: sheet.cells.map((row, ri) =>
          row.map((raw, ci) => (Formula.isFormula(raw) ? Formula.display(engine.value(si, ri, ci)) : raw)),
        ),
      })),
    };
  }
  return { ...model, fileType: target as FileType, mat: undefined };
}
