// Writes cell edits back into an existing .xlsx or .xlsm package. Only the
// sheet XML that holds a changed cell is rewritten, and inside it only the
// changed <c> elements (and the <row> elements that contain them) are
// regenerated. Every other part of the package is copied unchanged.
//
// Anything the patcher does not understand throws XlsxPatchError. The caller
// then falls back to a full rewrite, so a structure we cannot patch safely
// never produces a corrupt file.
import { unzipSync, zipSync } from "fflate";

export class XlsxPatchError extends Error {
  constructor(message: string) {
    super(message);
    this.name = "XlsxPatchError";
  }
}

export type FormulaResult =
  | { type: "n"; value: number }
  | { type: "b"; value: boolean }
  | { type: "str"; value: string }
  | { type: "e"; value: string };

export type CellContent =
  | { kind: "empty" }
  | { kind: "number"; value: number }
  | { kind: "boolean"; value: boolean }
  | { kind: "text"; value: string }
  | { kind: "formula"; formula: string; result: FormulaResult };

/** One cell to write. Row and column are zero-based, like the grid model. */
export interface CellUpdate {
  sheet: number;
  row: number;
  col: number;
  content: CellContent;
}

export interface PatchInput {
  bytes: Uint8Array;
  /** Part path of the workbook XML, e.g. "xl/workbook.xml". */
  workbookPart: string;
  /** Part path of each sheet's XML, in workbook order. */
  sheetParts: (string | null)[];
  /**
   * Per sheet, the formula text SheetJS read for each formula cell, keyed
   * "row:col" (zero-based). Used to expand shared-formula dependents.
   */
  formulas: Map<string, string>[];
  updates: CellUpdate[];
}

export interface SheetLayout {
  sheetNames: string[];
  sheetParts: (string | null)[];
  workbookPart: string;
}

const WORKBOOK_PART = "xl/workbook.xml";
const MAX_ROWS = 1048576;
const MAX_COLUMNS = 16384;
const CALC_CHAIN_PART = "xl/calcChain.xml";
const CALC_PR_SUCCESSORS = new Set([
  "oleSize",
  "customWorkbookViews",
  "pivotCaches",
  "smartTagPr",
  "smartTagTypes",
  "webPublishing",
  "fileRecoveryPr",
  "webPublishObjects",
  "extLst",
]);

// ---------------------------------------------------------------- XML reading

interface Attr {
  name: string;
  value: string;
  /** The attribute exactly as written, e.g. `s="3"`. */
  text: string;
}

/** An element with the offsets needed to splice it. */
interface Elem {
  name: string;
  prefix: string;
  /** Name with its prefix, e.g. "x:row". */
  qname: string;
  /** Offset of "<". */
  start: number;
  /** Offset just after the start tag's ">". Equals `end` for self-closing tags. */
  openEnd: number;
  /** Offset of the end tag's "<". Equals `end` for self-closing tags. */
  closeStart: number;
  /** Offset just after the element (after the end tag). */
  end: number;
  selfClosing: boolean;
  attrs: Attr[];
  children: Elem[];
}

interface Tree {
  root: Elem;
  /** Offsets of comments and CDATA sections. Rows must not contain any. */
  specials: number[];
}

const NAME_RE = /^(?:([A-Za-z_][\w.-]*):)?([A-Za-z_][\w.-]*)/;
const ATTR_RE = /([^\s=/>]+)\s*=\s*("([^"]*)"|'([^']*)')/g;

function parseAttributes(text: string): Attr[] {
  const out: Attr[] = [];
  for (const m of text.matchAll(ATTR_RE)) out.push({ name: m[1], value: m[3] ?? m[4] ?? "", text: m[0] });
  return out;
}

function attrValue(el: Elem, name: string): string | undefined {
  return el.attrs.find((a) => a.name === name)?.value;
}

function skipPast(xml: string, from: number, token: string): number {
  const end = xml.indexOf(token, from);
  if (end < 0) throw new XlsxPatchError("unterminated markup in XML");
  return end + token.length;
}

/** Offset of the ">" that ends the tag starting at `lt`, skipping quoted attribute values. */
function tagEnd(xml: string, lt: number): number {
  let quote = "";
  for (let j = lt + 1; j < xml.length; j++) {
    const ch = xml[j];
    if (quote) {
      if (ch === quote) quote = "";
    } else if (ch === '"' || ch === "'") {
      quote = ch;
    } else if (ch === ">") {
      return j;
    }
  }
  throw new XlsxPatchError("unterminated tag in XML");
}

/** Build an element tree with offsets. Throws if the markup is not balanced. */
function parseTree(xml: string): Tree {
  const stack: Elem[] = [];
  const specials: number[] = [];
  let root: Elem | undefined;
  let i = 0;
  for (;;) {
    const lt = xml.indexOf("<", i);
    if (lt < 0) break;
    if (xml.startsWith("<!--", lt)) {
      specials.push(lt);
      i = skipPast(xml, lt, "-->");
      continue;
    }
    if (xml.startsWith("<![CDATA[", lt)) {
      specials.push(lt);
      i = skipPast(xml, lt, "]]>");
      continue;
    }
    if (xml.startsWith("<?", lt)) {
      i = skipPast(xml, lt, "?>");
      continue;
    }
    if (xml.startsWith("<!", lt)) throw new XlsxPatchError("unsupported XML declaration in sheet part");

    const gt = tagEnd(xml, lt);
    const end = gt + 1;
    const isClose = xml[lt + 1] === "/";
    let inner = xml.slice(isClose ? lt + 2 : lt + 1, gt);
    const selfClosing = !isClose && inner.endsWith("/");
    if (selfClosing) inner = inner.slice(0, -1);
    const m = NAME_RE.exec(inner);
    if (!m) throw new XlsxPatchError("malformed tag in XML");
    const prefix = m[1] ?? "";
    const name = m[2];

    if (isClose) {
      const open = stack.pop();
      if (!open || open.name !== name || open.prefix !== prefix) throw new XlsxPatchError("unbalanced tags in XML");
      open.closeStart = lt;
      open.end = end;
    } else {
      const el: Elem = {
        name,
        prefix,
        qname: prefix ? `${prefix}:${name}` : name,
        start: lt,
        openEnd: end,
        closeStart: end,
        end,
        selfClosing,
        attrs: parseAttributes(inner.slice(m[0].length)),
        children: [],
      };
      if (stack.length > 0) stack[stack.length - 1].children.push(el);
      else if (root) throw new XlsxPatchError("XML has more than one root element");
      else root = el;
      if (!selfClosing) stack.push(el);
    }
    i = end;
  }
  if (stack.length > 0 || !root) throw new XlsxPatchError("XML is incomplete");
  return { root, specials };
}

function child(el: Elem, name: string): Elem | undefined {
  return el.children.find((c) => c.name === name);
}

// ------------------------------------------------------------ text helpers

const INVALID_XML_CHAR = /[^\t\n\r\x20-퟿-�\u{10000}-\u{10FFFF}]/u;

/** Escape text for an element body. Refuses characters XML 1.0 cannot store. */
function escapeText(text: string): string {
  if (INVALID_XML_CHAR.test(text)) throw new XlsxPatchError("cell text contains characters XML cannot store");
  return text.replace(/[&<>\r]/g, (ch) => (ch === "\r" ? "&#13;" : ch === "&" ? "&amp;" : ch === "<" ? "&lt;" : "&gt;"));
}

/**
 * Escape text that readers will take as string content. Excel decodes
 * "_xHHHH_" escapes in strings, so a literal underscore before one is written
 * as "_x005F_" to keep the text unchanged.
 */
function escapeStringValue(text: string): string {
  return escapeText(text).replace(/_(?=x[0-9A-Fa-f]{4}_)/g, "_x005F_");
}

/** Decode the predefined and numeric XML entities in an attribute value. */
function decodeEntities(text: string): string {
  return text.replace(/&(#x[0-9a-fA-F]+|#\d+|amp|lt|gt|quot|apos);/g, (_m, body: string) => {
    if (body[0] === "#") {
      const code = body[1] === "x" ? parseInt(body.slice(2), 16) : parseInt(body.slice(1), 10);
      return String.fromCodePoint(code);
    }
    return { amp: "&", lt: "<", gt: ">", quot: '"', apos: "'" }[body] ?? "";
  });
}

function columnNumber(letters: string): number {
  let n = 0;
  for (const ch of letters) n = n * 26 + (ch.charCodeAt(0) - 64);
  return n;
}

function columnLetters(n: number): string {
  let s = "";
  for (let k = n; k > 0; k = Math.floor((k - 1) / 26)) s = String.fromCharCode(65 + ((k - 1) % 26)) + s;
  return s;
}

function cellRef(row: number, col: number): string {
  return columnLetters(col) + row;
}

/** Parse "B7" (or "$B$7") into one-based row and column. */
function parseCellRef(ref: string | undefined): { row: number; col: number } | null {
  const m = /^\$?([A-Z]{1,3})\$?(\d+)$/.exec(ref ?? "");
  if (!m) return null;
  const row = Number(m[2]);
  const col = columnNumber(m[1]);
  return row >= 1 && col <= MAX_COLUMNS ? { row, col } : null;
}

interface Range {
  r1: number;
  c1: number;
  r2: number;
  c2: number;
}

function parseRange(ref: string | undefined): Range | null {
  const [a, b] = (ref ?? "").split(":");
  const start = parseCellRef(a);
  const end = b === undefined ? start : parseCellRef(b);
  if (!start || !end) return null;
  return { r1: start.row, c1: start.col, r2: end.row, c2: end.col };
}

function inRange(range: Range, row: number, col: number): boolean {
  return row >= range.r1 && row <= range.r2 && col >= range.c1 && col <= range.c2;
}

function qualify(prefix: string, name: string): string {
  return prefix ? `${prefix}:${name}` : name;
}

// ------------------------------------------------------------- part access

function decodeXml(bytes: Uint8Array, part: string): string {
  let text: string;
  try {
    text = new TextDecoder("utf-8", { fatal: true, ignoreBOM: true }).decode(bytes);
  } catch {
    throw new XlsxPatchError(`${part} is not valid UTF-8`);
  }
  const declared = /^﻿?<\?xml[^>]*\bencoding\s*=\s*["']([^"']+)["']/i.exec(text);
  if (declared && !/^utf-?8$/i.test(declared[1])) throw new XlsxPatchError(`${part} is not UTF-8 encoded`);
  return text;
}

function encodeXml(text: string): Uint8Array {
  return new TextEncoder().encode(text);
}

/** Resolve a relationship target against the folder of the part that holds it. */
function resolveTarget(baseDir: string, target: string): string {
  const segments = target.startsWith("/") ? [] : baseDir.split("/").filter(Boolean);
  for (const seg of target.replace(/^\//, "").split("/")) {
    if (seg === "" || seg === ".") continue;
    if (seg === "..") segments.pop();
    else segments.push(seg);
  }
  return segments.join("/");
}

function relsPartFor(part: string): { dir: string; rels: string } {
  const slash = part.lastIndexOf("/");
  const dir = slash < 0 ? "" : part.slice(0, slash);
  const file = part.slice(slash + 1);
  return { dir, rels: `${dir ? dir + "/" : ""}_rels/${file}.rels` };
}

/**
 * Read the workbook's sheet list and the XML part behind each sheet, using
 * xl/workbook.xml and its relationships. Only these two parts are inflated.
 */
export function readSheetLayout(bytes: Uint8Array): SheetLayout {
  const wanted = new Set([WORKBOOK_PART, relsPartFor(WORKBOOK_PART).rels]);
  let files: Record<string, Uint8Array>;
  try {
    files = unzipSync(bytes, { filter: (f) => wanted.has(f.name) });
  } catch {
    throw new XlsxPatchError("the file is not a readable zip package");
  }
  const workbookXml = files[WORKBOOK_PART];
  const relsXml = files[relsPartFor(WORKBOOK_PART).rels];
  if (!workbookXml || !relsXml) throw new XlsxPatchError("the package has no workbook relationships");

  const relationships = new Map<string, Attr[]>();
  for (const rel of parseTree(decodeXml(relsXml, "workbook relationships")).root.children) {
    if (rel.name === "Relationship") relationships.set(attrValue(rel, "Id") ?? "", rel.attrs);
  }

  const sheetsEl = child(parseTree(decodeXml(workbookXml, WORKBOOK_PART)).root, "sheets");
  if (!sheetsEl) throw new XlsxPatchError("the workbook lists no sheets");
  const sheetNames: string[] = [];
  const sheetParts: (string | null)[] = [];
  const baseDir = relsPartFor(WORKBOOK_PART).dir;
  for (const sheet of sheetsEl.children) {
    if (sheet.name !== "sheet") continue;
    const name = decodeEntities(attrValue(sheet, "name") ?? "");
    const rid = sheet.attrs.find((a) => a.name === "r:id" || a.name.endsWith(":id"))?.value;
    const rel = rid === undefined ? undefined : relationships.get(rid);
    const type = rel?.find((a) => a.name === "Type")?.value ?? "";
    const mode = rel?.find((a) => a.name === "TargetMode")?.value;
    const target = rel?.find((a) => a.name === "Target")?.value;
    sheetNames.push(name);
    sheetParts.push(target && mode !== "External" && /\/worksheet$/.test(type) ? resolveTarget(baseDir, target) : null);
  }
  return { sheetNames, sheetParts, workbookPart: WORKBOOK_PART };
}

// ------------------------------------------------------------ sheet patching

/** Rows and cells of a sheet, indexed for lookups while patching. */
interface SheetIndex {
  rows: Map<number, Elem>;
  cells: Map<string, Elem>;
  /** Shared-formula masters (with ref) and their dependents, keyed "row:col" (one-based). */
  /** Ranges covered by array and data-table formulas. */
  arrayRanges: Range[];
}

function indexSheet(sheetData: Elem, prefix: string): SheetIndex {
  const rows = new Map<number, Elem>();
  const cells = new Map<string, Elem>();
  const arrayRanges: Range[] = [];
  let lastRow = 0;
  for (const row of sheetData.children) {
    if (row.name !== "row" || row.prefix !== prefix) throw new XlsxPatchError("sheetData holds an unexpected element");
    const rowNum = Number(attrValue(row, "r"));
    if (!Number.isInteger(rowNum) || rowNum < 1 || rowNum > MAX_ROWS) throw new XlsxPatchError("a row has no valid r");
    if (rowNum <= lastRow) throw new XlsxPatchError("rows are out of order");
    lastRow = rowNum;
    rows.set(rowNum, row);
    let lastCol = 0;
    for (const cell of row.children) {
      if (cell.name !== "c" || cell.prefix !== prefix) throw new XlsxPatchError("a row holds an unexpected element");
      const ref = parseCellRef(attrValue(cell, "r"));
      if (!ref || ref.row !== rowNum) throw new XlsxPatchError("a cell has no valid r");
      if (ref.col <= lastCol) throw new XlsxPatchError("cells are out of order");
      lastCol = ref.col;
      cells.set(`${ref.row}:${ref.col}`, cell);
      const f = child(cell, "f");
      const type = f && attrValue(f, "t");
      if (f && (type === "array" || type === "dataTable")) {
        const range = parseRange(attrValue(f, "ref"));
        if (!range) throw new XlsxPatchError("an array formula has no valid ref");
        arrayRanges.push(range);
      }
    }
  }
  return { rows, cells, arrayRanges };
}

interface SheetPatch {
  xml: string;
  /** True when a formula was added, removed or replaced (calcChain must go). */
  formulaChanged: boolean;
}

// ------------------------------------------------------------ formula text

/**
 * Functions added after Excel 2007. Excel stores them with an "_xlfn." prefix;
 * without it the file shows #NAME? until the formula is re-entered. FILTER and
 * SORT take "_xlfn._xlws." instead. LET and LAMBDA are left out on purpose:
 * their parameter names need a second prefix that this writer does not add.
 */
const XLFN_FUNCTIONS = new Set([
  "AGGREGATE", "BETA.DIST", "BETA.INV", "BINOM.DIST", "BINOM.DIST.RANGE", "BINOM.INV", "BITAND", "BITLSHIFT",
  "BITOR", "BITRSHIFT", "BITXOR", "CEILING.MATH", "CEILING.PRECISE", "CHISQ.DIST", "CHISQ.DIST.RT", "CHISQ.INV",
  "CHISQ.INV.RT", "CHISQ.TEST", "CONCAT", "CONFIDENCE.NORM", "CONFIDENCE.T", "COT", "COTH", "COVARIANCE.P",
  "COVARIANCE.S", "CSC", "CSCH", "DAYS", "DECIMAL", "ECMA.CEILING", "ENCODEURL", "ERF.PRECISE", "ERFC.PRECISE",
  "EXPON.DIST", "F.DIST", "F.DIST.RT", "F.INV", "F.INV.RT", "F.TEST", "FILTERXML", "FLOOR.MATH", "FLOOR.PRECISE",
  "FORECAST.ETS", "FORECAST.ETS.CONFINT", "FORECAST.ETS.SEASONALITY", "FORECAST.ETS.STAT", "FORECAST.LINEAR",
  "FORMULATEXT", "GAMMA", "GAMMA.DIST", "GAMMA.INV", "GAMMALN.PRECISE", "GAUSS", "HYPGEOM.DIST", "IFNA", "IFS",
  "IMCOSH", "IMCOT", "IMCSC", "IMCSCH", "IMSEC", "IMSECH", "IMSINH", "IMTAN", "ISFORMULA", "ISO.CEILING",
  "ISOWEEKNUM", "LOGNORM.DIST", "LOGNORM.INV", "MAXIFS", "MINIFS", "MODE.MULT", "MODE.SNGL", "MUNIT",
  "NEGBINOM.DIST", "NETWORKDAYS.INTL", "NORM.DIST", "NORM.INV", "NORM.S.DIST", "NORM.S.INV", "NUMBERVALUE",
  "PDURATION", "PERCENTILE.EXC", "PERCENTILE.INC", "PERCENTRANK.EXC", "PERCENTRANK.INC", "PERMUTATIONA", "PHI",
  "POISSON.DIST", "QUARTILE.EXC", "QUARTILE.INC", "RANDARRAY", "RANK.AVG", "RANK.EQ", "RRI", "SEC", "SECH",
  "SEQUENCE", "SHEET", "SHEETS", "SKEW.P", "STDEV.P", "STDEV.S", "SWITCH", "SORTBY", "T.DIST", "T.DIST.2T",
  "T.DIST.RT", "T.INV", "T.INV.2T", "T.TEST", "TEXTJOIN", "UNICHAR", "UNICODE", "UNIQUE", "VAR.P", "VAR.S",
  "WEBSERVICE", "WEIBULL.DIST", "WORKDAY.INTL", "XLOOKUP", "XMATCH", "XOR", "Z.TEST",
]);
const XLWS_FUNCTIONS = new Set(["FILTER", "SORT"]);

type FormulaTokenKind = "text" | "sheet" | "func" | "cell" | "name" | "number" | "space" | "char";
interface FormulaToken {
  kind: FormulaTokenKind;
  text: string;
}

/**
 * One alternative per kind of formula token, tried in order. Identifiers are
 * consumed whole, so "LOG10(" is a function and "A1" inside a name is not a
 * reference. Anything else is taken one character at a time.
 */
const FORMULA_TOKEN = new RegExp(
  [
    String.raw`"(?:[^"]|"")*"`, // string literal
    String.raw`\[[^[\]]*\]`, // part of a structured reference
    String.raw`'(?:[^']|'')*'!`, // quoted sheet name
    String.raw`[A-Za-z_][\w.]*!`, // sheet name
    String.raw`\$?[A-Za-z]{1,3}\$?\d+(?![\w.(!])`, // cell reference
    String.raw`\$?[A-Za-z_][\w.]*\(`, // function name
    String.raw`\$?[A-Za-z_][\w.]*`, // other name, or a column in A:B
    String.raw`\$?\d+(?:\.\d*)?(?:[Ee][+-]?\d+)?|\.\d+(?:[Ee][+-]?\d+)?`, // number, or a row in 1:2
    String.raw`\s+`,
    String.raw`[\s\S]`,
  ].join("|"),
  "g",
);

function classifyToken(text: string): FormulaTokenKind {
  if (text.length > 1 && text[0] === '"') return "text";
  if (text.length > 1 && text[0] === "[") return "text";
  if (/^'(?:[^']|'')*'!$/.test(text) || /^[A-Za-z_][\w.]*!$/.test(text)) return "sheet";
  if (/^\$?[A-Za-z_]/.test(text) && text.endsWith("(")) return "func";
  if (/^\$?[A-Za-z]{1,3}\$?\d+$/.test(text)) return "cell";
  if (/^\s+$/.test(text)) return "space";
  if (/^\$?[A-Za-z_][\w.]*$/.test(text)) return "name";
  if (/^(?:\$?\d+(?:\.\d*)?(?:[Ee][+-]?\d+)?|\.\d+(?:[Ee][+-]?\d+)?)$/.test(text)) return "number";
  return "char";
}

function tokenizeFormula(formula: string): FormulaToken[] {
  return [...formula.matchAll(FORMULA_TOKEN)].map((m) => ({ kind: classifyToken(m[0]), text: m[0] }));
}

/**
 * Formula text as Excel stores it: post-2007 function names get their
 * "_xlfn." prefix. Only function calls are touched, so a sheet called
 * 'Days (2024)' keeps its name. SheetJS drops the prefix when it reads, so
 * formulas taken from it need it back.
 */
export function storedFormula(formula: string): string {
  return tokenizeFormula(formula)
    .map((tok) => {
      if (tok.kind !== "func") return tok.text;
      const name = tok.text.slice(0, -1).toUpperCase();
      if (XLWS_FUNCTIONS.has(name)) return `_xlfn._xlws.${name}(`;
      if (XLFN_FUNCTIONS.has(name)) return `_xlfn.${name}(`;
      return tok.text;
    })
    .join("");
}

/** A cell reference such as "$B7" or "C$3", moved by the given offset where it is relative. */
function shiftedCell(text: string, dRow: number, dCol: number): string {
  const m = /^(\$?)([A-Za-z]{1,3})(\$?)(\d+)$/.exec(text);
  if (!m || (dRow === 0 && dCol === 0)) return text;
  const col = m[1] ? columnNumber(m[2].toUpperCase()) : columnNumber(m[2].toUpperCase()) + dCol;
  const row = m[3] ? Number(m[4]) : Number(m[4]) + dRow;
  if (row < 1 || row > MAX_ROWS || col < 1 || col > MAX_COLUMNS) return "#REF!";
  return `${m[1]}${columnLetters(col)}${m[3]}${row}`;
}

/**
 * The formula for a shared-formula dependent: every relative reference moves
 * by the dependent's offset from the master. Text in string literals, sheet
 * names, structured references and function names is left alone.
 */
export function shiftFormula(formula: string, dRow: number, dCol: number): string {
  const tokens = tokenizeFormula(formula);
  const adjacentToColon = (i: number, step: number): boolean => {
    for (let j = i + step; j >= 0 && j < tokens.length; j += step) {
      if (tokens[j].kind === "space") continue;
      return tokens[j].text === ":";
    }
    return false;
  };
  return tokens
    .map((tok, i) => {
      if (tok.kind === "cell") return shiftedCell(tok.text, dRow, dCol);
      const isRangeEnd = adjacentToColon(i, -1) || adjacentToColon(i, 1);
      if (!isRangeEnd) return tok.text;
      if (tok.kind === "name" && /^\$?[A-Za-z]{1,3}$/.test(tok.text)) {
        const m = /^(\$?)([A-Za-z]{1,3})$/.exec(tok.text)!;
        const col = m[1] ? columnNumber(m[2].toUpperCase()) : columnNumber(m[2].toUpperCase()) + dCol;
        return col < 1 || col > MAX_COLUMNS ? "#REF!" : `${m[1]}${columnLetters(col)}`;
      }
      if (tok.kind === "number" && /^\$?\d+$/.test(tok.text)) {
        const m = /^(\$?)(\d+)$/.exec(tok.text)!;
        const row = m[1] ? Number(m[2]) : Number(m[2]) + dRow;
        return row < 1 || row > MAX_ROWS ? "#REF!" : `${m[1]}${row}`;
      }
      return tok.text;
    })
    .join("");
}

/**
 * Why formula text (without its "=") cannot be stored as a formula, or null.
 * Only mistakes Excel refuses to open are reported. Anything else is trusted.
 */
export function formulaProblem(formula: string): string | null {
  const tokens = tokenizeFormula(formula);
  let depth = 0;
  for (const tok of tokens) {
    if (tok.kind === "char" && tok.text === '"') return "it has an unterminated string";
    if (tok.kind === "func" || tok.text === "(") depth++;
    else if (tok.text === ")") depth--;
    if (depth < 0) return "it has an unmatched )";
  }
  if (depth !== 0) return "it has unmatched parentheses";
  const last = [...tokens].reverse().find((tok) => tok.kind !== "space");
  if (!last) return "it is empty";
  if (last.kind === "char" && "+-*/^&=<>,:".includes(last.text)) return "it ends with an operator";
  return null;
}

/**
 * Formula text for every shared-formula dependent of the given sheet parts,
 * keyed "row:col" (zero-based). The text comes from the master's own <f>
 * element in the sheet XML, shifted to the dependent's cell, so it does not
 * depend on how SheetJS reads shared formulas.
 */
export function sharedFormulaTexts(bytes: Uint8Array, parts: (string | null)[]): Map<string, string>[] {
  const wanted = new Set(parts.filter((p): p is string => p !== null));
  let files: Record<string, Uint8Array>;
  try {
    files = unzipSync(bytes, { filter: (f) => wanted.has(f.name) });
  } catch {
    return parts.map(() => new Map());
  }
  return parts.map((part) => {
    const out = new Map<string, string>();
    const data = part === null ? undefined : files[part];
    if (!data) return out;
    try {
      const xml = decodeXml(data, part!);
      if (!xml.includes("shared")) return out;
      const sheetData = child(parseTree(xml).root, "sheetData");
      const masters = new Map<string, { row: number; col: number; text: string }>();
      const dependents: { row: number; col: number; si: string }[] = [];
      for (const row of sheetData?.children ?? []) {
        for (const cell of row.children) {
          const f = child(cell, "f");
          const si = f && attrValue(f, "si");
          if (!f || attrValue(f, "t") !== "shared" || si === undefined) continue;
          const ref = parseCellRef(attrValue(cell, "r"));
          if (!ref) continue;
          if (attrValue(f, "ref") !== undefined) {
            masters.set(si, { ...ref, text: decodeEntities(xml.slice(f.openEnd, f.closeStart)) });
          } else {
            dependents.push({ ...ref, si });
          }
        }
      }
      for (const dep of dependents) {
        const master = masters.get(dep.si);
        if (!master) continue;
        out.set(`${dep.row - 1}:${dep.col - 1}`, shiftFormula(master.text, dep.row - master.row, dep.col - master.col));
      }
    } catch {
      // Unreadable sheet XML: the caller keeps the text SheetJS gave.
      out.clear();
    }
    return out;
  });
}

/** A column's default style from the <cols> element. */
interface ColumnStyle {
  min: number;
  max: number;
  style: string;
}

/**
 * The style an absent cell would show: the row's own style when the row has
 * customFormat, otherwise its column's style. A new cell starts with it, so
 * it looks like the empty cell it replaces.
 */
function inheritedStyle(row: Elem | undefined, col: number, columns: ColumnStyle[]): string | undefined {
  const customRow = row && ["1", "true"].includes(attrValue(row, "customFormat") ?? "");
  const rowStyle = customRow ? attrValue(row, "s") : undefined;
  if (rowStyle !== undefined) return rowStyle;
  return columns.find((c) => col >= c.min && col <= c.max)?.style;
}

/** Build the XML for one cell. Returns null when the cell should disappear. */
function cellElement(prefix: string, ref: string, keptAttrs: Attr[], content: CellContent): string | null {
  const p = prefix ? prefix + ":" : "";
  const attrText = keptAttrs.map((a) => " " + a.text).join("");
  if (content.kind === "empty") {
    return keptAttrs.length > 0 ? `<${p}c r="${ref}"${attrText}/>` : null;
  }
  let typeAttr = "";
  let body: string;
  switch (content.kind) {
    case "number":
      body = `<${p}v>${finiteNumber(content.value)}</${p}v>`;
      break;
    case "boolean":
      typeAttr = ' t="b"';
      body = `<${p}v>${content.value ? 1 : 0}</${p}v>`;
      break;
    case "text":
      typeAttr = ' t="inlineStr"';
      body = `<${p}is><${p}t xml:space="preserve">${escapeStringValue(content.value)}</${p}t></${p}is>`;
      break;
    case "formula": {
      const result = content.result;
      const value =
        result.type === "n"
          ? { t: "", v: finiteNumber(result.value) }
          : result.type === "b"
            ? { t: ' t="b"', v: result.value ? "1" : "0" }
            : { t: ` t="${result.type}"`, v: result.type === "str" ? escapeStringValue(result.value) : escapeText(result.value) };
      typeAttr = value.t;
      body = `<${p}f>${escapeText(storedFormula(content.formula))}</${p}f><${p}v>${value.v}</${p}v>`;
      break;
    }
  }
  return `<${p}c r="${ref}"${attrText}${typeAttr}>${body}</${p}c>`;
}

function finiteNumber(n: number): string {
  if (!Number.isFinite(n)) throw new XlsxPatchError("a cell holds a number that is not finite");
  return String(n);
}

/**
 * Re-emit the children of an element between `from` and `to`, keeping the
 * source text of every child that is not replaced. `replace` maps a child's
 * key to its new text (null removes it); `inserts` adds new children before
 * the first existing child with a larger key.
 */
function spliceChildren(
  xml: string,
  children: Elem[],
  from: number,
  to: number,
  keyOf: (el: Elem) => number,
  replace: Map<number, string | null>,
  inserts: Map<number, string>,
): string {
  const pending = [...inserts.keys()].sort((a, b) => a - b);
  let next = 0;
  let out = "";
  let pos = from;
  const flushBefore = (limit: number) => {
    while (next < pending.length && pending[next] < limit) out += inserts.get(pending[next++]);
  };
  for (const el of children) {
    const key = keyOf(el);
    const keyed = !Number.isNaN(key);
    flushBefore(keyed ? key : Infinity);
    out += xml.slice(pos, el.start);
    pos = el.end;
    if (keyed && replace.has(key)) out += replace.get(key) ?? "";
    else out += xml.slice(el.start, el.end);
  }
  flushBefore(Infinity);
  return out + xml.slice(pos, to);
}

/** Text of an element with its children replaced, keeping its own start and end tags. */
function rebuildElement(
  xml: string,
  el: Elem,
  keyOf: (child: Elem) => number,
  replace: Map<number, string | null>,
  inserts: Map<number, string>,
  stripSpans: boolean,
): string {
  let open = xml.slice(el.start, el.openEnd);
  if (stripSpans) open = open.replace(/\s+spans\s*=\s*("[^"]*"|'[^']*')/, "");
  if (el.selfClosing) {
    // An empty element that gains children needs a real end tag.
    const body = spliceChildren(xml, [], el.openEnd, el.openEnd, keyOf, replace, inserts);
    return open.replace(/\/>$/, ">") + body + `</${el.qname}>`;
  }
  const body = spliceChildren(xml, el.children, el.openEnd, el.closeStart, keyOf, replace, inserts);
  return open + body + xml.slice(el.closeStart, el.end);
}

/** Expand a shared-formula dependent into its own formula, keeping the cell's other content. */
function expandDependent(xml: string, cell: Elem, formulaEl: Elem, text: string): string {
  const prefix = formulaEl.prefix ? formulaEl.prefix + ":" : "";
  const replacement = `<${prefix}f>${escapeText(storedFormula(text))}</${prefix}f>`;
  return xml.slice(cell.start, formulaEl.start) + replacement + xml.slice(formulaEl.end, cell.end);
}

function patchSheetXml(
  xml: string,
  updates: CellUpdate[],
  formulas: Map<string, string> | undefined,
): SheetPatch {
  const { root, specials } = parseTree(xml);
  if (root.name !== "worksheet") throw new XlsxPatchError("sheet part is not a worksheet");
  const sheetDataEls = root.children.filter((c) => c.name === "sheetData");
  if (sheetDataEls.length !== 1) throw new XlsxPatchError("sheet part has no single sheetData");
  const sheetData = sheetDataEls[0];
  const prefix = sheetData.prefix;
  if (specials.some((pos) => pos > sheetData.start && pos < sheetData.end)) {
    throw new XlsxPatchError("sheetData contains a comment or CDATA section");
  }
  const index = indexSheet(sheetData, prefix);
  const columns: ColumnStyle[] = (child(root, "cols")?.children ?? [])
    .filter((c) => c.name === "col" && attrValue(c, "style") !== undefined)
    .map((c) => ({ min: Number(attrValue(c, "min")), max: Number(attrValue(c, "max")), style: attrValue(c, "style")! }));

  // Last write wins when the same cell appears twice in one batch.
  const wanted = new Map<string, { row: number; col: number; content: CellContent }>();
  for (const u of updates) {
    const row = u.row + 1;
    const col = u.col + 1;
    if (row > MAX_ROWS || col > MAX_COLUMNS) throw new XlsxPatchError("a cell is outside the sheet grid");
    wanted.set(`${row}:${col}`, { row, col, content: u.content });
  }

  for (const { row, col, content } of wanted.values()) {
    if (content.kind === "empty" && !index.cells.has(`${row}:${col}`)) continue;
    if (index.arrayRanges.some((range) => inRange(range, row, col))) {
      throw new XlsxPatchError(`cell ${cellRef(row, col)} is part of an array formula`);
    }
  }

  const replace = new Map<string, Map<number, string | null>>();
  const inserts = new Map<string, Map<number, string>>();
  const setIn = <V>(map: Map<string, Map<number, V>>, row: number, col: number, value: V) => {
    const key = String(row);
    if (!map.has(key)) map.set(key, new Map());
    map.get(key)!.set(col, value);
  };
  let formulaChanged = false;
  // Extent of the cells that hold content after the patch.
  let minRow = Infinity;
  let minCol = Infinity;
  let maxRow = 0;
  let maxCol = 0;

  // Shared formulas: a master that is overwritten takes its dependents with it,
  // so every dependent of that group is written out as its own formula first.
  const overwrittenMasters = new Set<string>();
  for (const { row, col } of wanted.values()) {
    const cell = index.cells.get(`${row}:${col}`);
    if (!cell) continue;
    // Dynamic-array and rich-value metadata describe the old value; do not guess.
    if (cell.attrs.some((a) => a.name === "cm" || a.name === "vm")) {
      throw new XlsxPatchError(`cell ${cellRef(row, col)} carries dynamic array or rich value metadata`);
    }
    const f = child(cell, "f");
    if (f && attrValue(f, "t") === "shared" && attrValue(f, "ref") !== undefined) {
      const si = attrValue(f, "si");
      if (si !== undefined) overwrittenMasters.add(si);
    }
  }
  if (overwrittenMasters.size > 0) {
    for (const [key, cell] of index.cells) {
      const f = child(cell, "f");
      if (!f || attrValue(f, "t") !== "shared" || attrValue(f, "ref") !== undefined) continue;
      const si = attrValue(f, "si");
      if (si === undefined || !overwrittenMasters.has(si)) continue;
      if (wanted.has(key)) continue;
      const [row, col] = key.split(":").map(Number);
      const text = formulas?.get(`${row - 1}:${col - 1}`);
      if (text === undefined) throw new XlsxPatchError(`no formula text is known for shared formula at ${cellRef(row, col)}`);
      setIn(replace, row, col, expandDependent(xml, cell, f, text));
    }
  }

  for (const { row, col, content } of wanted.values()) {
    const ref = cellRef(row, col);
    const existing = index.cells.get(`${row}:${col}`);
    const f = existing && child(existing, "f");
    if (f || content.kind === "formula") formulaChanged = true;
    if (content.kind !== "empty") {
      minRow = Math.min(minRow, row);
      minCol = Math.min(minCol, col);
      maxRow = Math.max(maxRow, row);
      maxCol = Math.max(maxCol, col);
    }
    if (existing) {
      const kept = existing.attrs.filter((a) => a.name !== "r" && a.name !== "t");
      setIn(replace, row, col, cellElement(prefix, ref, kept, content));
    } else if (content.kind !== "empty") {
      const style = inheritedStyle(index.rows.get(row), col, columns);
      const kept = style === undefined ? [] : [{ name: "s", value: style, text: `s="${style}"` }];
      setIn(inserts, row, col, cellElement(prefix, ref, kept, content) ?? "");
    }
  }

  // Build the rows that change, and the rows that do not exist yet.
  const rowReplace = new Map<number, string | null>();
  const rowInserts = new Map<number, string>();
  const touchedRows = new Set<number>([...replace.keys(), ...inserts.keys()].map(Number));
  for (const rowNum of touchedRows) {
    const cellReplace = new Map<number, string | null>(replace.get(String(rowNum)) ?? []);
    const cellInsert = new Map<number, string>(inserts.get(String(rowNum)) ?? []);
    const row = index.rows.get(rowNum);
    const colOf = (el: Elem) => parseCellRef(attrValue(el, "r"))?.col ?? Number.NaN;
    if (row) {
      rowReplace.set(rowNum, rebuildElement(xml, row, colOf, cellReplace, cellInsert, true));
    } else {
      const p = prefix ? prefix + ":" : "";
      const body = [...cellInsert.keys()].sort((a, b) => a - b).map((k) => cellInsert.get(k));
      rowInserts.set(rowNum, `<${p}row r="${rowNum}">${body.join("")}</${p}row>`);
    }
  }

  // Dimension: grow the reported extent to cover content added above, left of, or beyond it.
  const edits: { start: number; end: number; text: string }[] = [];
  const dimension = root.children.find((c) => c.name === "dimension");
  const dim = dimension && parseRange(attrValue(dimension, "ref"));
  if (dimension && dim && (minRow < dim.r1 || minCol < dim.c1 || maxRow > dim.r2 || maxCol > dim.c2)) {
    const ref = `${cellRef(Math.min(dim.r1, minRow), Math.min(dim.c1, minCol))}:${cellRef(Math.max(dim.r2, maxRow), Math.max(dim.c2, maxCol))}`;
    const text = xml
      .slice(dimension.start, dimension.end)
      .replace(/(\bref\s*=\s*)("[^"]*"|'[^']*')/, (_m, lead: string) => `${lead}"${ref}"`);
    edits.push({ start: dimension.start, end: dimension.end, text });
  }

  if (rowReplace.size > 0 || rowInserts.size > 0) {
    const rowKey = (el: Elem) => {
      const r = Number(attrValue(el, "r"));
      return el.name === "row" && Number.isInteger(r) ? r : Number.NaN;
    };
    const replaceRows = new Map<number, string | null>(rowReplace);
    const insertRows = new Map<number, string>(rowInserts);
    const text = rebuildElement(xml, sheetData, rowKey, replaceRows, insertRows, false);
    edits.push({ start: sheetData.start, end: sheetData.end, text });
  }

  let out = xml;
  for (const edit of edits.sort((a, b) => b.start - a.start)) {
    out = out.slice(0, edit.start) + edit.text + out.slice(edit.end);
  }
  return { xml: out, formulaChanged };
}

// ------------------------------------------------------------- package level

/**
 * Header rows of the tables on a sheet. Their cells must match the table's
 * column names, so edits there cannot be patched in place.
 */
function tableHeaderRanges(files: Record<string, Uint8Array>, sheetPart: string): Range[] {
  const { dir, rels } = relsPartFor(sheetPart);
  if (!files[rels]) return [];
  const ranges: Range[] = [];
  for (const rel of parseTree(decodeXml(files[rels], rels)).root.children) {
    if (rel.name !== "Relationship" || !(attrValue(rel, "Type") ?? "").endsWith("/table")) continue;
    const target = resolveTarget(dir, attrValue(rel, "Target") ?? "");
    if (!files[target]) continue;
    const table = parseTree(decodeXml(files[target], target)).root;
    const range = parseRange(attrValue(table, "ref"));
    const headerRows = Number(attrValue(table, "headerRowCount") ?? "1");
    if (!range || !(headerRows >= 1)) continue;
    ranges.push({ r1: range.r1, c1: range.c1, r2: range.r1 + headerRows - 1, c2: range.c2 });
  }
  return ranges;
}

/** Make calcChain.xml, its content type and its relationship disappear. */
function removeCalcChain(files: Record<string, Uint8Array>, workbookPart: string): void {
  const rels = relsPartFor(workbookPart).rels;
  const removed = new Set<string>([CALC_CHAIN_PART]);
  if (files[rels]) {
    const xml = decodeXml(files[rels], rels);
    const root = parseTree(xml).root;
    const isChain = (el: Elem) => (attrValue(el, "Type") ?? "").endsWith("/calcChain");
    for (const el of root.children) {
      if (el.name === "Relationship" && isChain(el)) {
        removed.add(resolveTarget(relsPartFor(workbookPart).dir, attrValue(el, "Target") ?? ""));
      }
    }
    files[rels] = encodeXml(withoutChildren(xml, root, (el) => el.name === "Relationship" && isChain(el)));
  }
  if (files["[Content_Types].xml"]) {
    const xml = decodeXml(files["[Content_Types].xml"], "[Content_Types].xml");
    const root = parseTree(xml).root;
    const isChainOverride = (el: Elem) => {
      const name = (attrValue(el, "PartName") ?? "").replace(/^\//, "");
      return el.name === "Override" && removed.has(name);
    };
    files["[Content_Types].xml"] = encodeXml(withoutChildren(xml, root, isChainOverride));
  }
  for (const part of removed) delete files[part];
}

function withoutChildren(xml: string, parent: Elem, drop: (el: Elem) => boolean): string {
  let out = "";
  let pos = 0;
  for (const el of parent.children) {
    if (!drop(el)) continue;
    out += xml.slice(pos, el.start);
    pos = el.end;
  }
  return out + xml.slice(pos);
}

/** Set fullCalcOnLoad="1" on calcPr, adding calcPr in schema order when it is missing. */
function requestFullCalcOnLoad(xml: string): string {
  const root = parseTree(xml).root;
  const calcPr = child(root, "calcPr");
  if (calcPr) {
    const open = xml.slice(calcPr.start, calcPr.openEnd);
    const updated = /\sfullCalcOnLoad\s*=/.test(open)
      ? open.replace(/(\sfullCalcOnLoad\s*=\s*)("[^"]*"|'[^']*')/, '$1"1"')
      : open.replace(/\s*\/?>$/, (end) => ` fullCalcOnLoad="1"${end}`);
    return xml.slice(0, calcPr.start) + updated + xml.slice(calcPr.openEnd);
  }
  const successor = root.children.find((c) => CALC_PR_SUCCESSORS.has(c.name));
  const at = successor ? successor.start : root.closeStart;
  const element = `<${qualify(root.prefix, "calcPr")} fullCalcOnLoad="1"/>`;
  return xml.slice(0, at) + element + xml.slice(at);
}

/**
 * Write the updates into a copy of the package. Parts that are not touched
 * are passed through as the same bytes. Throws XlsxPatchError when a change
 * cannot be made safely.
 */
export function patchXlsx(input: PatchInput): Uint8Array {
  let files: Record<string, Uint8Array>;
  try {
    files = unzipSync(input.bytes);
  } catch {
    throw new XlsxPatchError("the file is not a readable zip package");
  }
  const bySheet = new Map<number, CellUpdate[]>();
  for (const u of input.updates) {
    if (!bySheet.has(u.sheet)) bySheet.set(u.sheet, []);
    bySheet.get(u.sheet)!.push(u);
  }
  if (bySheet.size === 0) return input.bytes;

  let calcChainStale = false;
  for (const [sheet, updates] of bySheet) {
    const part = input.sheetParts[sheet];
    if (!part) throw new XlsxPatchError(`sheet ${sheet + 1} is not a worksheet part`);
    const data = files[part];
    if (!data) throw new XlsxPatchError(`sheet part ${part} is missing`);
    const headers = tableHeaderRanges(files, part);
    for (const u of updates) {
      if (headers.some((range) => inRange(range, u.row + 1, u.col + 1))) {
        throw new XlsxPatchError(`cell ${cellRef(u.row + 1, u.col + 1)} is a table header, and table column names would no longer match`);
      }
    }
    const patch = patchSheetXml(decodeXml(data, part), updates, input.formulas[sheet]);
    files[part] = encodeXml(patch.xml);
    calcChainStale ||= patch.formulaChanged;
  }

  const workbook = files[input.workbookPart];
  if (!workbook) throw new XlsxPatchError("the workbook part is missing");
  files[input.workbookPart] = encodeXml(requestFullCalcOnLoad(decodeXml(workbook, input.workbookPart)));
  if (calcChainStale) removeCalcChain(files, input.workbookPart);

  // Keep the original entry order; [Content_Types].xml stays first.
  return zipSync(files, { level: 6 });
}
