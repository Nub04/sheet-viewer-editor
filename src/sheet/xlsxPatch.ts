// Writes cell edits back into an existing .xlsx or .xlsm package. Only the
// sheet XML that holds a changed cell is rewritten, and inside it only the
// rows that hold a changed cell are parsed and regenerated. Every other part
// of the package keeps its compressed bytes.
//
// Anything the patcher does not understand throws XlsxPatchError. The caller
// then falls back to a full rewrite, so a structure we cannot patch safely
// never produces a corrupt file.
import { zipSync } from "fflate";
import { unzipSync } from "../zipGuard";
import { expandThisRow, MAX_FORMULA_CHARS, shiftFormula, storedFormula } from "./formulaText";
import { ZipFormatError, ZipPackage } from "./zipPackage";

export { formulaProblem, shiftFormula, storedFormula, MAX_FORMULA_CHARS } from "./formulaText";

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
  /** result null: the formula with an empty text result (one the save did not work out; Excel works it out on open). */
  | { kind: "formula"; formula: string; result: FormulaResult | null };

/** One cell to write. Row and column are zero-based, like the grid model. */
export interface CellUpdate {
  sheet: number;
  row: number;
  col: number;
  content: CellContent;
  /**
   * The text the grid holds for the cell. A number or boolean written into a
   * cell formatted as Text is kept as this text, and an ISO date typed into a
   * date-formatted cell becomes a date serial.
   */
  text?: string;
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
  /** The shared-string part, when the workbook has one. */
  sharedStringsPart?: string;
}

const WORKBOOK_PART = "xl/workbook.xml";
const MAX_ROWS = 1048576;
const MAX_COLUMNS = 16384;
const CALC_CHAIN_PART = "xl/calcChain.xml";
const CONTENT_TYPES_PART = "[Content_Types].xml";
/**
 * Deflate level for rewritten parts. Node's zlib at level 4 is about three
 * times faster than level 6 on sheet XML and the part is under 1% larger.
 */
const DEFLATE_LEVEL = 4;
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

function attrIn(attrs: Attr[], name: string): string | undefined {
  return attrs.find((a) => a.name === name)?.value;
}

function skipPast(xml: string, from: number, token: string): number {
  const end = xml.indexOf(token, from);
  if (end < 0) throw new XlsxPatchError("unterminated markup in XML");
  return end + token.length;
}

/** Offset of the ">" that ends the tag starting at `lt`, skipping quoted attribute values. */
function tagEnd(xml: string, lt: number): number {
  let quote = 0;
  for (let j = lt + 1; j < xml.length; j++) {
    const ch = xml.charCodeAt(j);
    if (quote) {
      if (ch === quote) quote = 0;
    } else if (ch === 34 || ch === 39) {
      quote = ch;
    } else if (ch === 62) {
      return j;
    }
  }
  throw new XlsxPatchError("unterminated tag in XML");
}

/** Offset of the end tag `</qname>` at or after `from`. */
function findEndTag(xml: string, from: number, qname: string): number {
  const token = "</" + qname;
  for (let at = xml.indexOf(token, from); at >= 0; at = xml.indexOf(token, at + 1)) {
    const next = xml.charCodeAt(at + token.length);
    if (next === 62 || next === 32 || next === 9 || next === 10 || next === 13) return at;
  }
  throw new XlsxPatchError("XML is incomplete");
}

/**
 * Build an element tree with offsets. Throws if the markup is not balanced.
 * The content of a direct child of the root named `skip` is not parsed: the
 * element gets no children, so a huge sheetData costs one search.
 */
function parseTree(xml: string, skip?: string): Tree {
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
      if (!selfClosing && skip !== undefined && name === skip && stack.length === 1) {
        const close = findEndTag(xml, end, el.qname);
        el.closeStart = close;
        el.end = tagEnd(xml, close) + 1;
        // Comments and CDATA inside the skipped element still count.
        const comment = xml.indexOf("<!--", end);
        if (comment >= 0 && comment < close) specials.push(comment);
        const cdata = xml.indexOf("<![CDATA[", end);
        if (cdata >= 0 && cdata < close) specials.push(cdata);
        i = el.end;
        continue;
      }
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

const INVALID_XML_CHAR = /[^\t\n\r\x20-\uD7FF\uE000-\uFFFD\u{10000}-\u{10FFFF}]/u;
/** Characters XML 1.0 cannot hold but Excel's _xHHHH_ escape can. */
const ESCAPABLE_CONTROL = /[\x00-\x08\x0B\x0C\x0E-\x1F￾￿]/g;

/** Escape text for an element body. Refuses characters XML 1.0 cannot store. */
function escapeText(text: string): string {
  if (INVALID_XML_CHAR.test(text)) throw new XlsxPatchError("cell text contains characters XML cannot store");
  return text.replace(/[&<>\r]/g, (ch) => (ch === "\r" ? "&#13;" : ch === "&" ? "&amp;" : ch === "<" ? "&lt;" : "&gt;"));
}

/**
 * Escape text that readers will take as string content. Excel decodes
 * "_xHHHH_" escapes in strings, so a literal underscore before one is written
 * as "_x005F_" to keep the text unchanged, and control characters (a Word
 * line break pasted into a cell, say) are written as their own escape.
 */
function escapeStringValue(text: string): string {
  const marked = text
    .replace(/_(?=[xX][0-9A-Fa-f]{4}_)/g, "_x005F_")
    .replace(ESCAPABLE_CONTROL, (ch) => `_x${ch.charCodeAt(0).toString(16).toUpperCase().padStart(4, "0")}_`);
  return escapeText(marked);
}

const LONE_SURROGATE = /[\ud800-\udbff](?![\udc00-\udfff])|(?<![\ud800-\udbff])[\udc00-\udfff]/g;

/**
 * A formula's text with Excel's escapes where the readers would decode or
 * XML cannot hold it: an underscore that starts "_xHHHH_" (either case) as
 * "_x005F_", and a control character or an unpaired surrogate (which Excel's
 * own "_xD83D_" decodes to) as "_xHHHH_". Not yet XML-escaped.
 */
export function escapeFormulaText(text: string): string {
  return text
    .replace(/_(?=[xX][0-9A-Fa-f]{4}_)/g, "_x005F_")
    .replace(ESCAPABLE_CONTROL, (ch) => `_x${ch.charCodeAt(0).toString(16).toUpperCase().padStart(4, "0")}_`)
    .replace(LONE_SURROGATE, (ch) => `_x${ch.charCodeAt(0).toString(16).toUpperCase()}_`);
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

/** Decode Excel's _xHHHH_ escapes, as SheetJS does for sheet names. */
function decodeExcelEscapes(text: string): string {
  return text.replace(/_x([0-9A-Fa-f]{4})_/gi, (_m, hex: string) => String.fromCharCode(parseInt(hex, 16)));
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

/** First index in a sorted array whose value is >= `value`. */
function lowerBound(sorted: number[], value: number): number {
  let lo = 0;
  let hi = sorted.length;
  while (lo < hi) {
    const mid = (lo + hi) >>> 1;
    if (sorted[mid] < value) lo = mid + 1;
    else hi = mid;
  }
  return lo;
}

function escapeRegExp(text: string): string {
  return text.replace(/[.*+?^${}()|[\]\\]/g, "\\$&");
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

/** Whether `bytes` contain the ASCII string `text`. */
function hasAscii(bytes: Uint8Array, text: string): boolean {
  return Buffer.from(bytes.buffer, bytes.byteOffset, bytes.byteLength).indexOf(text, 0, "latin1") !== -1;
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

/** The parts of a package being patched: read on demand, written once at the end. */
interface Parts {
  read(name: string): Uint8Array | undefined;
  set(name: string, data: Uint8Array | null): void;
  finish(): Uint8Array;
}

const unreadable = () => new XlsxPatchError("the file is not a readable zip package");

/**
 * Rethrow a zip error the fflate fallback must not handle. A package with two
 * entries of one name is read differently by each reader (SheetJS shows the
 * first, fflate keeps the last), so it is not patched at all.
 */
function checkFallback(err: unknown): void {
  if (!(err instanceof ZipFormatError)) throw err;
  if (err.message === "duplicate entry name") throw new XlsxPatchError("the package has two parts with the same name");
}

/**
 * Open a package for patching. The fast path inflates only the parts that are
 * read and copies every other entry's compressed bytes; a zip it does not
 * handle (zip64, say) goes through fflate, which inflates and deflates all.
 */
function openParts(bytes: Uint8Array): Parts {
  let zip: ZipPackage | undefined;
  try {
    zip = ZipPackage.open(bytes);
  } catch (err) {
    checkFallback(err);
  }
  if (zip) {
    const pkg = zip;
    const changed = new Map<string, Uint8Array | null>();
    return {
      read(name) {
        if (changed.has(name)) return changed.get(name) ?? undefined;
        try {
          return pkg.read(name);
        } catch (err) {
          if (err instanceof ZipFormatError) throw unreadable();
          throw err;
        }
      },
      set: (name, data) => void changed.set(name, data),
      finish: () => pkg.write(changed, DEFLATE_LEVEL),
    };
  }
  // fflate keys the parts by name on a plain object, where a part named __proto__ would
  // become the prototype and be lost, with junk written in its place, and of two parts
  // with one name only the last would be kept: such a package is not patched.
  const reserved = () => new XlsxPatchError('the package has a part named "__proto__", which its zip layout cannot keep');
  const seen = new Set<string>();
  let unzipped: Record<string, Uint8Array>;
  try {
    unzipped = unzipSync(bytes, {
      filter: (f) => {
        if (f.name === "__proto__") throw reserved();
        if (seen.has(f.name)) throw new XlsxPatchError("the package has two parts with the same name");
        seen.add(f.name);
        return true;
      },
    });
  } catch (err) {
    if (err instanceof XlsxPatchError) throw err;
    throw unreadable();
  }
  // A Map of the same arrays, so a part name taken from a relationship ("constructor",
  // "toString") finds only an entry of that name, never an Object.prototype member.
  const files = new Map(Object.entries(unzipped));
  return {
    read: (name) => files.get(name),
    set(name, data) {
      if (data === null) files.delete(name);
      else files.set(name, data);
    },
    finish: () => zipSync(Object.fromEntries(files), { level: 6 }),
  };
}

/** Inflate just the named parts, keyed by name. */
function readSome(bytes: Uint8Array, names: string[]): Map<string, Uint8Array> {
  try {
    const zip = ZipPackage.open(bytes);
    const out = new Map<string, Uint8Array>();
    for (const name of names) {
      const data = zip.read(name);
      if (data) out.set(name, data);
    }
    return out;
  } catch (err) {
    checkFallback(err);
  }
  const wanted = new Set(names);
  try {
    return new Map(Object.entries(unzipSync(bytes, { filter: (f) => wanted.has(f.name) })));
  } catch {
    throw unreadable();
  }
}

/** The relationships of a part, as their attribute lists. */
function relationshipsOf(read: (name: string) => Uint8Array | undefined, part: string): { dir: string; rels: Attr[][] } {
  const { dir, rels } = relsPartFor(part);
  const data = read(rels);
  if (!data) return { dir, rels: [] };
  const out: Attr[][] = [];
  for (const rel of parseTree(decodeXml(data, rels)).root.children) {
    if (rel.name === "Relationship") out.push(rel.attrs);
  }
  return { dir, rels: out };
}

/**
 * Read the workbook's sheet list and the XML part behind each sheet, using
 * xl/workbook.xml and its relationships. Only these two parts are inflated.
 */
export function readSheetLayout(bytes: Uint8Array): SheetLayout {
  const relsName = relsPartFor(WORKBOOK_PART).rels;
  const files = readSome(bytes, [WORKBOOK_PART, relsName]);
  const workbookXml = files.get(WORKBOOK_PART);
  if (!workbookXml || !files.has(relsName)) throw new XlsxPatchError("the package has no workbook relationships");

  const relationships = new Map<string, Attr[]>();
  for (const rel of relationshipsOf((n) => files.get(n), WORKBOOK_PART).rels) relationships.set(attrIn(rel, "Id") ?? "", rel);

  const sheetsEl = child(parseTree(decodeXml(workbookXml, WORKBOOK_PART)).root, "sheets");
  if (!sheetsEl) throw new XlsxPatchError("the workbook lists no sheets");
  const sheetNames: string[] = [];
  const sheetParts: (string | null)[] = [];
  const baseDir = relsPartFor(WORKBOOK_PART).dir;
  let sharedStringsPart: string | undefined;
  for (const rel of relationships.values()) {
    const target = attrIn(rel, "Target");
    if (target && /\/sharedStrings$/.test(attrIn(rel, "Type") ?? "") && attrIn(rel, "TargetMode") !== "External") {
      sharedStringsPart = resolveTarget(baseDir, target);
    }
  }
  for (const sheet of sheetsEl.children) {
    if (sheet.name !== "sheet") continue;
    const name = decodeExcelEscapes(decodeEntities(attrValue(sheet, "name") ?? ""));
    const rid = sheet.attrs.find((a) => a.name === "r:id" || a.name.endsWith(":id"))?.value;
    const rel = rid === undefined ? undefined : relationships.get(rid);
    const type = (rel && attrIn(rel, "Type")) ?? "";
    const mode = rel && attrIn(rel, "TargetMode");
    const target = rel && attrIn(rel, "Target");
    sheetNames.push(name);
    sheetParts.push(target && mode !== "External" && /\/worksheet$/.test(type) ? resolveTarget(baseDir, target) : null);
  }
  return { sheetNames, sheetParts, workbookPart: WORKBOOK_PART, ...(sharedStringsPart && { sharedStringsPart }) };
}

/** The given parts of a package, inflated once for the readers below; empty when the package cannot be read. */
export function readParts(bytes: Uint8Array, names: (string | null | undefined)[]): Map<string, Uint8Array> {
  try {
    return readSome(bytes, names.filter((n): n is string => !!n));
  } catch {
    return new Map();
  }
}

// ------------------------------------------------------- text SheetJS misreads

/** A carriage return written as Excel's escape or as a character reference. */
const CR_ESCAPE = /_[xX]000[dD]_|&#0*13;|&#[xX]0*[dD];/;
/** Any of Excel's _xHHHH_ escapes (the readers take either case), or a carriage return reference. */
const ANY_ESCAPE = /_[xX][0-9A-Fa-f]{4}_|&#0*13;|&#[xX]0*[dD];/;

/**
 * XML with its comments taken out and each CDATA section replaced by a
 * placeholder (U+0000, its number, U+0000), so the structure can be read
 * with regular expressions; `text()` decodes character data, the sections'
 * text as it is and the rest with its entities and _xHHHH_ escapes.
 */
function withoutCdata(xml: string): { xml: string; text: (raw: string) => string } {
  if (!xml.includes("<![CDATA[") && !xml.includes("<!--")) return { xml, text: (raw) => decodeExcelEscapes(decodeEntities(raw)) };
  const sections: string[] = [];
  const out = xml.replace(/<!\[CDATA\[([\s\S]*?)\]\]>|<!--[\s\S]*?-->/g, (m, cdata: string | undefined) => {
    if (cdata === undefined) return "";
    sections.push(cdata);
    return `\u0000${sections.length - 1}\u0000`;
  });
  return {
    xml: out,
    text: (raw) =>
      raw
        .split(/\u0000(\d+)\u0000/)
        .map((part, i) => (i % 2 ? sections[Number(part)] : decodeExcelEscapes(decodeEntities(part))))
        .join(""),
  };
}

/** The text of a shared string item or inline string: its <t> runs, without phonetic runs, decoded. */
function stringItemText(xml: string, text: (raw: string) => string): string {
  const body = xml.replace(/<(\w+:)?rPh\b[\s\S]*?<\/\1rPh>/g, "");
  let out = "";
  const T_RE = /<(\w+:)?t\b[^>]*?(?:\/>|>([\s\S]*?)<\/\1t>)/g;
  for (let m = T_RE.exec(body); m; m = T_RE.exec(body)) out += text(m[2] ?? "");
  return out;
}

/**
 * The text of each string cell SheetJS reads wrongly, as Excel reads it:
 * SheetJS turns a CR LF in cell text into LF, and decodes the _xHHHH_
 * escapes of a string value (t="str") twice, so "_x005F_x0041_" reads as
 * "A". `byText`: for shared strings with a CR, the text SheetJS read (with
 * LF) to the text with its CRs; used when `strings`, the shared strings as
 * SheetJS read them, shows that no other shared string reads the same.
 * Otherwise, and for inline strings and string values, `texts`: per sheet,
 * "row:col" (zero-based) to text, from the sheet XML, with cells and rows
 * without a reference placed after the one before. `unreadable` is set when
 * such a cell cannot be placed or a part cannot be read.
 */
export function carriageReturnTexts(
  files: Map<string, Uint8Array>,
  layout: SheetLayout,
  strings?: string[],
): { texts: Map<string, string>[]; byText: Map<string, string>; unreadable: boolean } {
  let unreadable = false;
  const texts = layout.sheetParts.map(() => new Map<string, string>());
  const byText = new Map<string, string>();
  // A string value (t="str") with any entity is read twice by SheetJS too: "&amp;amp;" as "&".
  const strEntities = (data: Uint8Array) => hasAscii(data, 't="str"') && hasAscii(data, "&");
  const has = (data: Uint8Array) => hasAscii(data, "_x") || hasAscii(data, "_X") || hasAscii(data, "&#") || strEntities(data);
  // Shared strings with a carriage return, by index: only the items around each escaped CR are read.
  const shared = new Map<number, string>();
  const sstData = layout.sharedStringsPart ? files.get(layout.sharedStringsPart) : undefined;
  try {
    if (sstData && (hasAscii(sstData, "_x000") || hasAscii(sstData, "_X000") || hasAscii(sstData, "&#"))) {
      const { xml, text } = withoutCdata(decodeXml(sstData, layout.sharedStringsPart!));
      if (CR_ESCAPE.test(xml)) {
        const SI_START = /<(?:\w+:)?si[\s>/]/g;
        const CR_ALL = new RegExp(CR_ESCAPE.source, "g");
        let index = -1;
        let itemStart = -1;
        for (let m = CR_ALL.exec(xml); m; m = CR_ALL.exec(xml)) {
          // Count items up to the one this CR is in.
          for (let st = SI_START.exec(xml); st; st = SI_START.exec(xml)) {
            if (st.index > m.index) {
              SI_START.lastIndex = st.index;
              break;
            }
            index++;
            itemStart = st.index;
          }
          if (itemStart < 0 || shared.has(index)) continue;
          const close = /<\/(?:\w+:)?si>/g;
          close.lastIndex = itemStart;
          const end = close.exec(xml);
          if (!end) continue;
          shared.set(index, stringItemText(xml.slice(itemStart, end.index).replace(/^<[^>]*>/, ""), text));
        }
      }
    }
  } catch {
    unreadable = true;
  }
  // By text, when no other shared string reads as the same text with LF only.
  let sharedInXml = shared.size > 0;
  if (sharedInXml && strings) {
    const lf = new Map<string, string>();
    for (const t of shared.values()) if (t.includes("\r")) lf.set(t.replace(/\r\n/g, "\n"), t);
    const crItems = new Set([...shared.keys()]);
    const clash = strings.some((t, i) => !crItems.has(i) && lf.has(t));
    if (!clash) {
      for (const [k, v] of lf) byText.set(k, v);
      sharedInXml = false;
    }
  }
  layout.sheetParts.forEach((part, si) => {
    const data = part ? files.get(part) : undefined;
    if (!data) return;
    const local = has(data);
    if (!sharedInXml && !local) return;
    try {
      // Without shared strings to place, a UTF-8 part with no CDATA or comments is read byte for byte (Latin-1),
      // which costs no decoding, and the text of each cell found is decoded from its bytes.
      const view = Buffer.from(data.buffer, data.byteOffset, data.byteLength);
      const latin =
        !sharedInXml && !(data[0] === 0xff && data[1] === 0xfe) && !(data[0] === 0xfe && data[1] === 0xff) && !hasAscii(data, "<![CDATA[") && !hasAscii(data, "<!--") &&
        !/encoding=["'](?!utf-8["'])/i.test(view.subarray(0, 100).toString("latin1"));
      const read = latin ? { xml: view.toString("latin1"), text: (raw: string) => withoutCdata("").text(Buffer.from(raw, "latin1").toString("utf8")) } : withoutCdata(decodeXml(data, part!));
      const { xml, text } = read;
      // Inline strings and string values hold their own text.
      if (!sharedInXml && !ANY_ESCAPE.test(xml) && !strEntities(data)) return;
      // What one cell reads as, or undefined when SheetJS reads it right.
      const cellText = (type: string | undefined, body: string): string | undefined => {
        let found: string | undefined;
        if (type === "s" && sharedInXml) {
          const v = /<(?:\w+:)?v>\s*(\d+)\s*</.exec(body);
          found = v ? shared.get(Number(v[1])) : undefined;
          if (found !== undefined && !found.includes("\r")) found = undefined;
        } else if (type === "inlineStr" && CR_ESCAPE.test(body)) {
          const is = /<(\w+:)?is\b[^>]*>([\s\S]*?)<\/\1is>/.exec(body);
          found = is ? stringItemText(is[2], text) : undefined;
          if (found !== undefined && !found.includes("\r")) found = undefined;
        } else if (type === "str" && (ANY_ESCAPE.test(body) || body.includes("&")) && !/<(?:\w+:)?f\b/.test(body)) {
          // A string value: decoded once. One with a formula shows the formula, read from the formula itself.
          const v = /<(\w+:)?v\b[^>]*>([\s\S]*?)<\/\1v>/.exec(body);
          found = v ? text(v[2]) : undefined;
        }
        return found;
      };
      const place = (ref: { row: number; col: number } | null, found: string) => {
        if (!ref) unreadable = true;
        else texts[si].set(`${ref.row - 1}:${ref.col - 1}`, found);
      };
      // Fast: without shared strings to place, every cell with a reference and no namespace prefix, only the
      // cells around an "&" or "_" are read.
      if (!sharedInXml && !/<\w+:c[\s>/]/.test(xml) && !/<c(?=[\s>/])(?![^>]*\sr=)/.test(xml)) {
        const C_AT = /<c\b([^>]*?)(?:\/>|>([\s\S]*?)<\/c>)/y;
        const MARK = /[&_]/g;
        for (let m = MARK.exec(xml); m; m = MARK.exec(xml)) {
          // The nearest cell start before it ("<c" then a space, ">" or "/"; not "<col" or "<cfRule").
          let start = xml.lastIndexOf("<c", m.index);
          while (start >= 0 && !/[\s>/]/.test(xml[start + 2])) start = xml.lastIndexOf("<c", start - 1);
          if (start < 0) continue;
          C_AT.lastIndex = start;
          const cm = C_AT.exec(xml);
          // Not inside a cell (in a formula of a row or the like): on to the next mark.
          if (!cm || start + cm[0].length <= m.index) continue;
          MARK.lastIndex = start + cm[0].length;
          const attrs = parseAttributes(cm[1]);
          const found = cellText(attrIn(attrs, "t"), cm[2] ?? "");
          if (found !== undefined) place(parseCellRef(attrIn(attrs, "r")), found);
        }
        return;
      }
      const ROW_RE = /<(\w+:)?row\b([^>]*?)(?:\/>|>([\s\S]*?)<\/\1row>)/g;
      const C_RE = /<(\w+:)?c\b([^>]*?)(?:\/>|>([\s\S]*?)<\/\1c>)/g;
      let row = 0;
      for (let rm = ROW_RE.exec(xml); rm; rm = ROW_RE.exec(xml)) {
        const rowAttr = attrIn(parseAttributes(rm[2]), "r");
        row = rowAttr === undefined ? row + 1 : /^\d+$/.test(rowAttr) ? Number(rowAttr) : -1;
        let col = 0;
        const cellsXml = rm[3] ?? "";
        C_RE.lastIndex = 0;
        for (let m = C_RE.exec(cellsXml); m; m = C_RE.exec(cellsXml)) {
          const attrs = parseAttributes(m[2]);
          const refAttr = attrIn(attrs, "r");
          const ref = refAttr === undefined ? (row > 0 ? { row, col: col + 1 } : null) : parseCellRef(refAttr);
          col = ref ? ref.col : -1;
          const found = cellText(attrIn(attrs, "t"), m[3] ?? "");
          if (found !== undefined) place(ref && row >= 1 ? ref : null, found);
        }
      }
    } catch {
      unreadable = true;
    }
  });
  return { texts, byText, unreadable };
}

// ------------------------------------------------------- shared formulas

/**
 * Formula text for every shared-formula dependent of the given sheet parts,
 * keyed "row:col" (zero-based). The text comes from the master's own <f>
 * element in the sheet XML, shifted to the dependent's cell, so it does not
 * depend on how SheetJS reads shared formulas.
 */
export function sharedFormulaTexts(files: Map<string, Uint8Array>, parts: (string | null)[]): Map<string, string>[] {
  return parts.map((part) => {
    const out = new Map<string, string>();
    const data = part === null ? undefined : files.get(part);
    if (!data) return out;
    try {
      // Most sheets have no shared formulas: look at the bytes first, so their XML is
      // never turned into a string. (UTF-8 keeps ASCII as is, so this is the same test.)
      if (!hasAscii(data, "shared")) return out;
      const xml = decodeXml(data, part!);
      const scanned = xml.includes("<!--") || xml.includes("<![CDATA[") ? sharedCellsByTree(xml) : sharedCellsByScan(xml);
      const masters = new Map<string, { row: number; col: number; text: string }>();
      // A master longer than Excel allows is not a formula Excel wrote; reading it for each
      // dependent cost its length every time. Its dependents keep the text SheetJS gave.
      for (const cell of scanned) {
        if (cell.master !== undefined && cell.master.length <= MAX_FORMULA_CHARS) masters.set(cell.si, { row: cell.row, col: cell.col, text: cell.master });
      }
      for (const dep of scanned) {
        if (dep.master !== undefined) continue;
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

/**
 * The formula cells of the given sheet parts that hold no value (no <v>, or an empty one) and no type
 * but a number: "row:col" (zero-based) to formula text. SheetJS drops such a cell when it reads (a
 * "str" one it keeps). Excel writes none, but other tools do. A shared dependent (no text of its own)
 * is left to sharedFormulaTexts.
 */
export function valuelessFormulaTexts(files: Map<string, Uint8Array>, parts: (string | null)[]): Map<string, string>[] {
  return parts.map((part) => {
    const out = new Map<string, string>();
    const data = part === null ? undefined : files.get(part);
    if (!data) return out;
    try {
      // Such a cell ends "</f></c>" or "<f .../></c>", or holds "<v></v>" or "<v/>": look at the bytes
      // first, so most sheets are never turned into a string. A namespace prefix is read in full.
      const maybe = ["f></c>", "/></c>", "<v></v>", "<v/>", ":sheetData"].some((t) => hasAscii(data, t));
      if (!maybe) return out;
      const xml = decodeXml(data, part!);
      const cells = xml.includes("<!--") || xml.includes("<![CDATA[") ? valuelessByTree(xml) : valuelessByScan(xml);
      for (const cell of cells) {
        if (cell.text.length > 0 && cell.text.length <= MAX_FORMULA_CHARS) out.set(`${cell.row - 1}:${cell.col - 1}`, cell.text);
      }
    } catch {
      out.clear();
    }
    return out;
  });
}

/** Characters the scan for formula cells with no value walked (tests count them). */
export const valuelessCounts = { chars: 0 };

const ANY_F_RE = /<((?:[\w.-]+:)?)f\b([^>]*?)(?:\/>|>([^<]*)<\/\1f\s*>)/g;

/** Whether a cell of type `t` whose value element is `v` (or none) holds no value SheetJS reads. */
/**
 * The text of an <f> element from its content `raw`: entities decoded, CDATA as it is. A
 * character reference past Unicode (which SheetJS keeps as written) stays as written.
 */
function formulaText(raw: string): string {
  const decode = (t: string) => t.replace(/&#(x[0-9a-fA-F]+|\d+);|&(?:amp|lt|gt|quot|apos);/g, (all, num: string | undefined) => {
    if (num === undefined) return decodeEntities(all);
    const code = num[0] === "x" ? parseInt(num.slice(1), 16) : parseInt(num, 10);
    return code <= 0x10ffff ? String.fromCodePoint(code) : all;
  });
  if (!raw.includes("<![CDATA[")) return decode(raw);
  let out = "";
  let at = 0;
  for (const m of raw.matchAll(/<!\[CDATA\[([\s\S]*?)\]\]>/g)) {
    out += decode(raw.slice(at, m.index)) + m[1];
    at = m.index! + m[0].length;
  }
  return out + decode(raw.slice(at));
}

function valueless(t: string | undefined, v: string | undefined): boolean {
  return (t === undefined || t === "n") && (v === undefined || v.trim() === "");
}

/**
 * The scan walks each character a few times at most: `from` is where the part not yet looked at
 * starts. A cell start is looked for forward from there, and back from an <f> only when one lies
 * between; after a cell, the scan goes on past its end; at a cell that does not close, it stops.
 */
function valuelessByScan(xml: string): { row: number; col: number; text: string }[] {
  const out: { row: number; col: number; text: string }[] = [];
  let from = 0;
  let ahead: number | undefined;
  ANY_F_RE.lastIndex = 0;
  for (let m = ANY_F_RE.exec(xml); m; m = ANY_F_RE.exec(xml)) {
    const cellOpen = "<" + m[1] + "c";
    // The <c> that holds this <f> is the nearest cell start before it, after `from`: with none
    // there, this <f> is in no cell left to look at.
    // Found once for the <f>s before it: a search goes on from where the last one stopped.
    let next = ahead;
    if (next === undefined || (next >= 0 && next < from)) {
      next = xml.indexOf(cellOpen, from);
      while (next >= 0 && !/[\s>/]/.test(xml[next + cellOpen.length])) next = xml.indexOf(cellOpen, next + 1);
      valuelessCounts.chars += (next < 0 ? xml.length : next) - from;
      ahead = next;
    }
    if (next < 0 || next > m.index) {
      from = m.index;
      continue;
    }
    let start = xml.lastIndexOf(cellOpen, m.index);
    while (start > next && !/[\s>/]/.test(xml[start + cellOpen.length])) start = xml.lastIndexOf(cellOpen, start - 1);
    valuelessCounts.chars += m.index - start;
    const openEnd = tagEnd(xml, start);
    const closeTag = "</" + m[1] + "c>";
    // A cell that ends before this <f> (closed, or an empty one): the <f> is in none.
    const close = xml[openEnd - 2] === "/" ? -2 : xml.indexOf(closeTag, openEnd);
    valuelessCounts.chars += close === -2 ? 0 : (close < 0 ? xml.length : close) - openEnd;
    if (close === -2 || (close >= 0 && close < m.index)) {
      from = m.index;
      continue;
    }
    // A cell that does not close: nothing after it is in a cell SheetJS reads either.
    if (close < 0) break;
    from = close + closeTag.length;
    ANY_F_RE.lastIndex = from;
    if (m[3] === undefined) continue;
    const attrs = parseAttributes(m[2]);
    if (attrIn(attrs, "t") === "shared" && attrIn(attrs, "ref") === undefined) continue;
    const cellAttrs = parseAttributes(xml.slice(start + cellOpen.length, openEnd));
    const body = xml.slice(m.index + m[0].length, close);
    const v = new RegExp(`<${m[1]}v\\b[^>]*?(?:/>|>([\\s\\S]*?)</${m[1]}v>)`).exec(body);
    if (!valueless(attrIn(cellAttrs, "t"), v ? (v[1] ?? "") : undefined)) continue;
    const ref = parseCellRef(attrIn(cellAttrs, "r"));
    if (ref) out.push({ ...ref, text: formulaText(m[3]) });
  }
  return out;
}

function valuelessByTree(xml: string): { row: number; col: number; text: string }[] {
  const out: { row: number; col: number; text: string }[] = [];
  const sheetData = child(parseTree(xml).root, "sheetData");
  for (const row of sheetData?.children ?? []) {
    for (const cell of row.children) {
      const f = child(cell, "f");
      if (!f || f.closeStart === undefined) continue;
      if (attrValue(f, "t") === "shared" && attrValue(f, "ref") === undefined) continue;
      const v = child(cell, "v");
      if (!valueless(attrValue(cell, "t"), v ? (v.closeStart === undefined ? "" : xml.slice(v.openEnd, v.closeStart)) : undefined)) continue;
      const ref = parseCellRef(attrValue(cell, "r"));
      if (ref) out.push({ ...ref, text: formulaText(xml.slice(f.openEnd, f.closeStart)) });
    }
  }
  return out;
}

interface SharedCell {
  row: number;
  col: number;
  si: string;
  /** The master's formula text; undefined for a dependent. */
  master?: string;
}

const SHARED_F_RE = /<((?:[\w.-]+:)?)f\b([^>]*?)(?:\/>|>([^<]*)<\/\1f\s*>)/g;

/** Shared-formula cells found by scanning the XML text, without building a tree. */
function sharedCellsByScan(xml: string): SharedCell[] {
  const out: SharedCell[] = [];
  SHARED_F_RE.lastIndex = 0;
  for (let m = SHARED_F_RE.exec(xml); m; m = SHARED_F_RE.exec(xml)) {
    if (!m[2].includes("shared")) continue;
    const attrs = parseAttributes(m[2]);
    const si = attrIn(attrs, "si");
    if (attrIn(attrs, "t") !== "shared" || si === undefined) continue;
    // The <c> that holds this <f> is the nearest cell start before it.
    const cellOpen = "<" + m[1] + "c";
    let start = xml.lastIndexOf(cellOpen, m.index);
    while (start >= 0 && !/[\s>/]/.test(xml[start + cellOpen.length])) start = xml.lastIndexOf(cellOpen, start - 1);
    if (start < 0) continue;
    const ref = parseCellRef(attrIn(parseAttributes(xml.slice(start + cellOpen.length, tagEnd(xml, start))), "r"));
    if (!ref) continue;
    const isMaster = attrIn(attrs, "ref") !== undefined;
    out.push({ ...ref, si, master: isMaster ? decodeEntities(m[3] ?? "") : undefined });
  }
  return out;
}

/** The same, from an element tree; used when comments or CDATA make a text scan unsafe. */
function sharedCellsByTree(xml: string): SharedCell[] {
  const out: SharedCell[] = [];
  const sheetData = child(parseTree(xml).root, "sheetData");
  for (const row of sheetData?.children ?? []) {
    for (const cell of row.children) {
      const f = child(cell, "f");
      const si = f && attrValue(f, "si");
      if (!f || attrValue(f, "t") !== "shared" || si === undefined) continue;
      const ref = parseCellRef(attrValue(cell, "r"));
      if (!ref) continue;
      const isMaster = attrValue(f, "ref") !== undefined;
      out.push({ ...ref, si, master: isMaster ? decodeEntities(xml.slice(f.openEnd, f.closeStart)) : undefined });
    }
  }
  return out;
}

// ------------------------------------------------------------- styles

/** What the patcher needs to know about cell styles to type an edited value. */
interface StyleInfo {
  /** Style indexes whose number format is Text (@). */
  text: Set<string>;
  /** Style indexes whose number format shows a date. */
  date: Set<string>;
  date1904: boolean;
}

const BUILTIN_DATE_FORMATS = new Set([14, 15, 16, 17, 22, 27, 28, 29, 30, 31, 34, 35, 36, 50, 51, 52, 53, 54, 57, 58]);

/** True when a number format code shows a calendar date (not just a time). */
function isDateFormatCode(code: string): boolean {
  const bare = code
    .replace(/"[^"]*"/g, "")
    .replace(/\\./g, "")
    .replace(/\[[^\]]*\]/g, "")
    .split(";")[0];
  return /[dy]/i.test(bare) && !/^general$/i.test(bare.trim());
}

function readStyles(parts: Parts, workbookPart: string, workbookXml: string): StyleInfo {
  const info: StyleInfo = { text: new Set(), date: new Set(), date1904: false };
  const workbookPr = child(parseTree(workbookXml).root, "workbookPr");
  info.date1904 = ["1", "true"].includes((workbookPr && attrValue(workbookPr, "date1904")) ?? "");
  const { dir, rels } = relationshipsOf((n) => parts.read(n), workbookPart);
  const rel = rels.find((r) => (attrIn(r, "Type") ?? "").endsWith("/styles"));
  const part = rel && resolveTarget(dir, attrIn(rel, "Target") ?? "");
  const data = part ? parts.read(part) : undefined;
  if (!data) return info;
  const root = parseTree(decodeXml(data, part!)).root;
  const codes = new Map<number, string>();
  for (const fmt of child(root, "numFmts")?.children ?? []) {
    if (fmt.name === "numFmt") codes.set(Number(attrValue(fmt, "numFmtId")), decodeEntities(attrValue(fmt, "formatCode") ?? ""));
  }
  (child(root, "cellXfs")?.children ?? [])
    .filter((xf) => xf.name === "xf")
    .forEach((xf, index) => {
      const id = Number(attrValue(xf, "numFmtId") ?? "0");
      const code = codes.get(id);
      if (id === 49 || code === "@") info.text.add(String(index));
      else if (code !== undefined ? isDateFormatCode(code) : BUILTIN_DATE_FORMATS.has(id)) info.date.add(String(index));
    });
  return info;
}

/** The date serial for an ISO date, in the workbook's date system, or null. */
function dateSerial(text: string, date1904: boolean): number | null {
  const m = /^(\d{4})-(\d{2})-(\d{2})$/.exec(text);
  if (!m) return null;
  const [y, mo, d] = [Number(m[1]), Number(m[2]), Number(m[3])];
  const ms = Date.UTC(y, mo - 1, d);
  const back = new Date(ms);
  if (back.getUTCFullYear() !== y || back.getUTCMonth() !== mo - 1 || back.getUTCDate() !== d) return null;
  // Before March 1900 the 1900 system counts a day that never was; leave those as text.
  const epoch = date1904 ? Date.UTC(1904, 0, 1) : Date.UTC(1899, 11, 30);
  if (!date1904 && ms < Date.UTC(1900, 2, 1)) return null;
  const serial = Math.round((ms - epoch) / 864e5);
  return serial >= 0 ? serial : null;
}

/** The content to write for a cell with style `s`: Text-formatted cells keep the text, date cells take a serial. */
function styledContent(content: CellContent, text: string | undefined, style: string | undefined, styles: () => StyleInfo): CellContent {
  if (style === undefined || text === undefined) return content;
  if (content.kind === "number" || content.kind === "boolean") {
    return styles().text.has(style) ? { kind: "text", value: text } : content;
  }
  if (content.kind === "text" && /^\d{4}-\d{2}-\d{2}$/.test(text)) {
    const info = styles();
    if (!info.date.has(style)) return content;
    const serial = dateSerial(text, info.date1904);
    return serial === null ? content : { kind: "number", value: serial };
  }
  return content;
}

// ------------------------------------------------------------ sheet patching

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
      if (result === null) {
        // An empty text result: a cell with no <v>, or an untyped empty one, is dropped by SheetJS
        // (and was by this reader before valuelessFormulaTexts); one typed "str" opens as its formula.
        typeAttr = ' t="str"';
        body = `<${p}f>${escapeText(escapeFormulaText(storedFormula(content.formula)))}</${p}f><${p}v></${p}v>`;
        break;
      }
      const value =
        result.type === "n"
          ? { t: "", v: finiteNumber(result.value) }
          : result.type === "b"
            ? { t: ' t="b"', v: result.value ? "1" : "0" }
            : { t: ` t="${result.type}"`, v: result.type === "str" ? escapeStringValue(result.value) : escapeText(result.value) };
      typeAttr = value.t;
      body = `<${p}f>${escapeText(escapeFormulaText(storedFormula(content.formula)))}</${p}f><${p}v>${value.v}</${p}v>`;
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

/** Where each <row> of a sheetData sits, found by a text scan; rows are in ascending order. */
interface RowSpans {
  nums: number[];
  starts: number[];
  ends: number[];
}

const ROW_NUMBER_RE = /\sr\s*=\s*(?:"(\d+)"|'(\d+)')/;

function isXmlSpace(code: number): boolean {
  return code === 32 || code === 9 || code === 10 || code === 13;
}

/**
 * Find every row of the sheetData without parsing its cells. Anything other
 * than rows and white space between the rows, rows out of order, or rows
 * without a valid number throw, as a full parse would.
 */
function scanRows(xml: string, sheetData: Elem, prefix: string): RowSpans {
  const spans: RowSpans = { nums: [], starts: [], ends: [] };
  if (sheetData.selfClosing) return spans;
  const p = prefix ? prefix + ":" : "";
  const open = `<${p}row`;
  const close = `</${p}row>`;
  const limit = sheetData.closeStart;
  const isRowStart = (at: number) => xml.startsWith(open, at) && /[\s/>]/.test(xml[at + open.length]);
  let pos = sheetData.openEnd;
  let last = 0;
  for (;;) {
    while (pos < limit && isXmlSpace(xml.charCodeAt(pos))) pos++;
    if (pos >= limit) break;
    if (!isRowStart(pos)) throw new XlsxPatchError("sheetData holds an unexpected element");
    const gt = tagEnd(xml, pos);
    const m = ROW_NUMBER_RE.exec(xml.slice(pos + open.length, gt));
    const rowNum = m ? Number(m[1] ?? m[2]) : NaN;
    if (!Number.isInteger(rowNum) || rowNum < 1 || rowNum > MAX_ROWS) throw new XlsxPatchError("a row has no valid r");
    if (rowNum <= last) throw new XlsxPatchError("rows are out of order");
    last = rowNum;
    let end: number;
    if (xml.charCodeAt(gt - 1) === 47) {
      end = gt + 1;
    } else {
      const closeAt = xml.indexOf(close, gt + 1);
      if (closeAt < 0 || closeAt >= limit) throw new XlsxPatchError("unbalanced tags in XML");
      const nested = xml.indexOf(open, gt + 1);
      if (nested >= 0 && nested < closeAt && isRowStart(nested)) throw new XlsxPatchError("unbalanced tags in XML");
      end = closeAt + close.length;
    }
    spans.nums.push(rowNum);
    spans.starts.push(pos);
    spans.ends.push(end);
    pos = end;
  }
  return spans;
}

/** Ranges covered by array and data-table formulas, found by a text scan of the sheetData. */
function scanArrayRanges(xml: string, sheetData: Elem): Range[] {
  const out: Range[] = [];
  const re = /\bt\s*=\s*(["'])(?:array|dataTable)\1/g;
  re.lastIndex = sheetData.openEnd;
  for (let m = re.exec(xml); m && m.index < sheetData.closeStart; m = re.exec(xml)) {
    const lt = xml.lastIndexOf("<", m.index);
    const gt = tagEnd(xml, lt);
    const tag = /^<(?:[\w.-]+:)?f\b/.exec(xml.slice(lt, gt));
    if (!tag) continue;
    const range = parseRange(attrIn(parseAttributes(xml.slice(lt + tag[0].length, gt)), "ref"));
    if (!range) throw new XlsxPatchError("an array formula has no valid ref");
    out.push(range);
    re.lastIndex = gt;
  }
  return out;
}

/** How many <f> elements in the sheetData carry the shared index `si`. */
function countSharedIndex(xml: string, sheetData: Elem, si: string): number {
  const re = new RegExp(`<(?:[\\w.-]+:)?f\\b[^>]*\\bsi\\s*=\\s*(["'])${escapeRegExp(si)}\\1`, "g");
  re.lastIndex = sheetData.openEnd;
  let count = 0;
  for (let m = re.exec(xml); m && m.index < sheetData.closeStart; m = re.exec(xml)) count++;
  return count;
}

/** One row taken out of the sheet and parsed on its own; offsets are relative to `text`. */
interface ParsedRow {
  text: string;
  el: Elem;
  /** Cells by one-based column. */
  cells: Map<number, Elem>;
}

function parseRow(text: string, rowNum: number, prefix: string): ParsedRow {
  const { root, specials } = parseTree(text);
  if (specials.length > 0) throw new XlsxPatchError("sheetData contains a comment or CDATA section");
  if (root.name !== "row" || root.prefix !== prefix) throw new XlsxPatchError("sheetData holds an unexpected element");
  const cells = new Map<number, Elem>();
  let lastCol = 0;
  for (const cell of root.children) {
    if (cell.name !== "c" || cell.prefix !== prefix) throw new XlsxPatchError("a row holds an unexpected element");
    const ref = parseCellRef(attrValue(cell, "r"));
    if (!ref || ref.row !== rowNum) throw new XlsxPatchError("a cell has no valid r");
    if (ref.col <= lastCol) throw new XlsxPatchError("cells are out of order");
    lastCol = ref.col;
    cells.set(ref.col, cell);
  }
  return { text, el: root, cells };
}

interface SheetPatch {
  xml: string;
  /** True when a formula was added, removed or replaced (calcChain must go). */
  formulaChanged: boolean;
}

function patchSheetXml(
  xml: string,
  updates: CellUpdate[],
  formulas: Map<string, string> | undefined,
  styles: () => StyleInfo,
  tables: SheetTable[],
): SheetPatch {
  const { root, specials } = parseTree(xml, "sheetData");
  if (root.name !== "worksheet") throw new XlsxPatchError("sheet part is not a worksheet");
  const sheetDataEls = root.children.filter((c) => c.name === "sheetData");
  if (sheetDataEls.length !== 1) throw new XlsxPatchError("sheet part has no single sheetData");
  const sheetData = sheetDataEls[0];
  const prefix = sheetData.prefix;
  if (specials.some((pos) => pos > sheetData.start && pos < sheetData.end)) {
    throw new XlsxPatchError("sheetData contains a comment or CDATA section");
  }
  const rows = scanRows(xml, sheetData, prefix);
  const parsedRows = new Map<number, ParsedRow>();
  const rowAt = (rowNum: number): ParsedRow | undefined => {
    const cached = parsedRows.get(rowNum);
    if (cached) return cached;
    const k = lowerBound(rows.nums, rowNum);
    if (rows.nums[k] !== rowNum) return undefined;
    const parsed = parseRow(xml.slice(rows.starts[k], rows.ends[k]), rowNum, prefix);
    parsedRows.set(rowNum, parsed);
    return parsed;
  };
  const columns: ColumnStyle[] = (child(root, "cols")?.children ?? [])
    .filter((c) => c.name === "col" && attrValue(c, "style") !== undefined)
    .map((c) => ({ min: Number(attrValue(c, "min")), max: Number(attrValue(c, "max")), style: attrValue(c, "style")! }));

  // Last write wins when the same cell appears twice in one batch.
  const wanted = new Map<string, { row: number; col: number; content: CellContent; text?: string }>();
  for (const u of updates) {
    const row = u.row + 1;
    const col = u.col + 1;
    if (row > MAX_ROWS || col > MAX_COLUMNS) throw new XlsxPatchError("a cell is outside the sheet grid");
    wanted.set(`${row}:${col}`, { row, col, content: u.content, text: u.text });
  }

  const arrayRanges = scanArrayRanges(xml, sheetData);
  for (const { row, col, content } of wanted.values()) {
    if (content.kind === "empty" && !rowAt(row)?.cells.has(col)) continue;
    if (arrayRanges.some((range) => inRange(range, row, col))) {
      throw new XlsxPatchError(`cell ${cellRef(row, col)} is part of an array formula`);
    }
  }

  const replace = new Map<number, Map<number, string | null>>();
  const inserts = new Map<number, Map<number, string>>();
  const setIn = <V>(map: Map<number, Map<number, V>>, row: number, col: number, value: V) => {
    if (!map.has(row)) map.set(row, new Map());
    map.get(row)!.set(col, value);
  };
  let formulaChanged = false;
  // Extent of the cells that hold content after the patch.
  let minRow = Infinity;
  let minCol = Infinity;
  let maxRow = 0;
  let maxCol = 0;

  // Shared formulas: a master that is overwritten takes its dependents with it,
  // so every dependent of that group is written out as its own formula first.
  const overwrittenMasters = new Map<string, Range>();
  for (const { row, col } of wanted.values()) {
    const cell = rowAt(row)?.cells.get(col);
    if (!cell) continue;
    // Dynamic-array and rich-value metadata describe the old value; do not guess.
    if (cell.attrs.some((a) => a.name === "cm" || a.name === "vm")) {
      throw new XlsxPatchError(`cell ${cellRef(row, col)} carries dynamic array or rich value metadata`);
    }
    const f = child(cell, "f");
    const ref = f && attrValue(f, "ref");
    if (f && attrValue(f, "t") === "shared" && ref !== undefined) {
      const si = attrValue(f, "si");
      const range = parseRange(ref);
      if (si === undefined || !range) throw new XlsxPatchError(`shared formula at ${cellRef(row, col)} has no valid range`);
      overwrittenMasters.set(si, range);
    }
  }
  for (const [si, range] of overwrittenMasters) {
    // Dependents lie inside the master's range; only those rows are parsed.
    let found = 0;
    for (let k = lowerBound(rows.nums, range.r1); k < rows.nums.length && rows.nums[k] <= range.r2; k++) {
      const rowNum = rows.nums[k];
      const parsed = rowAt(rowNum)!;
      for (const [col, cell] of parsed.cells) {
        if (col < range.c1 || col > range.c2) continue;
        const f = child(cell, "f");
        if (!f || attrValue(f, "t") !== "shared" || attrValue(f, "si") !== si) continue;
        found++;
        if (attrValue(f, "ref") !== undefined || wanted.has(`${rowNum}:${col}`)) continue;
        const text = formulas?.get(`${rowNum - 1}:${col - 1}`);
        if (text === undefined) throw new XlsxPatchError(`no formula text is known for shared formula at ${cellRef(rowNum, col)}`);
        setIn(replace, rowNum, col, expandDependent(parsed.text, cell, f, text));
      }
    }
    if (found !== countSharedIndex(xml, sheetData, si)) {
      throw new XlsxPatchError("a shared formula has cells outside its range");
    }
  }

  for (const { row, col, content: typed, text } of wanted.values()) {
    const ref = cellRef(row, col);
    const parsedRow = rowAt(row);
    const existing = parsedRow?.cells.get(col);
    const f = existing && child(existing, "f");
    const style = existing ? attrValue(existing, "s") : inheritedStyle(parsedRow?.el, col, columns);
    let content = styledContent(typed, text, style, styles);
    if (content.kind === "formula" && content.formula.includes("[@")) {
      // Excel stores [@Column] as Table[[#This Row],[Column]]; written as typed it opens as #REF!.
      const table = tables.find((t) => inRange(t.range, row, col))?.name;
      content = { ...content, formula: expandThisRow(content.formula, table) };
    }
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
      const kept = style === undefined ? [] : [{ name: "s", value: style, text: `s="${style}"` }];
      setIn(inserts, row, col, cellElement(prefix, ref, kept, content) ?? "");
    }
  }

  // Each touched row is rebuilt from its own text; new rows go before the next larger row.
  const edits: { start: number; end: number; text: string; order: number }[] = [];
  const p = prefix ? prefix + ":" : "";
  const colOf = (el: Elem) => parseCellRef(attrValue(el, "r"))?.col ?? Number.NaN;
  const newRows: { rowNum: number; text: string }[] = [];
  for (const rowNum of new Set([...replace.keys(), ...inserts.keys()])) {
    const cellReplace = replace.get(rowNum) ?? new Map<number, string | null>();
    const cellInsert = inserts.get(rowNum) ?? new Map<number, string>();
    const parsed = rowAt(rowNum);
    if (parsed) {
      const k = lowerBound(rows.nums, rowNum);
      const text = rebuildElement(parsed.text, parsed.el, colOf, cellReplace, cellInsert, true);
      edits.push({ start: rows.starts[k], end: rows.ends[k], text, order: rowNum });
    } else if (cellInsert.size > 0) {
      const body = [...cellInsert.keys()].sort((a, b) => a - b).map((k) => cellInsert.get(k));
      newRows.push({ rowNum, text: `<${p}row r="${rowNum}">${body.join("")}</${p}row>` });
    }
  }
  if (newRows.length > 0 && sheetData.selfClosing) {
    // An empty sheetData that gains rows needs a real end tag.
    const open = xml.slice(sheetData.start, sheetData.openEnd).replace(/\/>$/, ">");
    const body = newRows.sort((a, b) => a.rowNum - b.rowNum).map((r) => r.text).join("");
    edits.push({ start: sheetData.start, end: sheetData.end, text: open + body + `</${sheetData.qname}>`, order: 0 });
  } else {
    for (const { rowNum, text } of newRows) {
      const k = lowerBound(rows.nums, rowNum);
      const at = k < rows.nums.length ? rows.starts[k] : sheetData.closeStart;
      edits.push({ start: at, end: at, text, order: rowNum });
    }
  }

  // Dimension: grow the reported extent to cover content added above, left of, or beyond it.
  const dimension = root.children.find((c) => c.name === "dimension");
  const dim = dimension && parseRange(attrValue(dimension, "ref"));
  if (dimension && dim && (minRow < dim.r1 || minCol < dim.c1 || maxRow > dim.r2 || maxCol > dim.c2)) {
    const ref = `${cellRef(Math.min(dim.r1, minRow), Math.min(dim.c1, minCol))}:${cellRef(Math.max(dim.r2, maxRow), Math.max(dim.c2, maxCol))}`;
    const text = xml
      .slice(dimension.start, dimension.end)
      .replace(/(\bref\s*=\s*)("[^"]*"|'[^']*')/, (_m, lead: string) => `${lead}"${ref}"`);
    edits.push({ start: dimension.start, end: dimension.end, text, order: 0 });
  }

  if (edits.length === 0) return { xml, formulaChanged };
  // Insertions at a row's start come before that row's replacement; new rows keep their order.
  edits.sort((a, b) => a.start - b.start || (a.end === a.start ? 0 : 1) - (b.end === b.start ? 0 : 1) || a.order - b.order);
  const chunks: string[] = [];
  let pos = 0;
  for (const edit of edits) {
    chunks.push(xml.slice(pos, edit.start), edit.text);
    pos = edit.end;
  }
  chunks.push(xml.slice(pos));
  return { xml: chunks.join(""), formulaChanged };
}

// ------------------------------------------------------------- package level

interface SheetTable {
  name: string;
  range: Range;
}

interface TableGuards {
  /** Header rows: their cells must match the table's column names. */
  headers: Range[];
  /** Totals rows: Excel refuses a file whose totals row was edited behind the table's back. */
  totals: Range[];
  tables: SheetTable[];
}

function tableGuards(parts: Parts, sheetPart: string): TableGuards {
  const guards: TableGuards = { headers: [], totals: [], tables: [] };
  const { dir, rels } = relationshipsOf((n) => parts.read(n), sheetPart);
  for (const rel of rels) {
    if (!(attrIn(rel, "Type") ?? "").endsWith("/table")) continue;
    const target = resolveTarget(dir, attrIn(rel, "Target") ?? "");
    const data = parts.read(target);
    if (!data) continue;
    const table = parseTree(decodeXml(data, target)).root;
    const range = parseRange(attrValue(table, "ref"));
    if (!range) continue;
    const name = decodeEntities(attrValue(table, "displayName") ?? attrValue(table, "name") ?? "");
    if (name) guards.tables.push({ name, range });
    const headerRows = Number(attrValue(table, "headerRowCount") ?? "1");
    if (headerRows >= 1) guards.headers.push({ r1: range.r1, c1: range.c1, r2: range.r1 + headerRows - 1, c2: range.c2 });
    const totalsRows = Number(attrValue(table, "totalsRowCount") ?? "0");
    if (totalsRows >= 1) guards.totals.push({ r1: range.r2 - totalsRows + 1, c1: range.c1, r2: range.r2, c2: range.c2 });
  }
  return guards;
}

/** Make calcChain.xml, its content type and its relationship disappear. */
function removeCalcChain(parts: Parts, workbookPart: string): void {
  const rels = relsPartFor(workbookPart).rels;
  const removed = new Set<string>([CALC_CHAIN_PART]);
  const relsData = parts.read(rels);
  if (relsData) {
    const xml = decodeXml(relsData, rels);
    const root = parseTree(xml).root;
    const isChain = (el: Elem) => (attrValue(el, "Type") ?? "").endsWith("/calcChain");
    for (const el of root.children) {
      if (el.name === "Relationship" && isChain(el)) {
        removed.add(resolveTarget(relsPartFor(workbookPart).dir, attrValue(el, "Target") ?? ""));
      }
    }
    if (root.children.some((el) => el.name === "Relationship" && isChain(el))) {
      parts.set(rels, encodeXml(withoutChildren(xml, root, (el) => el.name === "Relationship" && isChain(el))));
    }
  }
  const typesData = parts.read(CONTENT_TYPES_PART);
  if (typesData) {
    const xml = decodeXml(typesData, CONTENT_TYPES_PART);
    const root = parseTree(xml).root;
    const isChainOverride = (el: Elem) => {
      const name = (attrValue(el, "PartName") ?? "").replace(/^\//, "");
      return el.name === "Override" && removed.has(name);
    };
    if (root.children.some(isChainOverride)) parts.set(CONTENT_TYPES_PART, encodeXml(withoutChildren(xml, root, isChainOverride)));
  }
  for (const part of removed) parts.set(part, null);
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
 * `bytes`, a package SheetJS wrote (its workbook part is xl/workbook.xml), with fullCalcOnLoad
 * set: Excel works out every formula again when it opens the file, as after a patch.
 */
export function withFullCalcOnLoad(bytes: Uint8Array): Uint8Array {
  const parts = openParts(bytes);
  const workbook = parts.read(WORKBOOK_PART);
  if (!workbook) throw new XlsxPatchError("the workbook part is missing");
  parts.set(WORKBOOK_PART, encodeXml(requestFullCalcOnLoad(decodeXml(workbook, WORKBOOK_PART))));
  return parts.finish();
}

/**
 * Write the updates into a copy of the package. Parts that are not touched
 * keep their compressed bytes. Throws XlsxPatchError when a change cannot be
 * made safely.
 */
export function patchXlsx(input: PatchInput): Uint8Array {
  const bySheet = new Map<number, CellUpdate[]>();
  for (const u of input.updates) {
    if (!bySheet.has(u.sheet)) bySheet.set(u.sheet, []);
    bySheet.get(u.sheet)!.push(u);
  }
  if (bySheet.size === 0) return input.bytes;

  const parts = openParts(input.bytes);
  const workbook = parts.read(input.workbookPart);
  if (!workbook) throw new XlsxPatchError("the workbook part is missing");
  const workbookXml = decodeXml(workbook, input.workbookPart);
  let styles: StyleInfo | undefined;
  const stylesOf = () => (styles ??= readStyles(parts, input.workbookPart, workbookXml));

  let calcChainStale = false;
  for (const [sheet, updates] of bySheet) {
    const part = input.sheetParts[sheet];
    if (!part) throw new XlsxPatchError(`sheet ${sheet + 1} is not a worksheet part`);
    const data = parts.read(part);
    if (!data) throw new XlsxPatchError(`sheet part ${part} is missing`);
    const guards = tableGuards(parts, part);
    for (const u of updates) {
      const row = u.row + 1;
      const col = u.col + 1;
      if (guards.headers.some((range) => inRange(range, row, col))) {
        throw new XlsxPatchError(`cell ${cellRef(row, col)} is a table header, and table column names would no longer match`);
      }
      if (u.content.kind !== "empty" && guards.totals.some((range) => inRange(range, row, col))) {
        throw new XlsxPatchError(`cell ${cellRef(row, col)} is in a table's totals row, which Excel keeps itself`);
      }
    }
    const patch = patchSheetXml(decodeXml(data, part), updates, input.formulas[sheet], stylesOf, guards.tables);
    parts.set(part, encodeXml(patch.xml));
    calcChainStale ||= patch.formulaChanged;
  }

  parts.set(input.workbookPart, encodeXml(requestFullCalcOnLoad(workbookXml)));
  if (calcChainStale) removeCalcChain(parts, input.workbookPart);
  return parts.finish();
}
