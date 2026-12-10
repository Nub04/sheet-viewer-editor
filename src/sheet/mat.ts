// MATLAB Level-5 MAT-file reader and writer (v6 and v7, including compressed
// elements). Real 2-D numeric, logical and char arrays are editable. Every
// other variable (cell, struct, object, sparse, complex, N-D) is kept as its
// original bytes, so it survives a save untouched.
import { inflateSync } from "zlib";
import { MAX_MAT_ELEMENT_BYTES, MAX_MAT_FILE_INFLATE_BYTES, MAX_MAT_VARIABLES, MAX_SHEET_CELLS, MAX_WORKBOOK_CELLS, MAX_WORKBOOK_ROWS, countText } from "./limits";
import { shownText } from "../shown";

// Data types (miTYPE)
const miINT8 = 1;
const miUINT8 = 2;
const miINT16 = 3;
const miUINT16 = 4;
const miINT32 = 5;
const miUINT32 = 6;
const miSINGLE = 7;
const miDOUBLE = 9;
const miINT64 = 12;
const miUINT64 = 13;
const miMATRIX = 14;
const miCOMPRESSED = 15;
const miUTF8 = 16;
const miUTF16 = 17;

// Array classes (mxCLASS)
const mxCHAR = 4;
const mxCELL = 1;
const mxSTRUCT = 2;
const mxOBJECT = 3;
const mxSPARSE = 5;

// Array flag bits (in the flags word, above the class byte)
const FLAG_LOGICAL = 0x200;
const FLAG_COMPLEX = 0x800;

const CLASS_NAMES: Record<number, string> = {
  1: "cell",
  2: "struct",
  3: "object",
  4: "char",
  5: "sparse",
  6: "double",
  7: "single",
  8: "int8",
  9: "uint8",
  10: "int16",
  11: "uint16",
  12: "int32",
  13: "uint32",
  14: "int64",
  15: "uint64",
};

/** How each class is written back: its mxCLASS, the miTYPE of its data, and bytes per element. */
const WRITE_FORMAT: Record<string, { cls: number; mi: number; size: number }> = {
  double: { cls: 6, mi: miDOUBLE, size: 8 },
  single: { cls: 7, mi: miSINGLE, size: 4 },
  int8: { cls: 8, mi: miINT8, size: 1 },
  uint8: { cls: 9, mi: miUINT8, size: 1 },
  int16: { cls: 10, mi: miINT16, size: 2 },
  uint16: { cls: 11, mi: miUINT16, size: 2 },
  int32: { cls: 12, mi: miINT32, size: 4 },
  uint32: { cls: 13, mi: miUINT32, size: 4 },
  int64: { cls: 14, mi: miINT64, size: 8 },
  uint64: { cls: 15, mi: miUINT64, size: 8 },
  logical: { cls: 9, mi: miUINT8, size: 1 },
};

/** Integer ranges MATLAB saturates to when casting. */
const INT_RANGE: Record<string, [bigint, bigint]> = {
  int8: [-128n, 127n],
  uint8: [0n, 255n],
  int16: [-32768n, 32767n],
  uint16: [0n, 65535n],
  int32: [-2147483648n, 2147483647n],
  uint32: [0n, 4294967295n],
  int64: [-9223372036854775808n, 9223372036854775807n],
  uint64: [0n, 18446744073709551615n],
  logical: [0n, 1n],
};

export interface MatVariable {
  name: string;
  className: string;
  dims: number[];
  /** Row-major grid of cell text. For char arrays, one cell per MATLAB row. */
  data: string[][];
  editable: boolean;
  note?: string;
  /** The original top-level element (tag + payload, possibly compressed). */
  raw: Uint8Array;
  /** False for elements that are not variables (e.g. subsystem data). */
  visible: boolean;
  /** The array flags word (class byte, logical, global and other bits) and the word after it, written back as read. */
  flags?: number;
  nzmax?: number;
  /**
   * Where the data of an editable variable starts, counted from the start of
   * its miMATRIX element (inflated, for a compressed one), and its miTYPE. A
   * save copies unedited elements from there, bit for bit.
   */
  dataAt?: number;
  dataType?: number;
}

/** One edited variable to write: its grid now, its grid as read, and where rows and columns as read are now. */
export interface MatEdit {
  cells: string[][];
  original: string[][];
  /** Row and column of the variable as read to their place in `cells`, or -1 once deleted. Absent: nothing moved. */
  rowTo?: Int32Array;
  colTo?: Int32Array;
}

export interface MatFile {
  header: Uint8Array;
  littleEndian: boolean;
  variables: MatVariable[];
  /**
   * Bytes after the last element read: too few to hold a tag (MATLAB writes none), or the elements
   * after the most variables read (see MAX_MAT_VARIABLES). Written back as they were.
   */
  tail: Uint8Array;
  /** How many elements the tail holds that were not read, as more than MAX_MAT_VARIABLES - 1 followed. */
  unread: number;
}

interface Tag {
  type: number;
  nbytes: number;
  dataOffset: number;
  nextOffset: number;
}

/** Read a data element tag, including the 4-byte "small element" form. */
function readTag(view: DataView, off: number, le: boolean): Tag {
  const first = view.getUint32(off, le);
  const smallBytes = (first >>> 16) & 0xffff;
  if (smallBytes !== 0) {
    return { type: first & 0xffff, nbytes: smallBytes, dataOffset: off + 4, nextOffset: off + 8 };
  }
  const nbytes = view.getUint32(off + 4, le);
  const padded = nbytes + ((8 - (nbytes % 8)) % 8);
  return { type: first, nbytes, dataOffset: off + 8, nextOffset: off + 8 + padded };
}

function elementSize(type: number): number {
  switch (type) {
    case miINT8:
    case miUINT8:
    case miUTF8:
      return 1;
    case miINT16:
    case miUINT16:
    case miUTF16:
      return 2;
    case miINT32:
    case miUINT32:
    case miSINGLE:
      return 4;
    case miDOUBLE:
    case miINT64:
    case miUINT64:
      return 8;
    default:
      return 1;
  }
}

function formatNumber(v: number): string {
  if (Number.isNaN(v)) return "NaN";
  if (Object.is(v, -0)) return "-0";
  if (v === Infinity) return "Inf";
  if (v === -Infinity) return "-Inf";
  return String(v);
}

/** Read `count` values as display strings. 64-bit integers stay exact. */
function readValues(view: DataView, off: number, count: number, type: number, le: boolean): string[] {
  const out = new Array<string>(count);
  const size = elementSize(type);
  for (let i = 0; i < count; i++) {
    const p = off + i * size;
    let v: number | bigint;
    switch (type) {
      case miINT8:
        v = view.getInt8(p);
        break;
      case miUINT8:
      case miUTF8:
        v = view.getUint8(p);
        break;
      case miINT16:
        v = view.getInt16(p, le);
        break;
      case miUINT16:
      case miUTF16:
        v = view.getUint16(p, le);
        break;
      case miINT32:
        v = view.getInt32(p, le);
        break;
      case miUINT32:
        v = view.getUint32(p, le);
        break;
      case miSINGLE:
        v = view.getFloat32(p, le);
        break;
      case miDOUBLE:
        v = view.getFloat64(p, le);
        break;
      case miINT64:
        v = view.getBigInt64(p, le);
        break;
      case miUINT64:
        v = view.getBigUint64(p, le);
        break;
      default:
        v = view.getUint8(p);
    }
    out[i] = typeof v === "bigint" ? v.toString() : formatNumber(v);
  }
  return out;
}

function readInt32s(view: DataView, off: number, count: number, le: boolean): number[] {
  const out: number[] = [];
  for (let i = 0; i < count; i++) out.push(view.getInt32(off + i * 4, le));
  return out;
}

/**
 * The cells and rows the variables read so far show, against the bounds a workbook has: each is
 * held as text, and a file of a few KB of compressed zeros can claim several variables at
 * MAX_SHEET_CELLS each (2,000,000 rows of one column kept 373 MB).
 */
interface Shown {
  cells: number;
  rows: number;
  limits: MatLimits;
}

/**
 * The longest variable name read, in bytes: MATLAB's and Octave's own limit (namelengthmax). A
 * longer name is not held: a few KB of zlib could otherwise give names of millions of
 * characters, each kept for the grid. 4,096 bytes was measured too: 250,000 compressed variables
 * of such names, in a 19 MB file, ran the host past 768 MB.
 */
const MAX_MAT_NAME_BYTES = 63;

/** The most dimensions an array may have to be read; its sizes are kept and shown in its note. */
const MAX_MAT_DIMS = 32;

/** A variable this editor does not read, and why (see parseElement): kept as it is. */
class MatRefused extends Error {}

/** An array's sizes for a note: the first few, and how many there are. */
function sizeText(dims: number[]): string {
  return dims.length <= 4 ? dims.join("×") : `${dims.slice(0, 4).join("×")}×… (${dims.length} dimensions)`;
}

/** Parse a miMATRIX payload that starts at `start`. */
function parseMatrix(view: DataView, start: number, le: boolean, raw: Uint8Array, shown: Shown): MatVariable {
  let off = start;
  const flagsTag = readTag(view, off, le);
  const flags = view.getUint32(flagsTag.dataOffset, le);
  const nzmax = flagsTag.nbytes >= 8 ? view.getUint32(flagsTag.dataOffset + 4, le) : 0;
  const cls = flags & 0xff;
  const isLogical = (flags & FLAG_LOGICAL) !== 0;
  const isComplex = (flags & FLAG_COMPLEX) !== 0;
  off = flagsTag.nextOffset;

  const dimsTag = readTag(view, off, le);
  if (dimsTag.nbytes / 4 > MAX_MAT_DIMS) throw new MatRefused(`A variable has more than ${MAX_MAT_DIMS} dimensions`);
  const dims = readInt32s(view, dimsTag.dataOffset, dimsTag.nbytes / 4, le);
  off = dimsTag.nextOffset;

  const nameTag = readTag(view, off, le);
  if (nameTag.nbytes > MAX_MAT_NAME_BYTES) throw new MatRefused(`A variable's name is longer than ${countText(MAX_MAT_NAME_BYTES)} bytes`);
  let name = "";
  for (let i = 0; i < nameTag.nbytes; i++) name += String.fromCharCode(view.getUint8(nameTag.dataOffset + i));
  off = nameTag.nextOffset;

  const className = isLogical ? "logical" : CLASS_NAMES[cls] || `class${cls}`;
  const rows = dims[0] || 0;
  const cols = dims[1] || 0;
  const v: MatVariable = { name, className, dims, data: [], editable: false, raw, visible: true, flags, nzmax };

  if (dims.some((d) => d < 0)) {
    v.note = `${className} array with a size below 0 (${sizeText(dims)}), shown read-only`;
    return v;
  }
  if (dims.length !== 2) {
    v.note = `${sizeText(dims)} ${className} array (N-D), shown read-only`;
    return v;
  }
  if (isComplex) {
    v.note = `complex ${className} array, shown read-only`;
    return v;
  }
  if (cls === mxCELL || cls === mxSTRUCT || cls === mxOBJECT || cls === mxSPARSE || !(cls in CLASS_NAMES)) {
    v.note = `${className}, not editable in the grid`;
    return v;
  }

  // One string per element (one per row of a char array, as long as the row): a matrix
  // too big for the grid stays read-only and is kept as it is.
  const { sheetCells, cells: fileCells, rows: fileRows } = shown.limits;
  if (rows * cols > sheetCells) {
    v.note = `${rows}×${cols} ${className} array, more than the ${countText(sheetCells)} cells the grid shows, shown read-only`;
    return v;
  }

  // All the variables of a file together show what all the sheets of a workbook may.
  if (shown.cells + rows * cols > fileCells || shown.rows + rows > fileRows) {
    v.note = `${rows}×${cols} ${className} array, past the ${countText(fileCells)} cells and ${countText(fileRows)} rows the grid shows for all the variables of a file, shown read-only`;
    return v;
  }

  const dataTag = readTag(view, off, le);
  v.dataAt = dataTag.dataOffset - (start - 8);
  v.dataType = dataTag.type;
  const count = rows * cols;
  if (Math.floor(dataTag.nbytes / elementSize(dataTag.type)) < count) {
    v.note = `${className} array with unexpected data length, shown read-only`;
    return v;
  }

  // MATLAB stores column-major; the grid is row-major.
  if (cls === mxCHAR) {
    if (dataTag.type === miUTF8 && dataTag.nbytes !== count) {
      v.note = "UTF-8 char array with multi-byte characters, shown read-only";
      return v;
    }
    if (dataTag.type === miUTF8) {
      // One byte per character, so a byte past ASCII is not UTF-8: what it stands for would be a guess,
      // and a save would write that guess for every row.
      const bytes = new Uint8Array(view.buffer, view.byteOffset + dataTag.dataOffset, count);
      for (let i = 0; i < count; i++) {
        if (bytes[i] >= 0x80) {
          v.note = "UTF-8 char array with bytes that are not UTF-8, shown read-only";
          return v;
        }
      }
    }
    // Each row as stored, trailing spaces and NULs included, so a save writes unedited rows back exactly.
    // Codes in the usual types are read straight from the data; a row is made from them in one go,
    // since a string grown a character at a time is kept as a chain of pieces.
    const t = dataTag.type;
    const size = t === miUINT16 || t === miUTF16 ? 2 : t === miUINT8 || t === miUTF8 ? 1 : 0;
    const values = size ? undefined : readValues(view, dataTag.dataOffset, count, t, le);
    const lines: string[][] = [];
    const codes = new Uint16Array(cols);
    for (let r = 0; r < rows; r++) {
      for (let c = 0; c < cols; c++) {
        const i = c * rows + r;
        const p = dataTag.dataOffset + i * size;
        codes[c] = size === 2 ? view.getUint16(p, le) : size === 1 ? view.getUint8(p) : Number(values![i]);
      }
      let s = "";
      for (let at = 0; at < cols; at += 8192) s += String.fromCharCode(...codes.subarray(at, at + 8192));
      lines.push([s]);
    }
    v.data = lines;
    shown.cells += count;
    shown.rows += rows;
    v.editable = true;
    v.note = "char array: each MATLAB row is one editable text cell";
    return v;
  }

  const values = readValues(view, dataTag.dataOffset, count, dataTag.type, le);

  const grid: string[][] = [];
  for (let r = 0; r < rows; r++) {
    const row: string[] = [];
    for (let c = 0; c < cols; c++) row.push(values[c * rows + r]);
    grid.push(row);
  }
  v.data = grid;
  shown.cells += count;
  shown.rows += rows;
  v.editable = true;
  return v;
}

function headerText(bytes: Uint8Array): string {
  let s = "";
  for (let i = 0; i < 116 && i < bytes.length; i++) s += String.fromCharCode(bytes[i]);
  return s;
}

function isHdf5At(bytes: Uint8Array, off: number): boolean {
  return (
    bytes.length >= off + 4 &&
    bytes[off] === 0x89 &&
    bytes[off + 1] === 0x48 && // H
    bytes[off + 2] === 0x44 && // D
    bytes[off + 3] === 0x46 // F
  );
}

/**
 * What a file's variables may take: how much a compressed element, and a file's together, may
 * unpack to, and the cells of one variable, and the cells and rows of all of them, the grid
 * shows. Tests pass smaller ones.
 */
export interface MatLimits {
  /** Most variables read (see MAX_MAT_VARIABLES). */
  variables?: number;
  elementBytes: number;
  fileBytes: number;
  sheetCells: number;
  cells: number;
  rows: number;
}
const MAT_LIMITS: MatLimits = {
  variables: MAX_MAT_VARIABLES,
  elementBytes: MAX_MAT_ELEMENT_BYTES,
  fileBytes: MAX_MAT_FILE_INFLATE_BYTES,
  sheetCells: MAX_SHEET_CELLS,
  cells: MAX_WORKBOOK_CELLS,
  rows: MAX_WORKBOOK_ROWS,
};

export function parseMat(bytes: Uint8Array, limits: MatLimits = MAT_LIMITS): MatFile {
  const text = headerText(bytes);
  if (text.startsWith("MATLAB 7.3") || isHdf5At(bytes, 0) || isHdf5At(bytes, 512)) {
    throw new Error(
      "This is a MAT v7.3 (HDF5) file, which this editor cannot read. Re-save it in MATLAB with '-v7' to use it here.",
    );
  }
  if (bytes.length < 128 || !text.startsWith("MATLAB")) {
    throw new Error(
      "This is not a Level-5 MAT-file. MATLAB v4 files are not supported; re-save it in MATLAB with '-v7'.",
    );
  }
  // The endian indicator reads "IM" when the file is little-endian.
  const littleEndian = String.fromCharCode(bytes[126], bytes[127]) === "IM";
  const header = bytes.slice(0, 128);
  const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
  const variables: MatVariable[] = [];
  const shown: Shown = { cells: 0, rows: 0, limits };
  const inflate: InflateBudget = { left: limits.fileBytes, limits };
  const most = limits.variables ?? MAX_MAT_VARIABLES;
  let off = 128, unread = 0;
  while (off + 8 <= bytes.length) {
    // One sheet is left for the note, when more elements follow than fit.
    if (variables.length === most - 1) {
      const left = elementsFrom(view, off, littleEndian, bytes.length);
      if (left > 1) {
        unread = left;
        break;
      }
    }
    let tag: Tag;
    try {
      tag = readTag(view, off, littleEndian);
    } catch {
      break;
    }
    // Compressed elements are not padded to 8 bytes.
    const end = tag.type === miCOMPRESSED ? tag.dataOffset + tag.nbytes : tag.nextOffset;
    const raw = bytes.slice(off, Math.min(end, bytes.length));
    variables.push(parseElement(tag, bytes, view, littleEndian, raw, shown, inflate));
    if (end <= off) break;
    off = end;
  }
  const tail = off < bytes.length ? bytes.slice(off) : new Uint8Array(0);
  return { header, littleEndian, variables, tail, unread };
}

/** How many elements start at `off` and after it, read as parseMat reads them (their tags only). */
function elementsFrom(view: DataView, off: number, littleEndian: boolean, length: number): number {
  let n = 0;
  while (off + 8 <= length) {
    let tag: Tag;
    try {
      tag = readTag(view, off, littleEndian);
    } catch {
      break;
    }
    n++;
    const end = tag.type === miCOMPRESSED ? tag.dataOffset + tag.nbytes : tag.nextOffset;
    if (end <= off) break;
    off = end;
  }
  return n;
}

class ElementTooLarge extends Error {
  constructor(elementBytes: number) {
    super(`A compressed element unpacks to more than ${countText(elementBytes / 1024 / 1024)} MB`);
  }
}

/** What the compressed elements of a file may still unpack to (see MAX_MAT_FILE_INFLATE_BYTES). */
interface InflateBudget {
  left: number;
  limits: MatLimits;
}

class FileInflateSpent extends Error {
  constructor(fileBytes: number) {
    super(`The compressed elements of this file unpack to more than ${countText(fileBytes / 1024 / 1024)} MB together`);
  }
}

/**
 * A compressed element's bytes, refused past MAX_MAT_ELEMENT_BYTES: a few KB of zlib can
 * unpack to gigabytes, and without a limit all of it was held at once. With `budget` (a read),
 * refused too past what the file's elements may still unpack to. A refused element is charged
 * what was unpacked before it stopped: one past 512 MB charges 512 MB, and one past what was left
 * spends the rest, so the next ones are refused without unpacking. One that fails (a damaged or
 * cut-short stream) is charged what it could have unpacked first.
 */
function inflateElement(compressed: Uint8Array, budget?: InflateBudget): Uint8Array {
  const { elementBytes, fileBytes } = budget ? budget.limits : MAT_LIMITS;
  const cap = budget ? Math.min(elementBytes, budget.left) : elementBytes;
  if (cap <= 0) throw new FileInflateSpent(fileBytes);
  let out: Uint8Array;
  try {
    out = inflateSync(compressed, { maxOutputLength: cap });
  } catch (err) {
    if ((err as { code?: unknown })?.code === "ERR_BUFFER_TOO_LARGE") {
      if (budget) budget.left -= cap;
      throw cap < elementBytes ? new FileInflateSpent(fileBytes) : new ElementTooLarge(elementBytes);
    }
    // A stream that fails (damaged, or cut short) may have unpacked as much as deflate gives, about
    // 1,032 bytes a byte, first: it is charged that, up to the cap.
    if (budget) budget.left -= Math.min(cap, compressed.length * 1032);
    throw err;
  }
  if (budget) budget.left -= out.length;
  return out;
}

function unreadable(raw: Uint8Array, why: string): MatVariable {
  return {
    name: "(unreadable)",
    className: "unknown",
    dims: [],
    data: [],
    editable: false,
    note: `${why}. It is kept unchanged when you save.`,
    raw,
    visible: true,
  };
}

function hidden(raw: Uint8Array): MatVariable {
  return { name: "", className: "", dims: [], data: [], editable: false, raw, visible: false };
}

function parseElement(tag: Tag, bytes: Uint8Array, view: DataView, le: boolean, raw: Uint8Array, shown: Shown, budget: InflateBudget): MatVariable {
  if (tag.type === miCOMPRESSED) {
    let inflated: Uint8Array;
    try {
      inflated = inflateElement(bytes.subarray(tag.dataOffset, tag.dataOffset + tag.nbytes), budget);
    } catch (err) {
      return unreadable(raw, err instanceof ElementTooLarge || err instanceof FileInflateSpent ? err.message : "A compressed element could not be decompressed");
    }
    const inner = new DataView(inflated.buffer, inflated.byteOffset, inflated.byteLength);
    let innerTag: Tag;
    try {
      innerTag = readTag(inner, 0, le);
    } catch {
      return unreadable(raw, "A compressed element is malformed");
    }
    if (innerTag.type !== miMATRIX) return hidden(raw);
    try {
      return parseMatrix(inner, innerTag.dataOffset, le, raw, shown);
    } catch (err) {
      return unreadable(raw, err instanceof MatRefused ? err.message : "A variable could not be parsed");
    }
  }
  if (tag.type === miMATRIX) {
    try {
      return parseMatrix(view, tag.dataOffset, le, raw, shown);
    } catch (err) {
      return unreadable(raw, err instanceof MatRefused ? err.message : "A variable could not be parsed");
    }
  }
  return hidden(raw);
}

// ---------------------------------------------------------------- writing

class ByteWriter {
  private chunks: number[] = [];
  constructor(private le: boolean) {}
  push(bytes: ArrayLike<number>): void {
    for (let i = 0; i < bytes.length; i++) this.chunks.push(bytes[i] & 0xff);
  }
  private scratch(n: number, write: (v: DataView) => void): void {
    const b = new Uint8Array(n);
    write(new DataView(b.buffer));
    this.push(b);
  }
  u32(v: number): void {
    this.scratch(4, (d) => d.setUint32(0, v >>> 0, this.le));
  }
  i32(v: number): void {
    this.scratch(4, (d) => d.setInt32(0, v | 0, this.le));
  }
  result(): Uint8Array {
    return new Uint8Array(this.chunks);
  }
}

function element(le: boolean, type: number, payload: Uint8Array): Uint8Array {
  // Tag, payload, zero padding to 8 bytes. Written straight into one buffer: the payload can be megabytes.
  const out = new Uint8Array(8 + payload.length + ((8 - (payload.length % 8)) % 8));
  const view = new DataView(out.buffer);
  view.setUint32(0, type, le);
  view.setUint32(4, payload.length, le);
  out.set(payload, 8);
  return out;
}

/** A decimal number as typed: optional sign, digits with an optional point, optional exponent. */
const DECIMAL = /^[+-]?(\d+\.?\d*|\.\d+)(e[+-]?\d+)?$/i;
const DIGITS = /^[+-]?\d+$/;

/**
 * Grid text as a number, or undefined when it is not one. Takes decimal and
 * exponent forms, Inf, -Inf, Infinity and NaN in any case, and true/false.
 * Empty text is 0, the fill of rows and columns added to a variable.
 */
function readNumber(text: string): number | undefined {
  const s = text.trim();
  if (DECIMAL.test(s)) return Number(s);
  if (s === "") return 0;
  switch (s.toLowerCase()) {
    case "nan":
      return NaN;
    case "inf":
    case "+inf":
    case "infinity":
    case "+infinity":
      return Infinity;
    case "-inf":
    case "-infinity":
      return -Infinity;
    case "true":
      return 1;
    case "false":
      return 0;
  }
  return undefined;
}

/**
 * Why `text` cannot be stored in a variable of `className` as typed, or
 * undefined when it can. Nothing is rounded, clamped or guessed: a decimal
 * comma, a fraction in an integer class or a value out of range is refused.
 * A double or single keeps the nearest value its precision holds.
 */
export function matValueProblem(className: string, text: string): string | undefined {
  const s = text.trim();
  if (INT_RANGE[className]) {
    const v = readInteger(className, s, text);
    return typeof v === "string" ? v : undefined;
  }
  const single = className === "single";
  const kind = single ? "single" : "double";
  const n = readNumber(s);
  if (n === undefined) return `"${text}" is not a number. Type a number such as 1.5, -2e3, Inf, -Inf or NaN (with a decimal point, not a comma).`;
  const stored = single ? Math.fround(n) : n;
  // Inf only when typed as Inf: a decimal too large for the class would turn into it.
  if (DECIMAL.test(s) && !Number.isFinite(stored)) return `"${text}" is too large for a ${kind}. Type Inf or -Inf if that is what you mean.`;
  if (stored === 0 && /[1-9]/.test(s.split(/e/i)[0])) return `"${text}" is too small for a ${kind} and would be saved as 0.`;
  return undefined;
}

/** A decimal's parts: sign, digits before and after the point, exponent. */
const DECIMAL_PARTS = /^([+-]?)(\d*)\.?(\d*)(?:e([+-]?\d+))?$/i;

/**
 * Decimal text as the whole number it is exactly, worked out from its digits rather than from a
 * double, which would round 0.99999999999999999 to 1 and 1e-400 to 0. "fraction" when the text is
 * not whole, "large" when it has more than 20 digits before the point (past every integer class).
 */
function exactWhole(s: string): bigint | "fraction" | "large" {
  const [, sign, whole, frac, e] = DECIMAL_PARTS.exec(s)!;
  let digits = (whole + frac).replace(/^0+/, "");
  if (digits === "") return 0n;
  // The exponent can have any number of digits; a huge one is out of range or a fraction either way.
  let exp = (e ? Number(e) : 0) - frac.length;
  const trimmed = digits.replace(/0+$/, "");
  exp += digits.length - trimmed.length;
  digits = trimmed;
  if (exp < 0) return "fraction";
  if (digits.length + exp > 20) return "large";
  return BigInt(sign + digits + "0".repeat(exp));
}

/**
 * Text `s` (trimmed; `text` as typed, for messages) as a value of integer or logical class
 * `className`, or why it cannot be one. Whole numbers are read exactly from their digits.
 */
function readInteger(className: string, s: string, text: string): bigint | string {
  const [min, max] = INT_RANGE[className];
  const holds = className === "logical" ? "logical holds only 0 and 1 (or false and true)" : `${className} holds whole numbers from ${min} to ${max}`;
  let v: bigint;
  if (DIGITS.test(s)) v = BigInt(s);
  else if (DECIMAL.test(s)) {
    const w = exactWhole(s);
    if (w === "fraction") return `${holds}; "${text}" is not one.`;
    if (w === "large") return `${holds}; "${text}" is outside that.`;
    v = w;
  } else {
    const n = readNumber(s);
    if (n === undefined) return `"${text}" is not a number. ${holds}.`;
    if (!Number.isInteger(n)) return `${holds}; "${text}" is not one.`;
    v = BigInt(n);
  }
  if (v < min || v > max) return `${holds}; "${text}" is outside that.`;
  return v;
}

/** Grid text as a double or single value. Throws for text matValueProblem refuses. */
function toFloat(text: string, className: string): number {
  const n = readNumber(text);
  // Most values need no more checks: only Inf, NaN, 0 and values the class turns into one of those might be refused.
  const stored = n === undefined ? NaN : className === "single" ? Math.fround(n) : n;
  if (stored !== 0 && Number.isFinite(stored)) return n!;
  const problem = matValueProblem(className, text);
  if (problem) throw new Error(problem);
  return n!;
}

/** Grid text as a value of an integer class. Throws for text matValueProblem refuses. */
function toInteger(text: string, className: string): bigint {
  const v = readInteger(className, text.trim(), text);
  if (typeof v === "string") throw new Error(v);
  return v;
}

/** INT_RANGE as numbers, for the classes of up to 32 bits. */
const SMALL_RANGE: Record<string, [number, number]> = {};
for (const [cls, [min, max]] of Object.entries(INT_RANGE)) if (!cls.endsWith("64")) SMALL_RANGE[cls] = [Number(min), Number(max)];

/**
 * Grid text as a value of an integer class of up to 32 bits. Most text is plain digits, as the grid
 * shows these values, so it is read here digit by digit; anything else goes through toInteger.
 */
function toSmallInteger(text: string, className: string): number {
  const n = text.length;
  if (n === 0) return 0;
  if (n <= 11) {
    let i = text.charCodeAt(0) === 45 ? 1 : 0; // "-"
    let v = 0;
    if (i < n) {
      for (; i < n; i++) {
        const d = text.charCodeAt(i) - 48;
        if (d < 0 || d > 9) break;
        v = v * 10 + d;
      }
      if (i === n) {
        if (text.charCodeAt(0) === 45) v = -v;
        const [min, max] = SMALL_RANGE[className];
        if (v >= min && v <= max) return v;
      }
    }
  }
  return Number(toInteger(text, className));
}

/** The variable's miMATRIX element as read, inflated when it was compressed. */
function elementBytes(le: boolean, v: MatVariable): Uint8Array {
  const view = new DataView(v.raw.buffer, v.raw.byteOffset, v.raw.byteLength);
  if (view.getUint32(0, le) !== miCOMPRESSED) return v.raw;
  return inflateElement(v.raw.subarray(8, 8 + view.getUint32(4, le)));
}

/**
 * The width of a variable's grid: its widest row. A cell typed past the last column widens only its own
 * row; the other rows' missing cells are empty, so they are written as 0, like added rows and columns.
 */
function gridWidth(cells: string[][]): number {
  let width = 0;
  for (const row of cells) if (row.length > width) width = row.length;
  return width;
}

/** Write grid text as element `i` of `view`, in miTYPE `mi` of class `className`. */
function encodeValue(view: DataView, i: number, mi: number, size: number, text: string, className: string, le: boolean): void {
  const p = i * size;
  switch (mi) {
    case miDOUBLE:
      return view.setFloat64(p, toFloat(text, className), le);
    case miSINGLE:
      return view.setFloat32(p, toFloat(text, className), le);
    case miINT8:
      return view.setInt8(p, toSmallInteger(text, className));
    case miUINT8:
      return view.setUint8(p, toSmallInteger(text, className));
    case miINT16:
      return view.setInt16(p, toSmallInteger(text, className), le);
    case miUINT16:
      return view.setUint16(p, toSmallInteger(text, className), le);
    case miINT32:
      return view.setInt32(p, toSmallInteger(text, className), le);
    case miUINT32:
      return view.setUint32(p, toSmallInteger(text, className), le);
    case miINT64:
      return view.setBigInt64(p, toInteger(text, className), le);
    case miUINT64:
      return view.setBigUint64(p, toInteger(text, className), le);
  }
}

/** The integer miTYPEs, each by the name of the class whose values it holds. */
const INT_MI: Record<number, string> = {
  [miINT8]: "int8",
  [miUINT8]: "uint8",
  [miINT16]: "int16",
  [miUINT16]: "uint16",
  [miINT32]: "int32",
  [miUINT32]: "uint32",
  [miINT64]: "int64",
  [miUINT64]: "uint64",
};

/** The value at byte `p` of `view`, in integer miTYPE `mi`. */
function readStored(view: DataView, p: number, mi: number, le: boolean): number | bigint {
  switch (mi) {
    case miINT8:
      return view.getInt8(p);
    case miUINT8:
      return view.getUint8(p);
    case miINT16:
      return view.getInt16(p, le);
    case miUINT16:
      return view.getUint16(p, le);
    case miINT32:
      return view.getInt32(p, le);
    case miUINT32:
      return view.getUint32(p, le);
    case miINT64:
      return view.getBigInt64(p, le);
    default:
      return view.getBigUint64(p, le);
  }
}

/** Write `x` at byte `p` of `view` in integer miTYPE `mi`; false, writing nothing, when that type cannot hold it. */
function writeStored(view: DataView, p: number, mi: number, x: number | bigint, le: boolean): boolean {
  if (mi === miINT64 || mi === miUINT64) {
    const b = BigInt(x);
    const [min, max] = INT_RANGE[INT_MI[mi]];
    if (b < min || b > max) return false;
    if (mi === miINT64) view.setBigInt64(p, b, le);
    else view.setBigUint64(p, b, le);
    return true;
  }
  const [min, max] = SMALL_RANGE[INT_MI[mi]];
  if (x < min || x > max) return false;
  const n = Number(x);
  switch (mi) {
    case miINT8:
      view.setInt8(p, n);
      break;
    case miUINT8:
      view.setUint8(p, n);
      break;
    case miINT16:
      view.setInt16(p, n, le);
      break;
    case miUINT16:
      view.setUint16(p, n, le);
      break;
    case miINT32:
      view.setInt32(p, n, le);
      break;
    default:
      view.setUint32(p, n, le);
  }
  return true;
}

/**
 * The data of an edited numeric or logical variable. An element whose text
 * is the text it was read with is copied from the file bit for bit, so -0,
 * NaN payloads and signalling NaNs stay as they were, also after rows and
 * columns moved. Only typed and new elements are encoded from their text.
 * Data MATLAB stored in a smaller type (a double as miUINT8) is written in
 * the class's own type: an integer or logical class's unedited elements by
 * their value as stored, the rest from the text, which holds those values
 * exactly. A stored value the class's own type cannot hold is refused.
 */
function numericData(le: boolean, v: MatVariable, edit: MatEdit, fmt: { mi: number; size: number }): Uint8Array {
  const { cells, original } = edit;
  const rows = cells.length;
  const cols = gridWidth(cells);
  const data = new Uint8Array(rows * cols * fmt.size);
  const view = new DataView(data.buffer);
  const rows0 = original.length;
  const cols0 = rows0 > 0 ? original[0].length : 0;
  // Bits are copied only from data in the class's own type.
  const el = v.dataType === fmt.mi && v.dataAt !== undefined ? elementBytes(le, v) : undefined;
  const from = el ? el.subarray(v.dataAt!, v.dataAt! + rows0 * cols0 * fmt.size) : undefined;
  // An integer or logical class stored in another integer type: unedited elements are carried by value,
  // so one its class would not take typed (a logical's 2) is kept, as it is when stored in its own type.
  const srcMi = v.dataType!;
  const stored = !el && v.dataAt !== undefined && INT_RANGE[v.className] && INT_MI[srcMi] && INT_MI[fmt.mi] ? elementBytes(le, v) : undefined;
  const src = stored ? new DataView(stored.buffer, stored.byteOffset + v.dataAt!) : undefined;
  const moved = !!edit.rowTo || !!edit.colTo;
  if (from && !moved && rows === rows0 && cols === cols0) {
    // Same place for every element: copy the data, then encode the cells whose text changed.
    data.set(from);
    for (let c = 0; c < cols; c++) {
      for (let r = 0; r < rows; r++) {
        const text = cells[r][c];
        if (text !== original[r][c]) encodeValue(view, c * rows + r, fmt.mi, fmt.size, String(text ?? ""), v.className, le);
      }
    }
    return data;
  }
  const srcSize = elementSize(srcMi);
  const carry = (i: number, i0: number, r: number, c: number) => {
    const x = readStored(src!, i0 * srcSize, srcMi, le);
    if (!writeStored(view, i * fmt.size, fmt.mi, x, le)) {
      // The name is the file's own bytes, shown cleaned (see shown.ts): VS Code shows this message.
      const name = shownText(v.name, 80);
      throw new Error(`${name}(${r + 1},${c + 1}) holds ${x} in the file, which ${v.className} data written as ${INT_MI[fmt.mi]} cannot hold, so ${name} was not saved.`);
    }
  };
  if (src && !moved && rows === rows0 && cols === cols0) {
    // Same place for every element: carry each value whose text is unchanged, encode the others.
    for (let r = 0; r < rows; r++) {
      const now = cells[r];
      const was = original[r];
      for (let c = 0; c < cols; c++) {
        const i = c * rows + r;
        if (now[c] === was[c]) carry(i, i, r, c);
        else encodeValue(view, i, fmt.mi, fmt.size, String(now[c] ?? ""), v.className, le);
      }
    }
    return data;
  }
  // Each element as read that is still in the grid with the same text is copied to its new place.
  const copied = new Uint8Array(rows * cols);
  if (from || src) {
    for (let c0 = 0; c0 < cols0; c0++) {
      const c = edit.colTo ? edit.colTo[c0] : c0;
      if (c < 0 || c >= cols) continue;
      for (let r0 = 0; r0 < rows0; r0++) {
        const r = edit.rowTo ? edit.rowTo[r0] : r0;
        if (r < 0 || r >= rows || cells[r][c] !== original[r0][c0]) continue;
        const i = c * rows + r;
        if (from) {
          const i0 = (c0 * rows0 + r0) * fmt.size;
          data.set(from.subarray(i0, i0 + fmt.size), i * fmt.size);
        } else carry(i, c0 * rows0 + r0, r, c);
        copied[i] = 1;
      }
    }
  }
  for (let c = 0; c < cols; c++) {
    for (let r = 0; r < rows; r++) {
      const i = c * rows + r;
      if (!copied[i]) encodeValue(view, i, fmt.mi, fmt.size, String(cells[r]?.[c] ?? ""), v.className, le);
    }
  }
  return data;
}

/** Serialise one edited variable as an uncompressed miMATRIX element. */
function writeMatrix(le: boolean, v: MatVariable, edit: MatEdit): Uint8Array {
  let rows: number;
  let cols: number;
  let cls: number;
  let dataType: number;
  let data: Uint8Array;

  if (v.className === "char") {
    // Rows hold their text as read, so unedited rows are written back exactly. The array never gets
    // narrower than it was; rows shorter than the widest are padded with spaces, as MATLAB pads them.
    const lines = edit.cells.map((r) => String(r[0] ?? ""));
    rows = lines.length;
    cols = lines.reduce((m, s) => Math.max(m, s.length), v.dims[1] ?? 0);
    cls = mxCHAR;
    // Text read as single bytes stays single bytes while every character fits in 7 bits.
    const narrow = (v.dataType === miUTF8 || v.dataType === miUINT8) && lines.every((s) => !/[^\x00-\x7f]/.test(s));
    dataType = narrow ? v.dataType! : miUINT16;
    const size = narrow ? 1 : 2;
    data = new Uint8Array(rows * cols * size);
    const view = new DataView(data.buffer);
    let i = 0;
    for (let c = 0; c < cols; c++) {
      for (let r = 0; r < rows; r++) {
        const s = lines[r];
        const code = c < s.length ? s.charCodeAt(c) : 32;
        if (narrow) view.setUint8(i, code);
        else view.setUint16(i * 2, code, le);
        i++;
      }
    }
  } else {
    const fmt = WRITE_FORMAT[v.className] ?? WRITE_FORMAT.double;
    rows = edit.cells.length;
    cols = gridWidth(edit.cells);
    cls = fmt.cls;
    dataType = fmt.mi;
    data = numericData(le, v, edit, fmt);
  }

  // The class never changes, so the flags word read from the file is written back whole: global and
  // the other bits stay. A variable without one (not read from a file) gets the class and logical bit.
  const flags = new ByteWriter(le);
  flags.u32(v.flags ?? ((v.className === "logical" ? FLAG_LOGICAL : 0) | cls));
  flags.u32(v.nzmax ?? 0);
  const dims = new ByteWriter(le);
  dims.i32(rows);
  dims.i32(cols);
  const name = new Uint8Array(v.name.length);
  for (let i = 0; i < v.name.length; i++) name[i] = v.name.charCodeAt(i) & 0xff;

  const parts = [
    element(le, miUINT32, flags.result()),
    element(le, miINT32, dims.result()),
    element(le, miINT8, name),
    element(le, dataType, data),
  ];
  return element(le, miMATRIX, concat(parts));
}

function concat(parts: Uint8Array[]): Uint8Array {
  const out = new Uint8Array(parts.reduce((n, p) => n + p.length, 0));
  let off = 0;
  for (const p of parts) {
    out.set(p, off);
    off += p.length;
  }
  return out;
}

/** Write the file back. Only variables in `edited` are re-encoded; the rest keep their original bytes. */
export function writeMat(file: MatFile, edited: Map<MatVariable, MatEdit>): Uint8Array {
  const parts = [file.header];
  for (const v of file.variables) {
    const edit = v.editable ? edited.get(v) : undefined;
    parts.push(edit ? writeMatrix(file.littleEndian, v, edit) : v.raw);
  }
  parts.push(file.tail);
  return concat(parts);
}
