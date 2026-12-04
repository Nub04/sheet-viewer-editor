// CSV / TSV codec that keeps every field as the exact text in the file and
// remembers the encoding, BOM, line ending and trailing newline, so a file
// saved without edits is byte-for-byte unchanged.

/**
 * How a delimited file's bytes are read and written back. A file that is not
 * valid UTF-8 (or UTF-16 after its BOM) is read as Windows-1252, which maps
 * every byte to a character and back, so its bytes survive a save.
 */
export type TextEncodingName = "utf-8" | "windows-1252" | "utf-16le" | "utf-16be";

export interface DelimitedFormat {
  bom: boolean;
  eol: string;
  trailingNewline: boolean;
  encoding: TextEncodingName;
}

/** Windows-1252 bytes 0x80-0x9F as the WHATWG decoder reads them; the five unused bytes map to U+0081 etc. */
const CP1252_HIGH =
  "\u20ac\u0081\u201a\u0192\u201e\u2026\u2020\u2021\u02c6\u2030\u0160\u2039\u0152\u008d\u017d\u008f" +
  "\u0090\u2018\u2019\u201c\u201d\u2022\u2013\u2014\u02dc\u2122\u0161\u203a\u0153\u009d\u017e\u0178";
let cp1252Bytes: Map<number, number> | undefined;
const REPLACEMENT_UTF8 = new Uint8Array([0xef, 0xbf, 0xbd]);

function decodeCp1252(bytes: Uint8Array): string {
  // Latin-1 reads byte b as U+00b, which is Windows-1252 except for bytes 0x80-0x9F.
  let i = 0;
  while (i < bytes.length && (bytes[i] & 0xe0) !== 0x80) i++;
  if (i === bytes.length) return Buffer.from(bytes.buffer, bytes.byteOffset, bytes.byteLength).toString("latin1");
  // Otherwise map every byte to its UTF-16 code unit (little-endian, as on every platform VS Code runs on).
  const units = new Uint16Array(bytes.length);
  for (let k = 0; k < bytes.length; k++) {
    const b = bytes[k];
    units[k] = (b & 0xe0) === 0x80 ? CP1252_HIGH.charCodeAt(b - 0x80) : b;
  }
  return new TextDecoder("utf-16le").decode(units);
}

/** The text and how it was encoded. Strict: bytes that do not decode fall back to Windows-1252, never to U+FFFD. */
export function decodeText(bytes: Uint8Array): { text: string; bom: boolean; encoding: TextEncodingName } {
  const b0 = bytes[0];
  const b1 = bytes[1];
  if ((b0 === 0xff && b1 === 0xfe) || (b0 === 0xfe && b1 === 0xff)) {
    const encoding = b0 === 0xff ? "utf-16le" : "utf-16be";
    try {
      const text = new TextDecoder(encoding, { fatal: true, ignoreBOM: true }).decode(bytes.subarray(2));
      return { text, bom: true, encoding };
    } catch {
      return { text: decodeCp1252(bytes), bom: false, encoding: "windows-1252" };
    }
  }
  const bom = b0 === 0xef && b1 === 0xbb && bytes[2] === 0xbf;
  const body = bom ? bytes.subarray(3) : bytes;
  try {
    return { text: new TextDecoder("utf-8", { fatal: true, ignoreBOM: true }).decode(body), bom, encoding: "utf-8" };
  } catch {
    return { text: decodeCp1252(body), bom, encoding: "windows-1252" };
  }
}

/** True when `text` has a UTF-16 surrogate without its pair, which no encoding can write. */
function hasLoneSurrogate(text: string): boolean {
  if (!/[\ud800-\udfff]/.test(text)) return false;
  return /[\ud800-\udbff](?![\udc00-\udfff])|(?<![\ud800-\udbff])[\udc00-\udfff]/.test(text);
}

/** True when `text` can be written in `encoding` and read back the same. */
export function representable(text: string, encoding: TextEncodingName): boolean {
  if (encoding !== "windows-1252") return !hasLoneSurrogate(text);
  for (let i = 0; i < text.length; i++) if (cp1252Byte(text.charCodeAt(i)) < 0) return false;
  return true;
}

function cp1252Byte(code: number): number {
  if (code < 0x80 || (code >= 0xa0 && code <= 0xff)) return code;
  if (!cp1252Bytes) {
    cp1252Bytes = new Map();
    for (let i = 0; i < 32; i++) cp1252Bytes.set(CP1252_HIGH.charCodeAt(i), 0x80 + i);
  }
  return cp1252Bytes.get(code) ?? -1;
}

/** `text` in `encoding`, with its BOM if `bom`; null when some character cannot be written in it. */
export function encodeText(text: string, encoding: TextEncodingName, bom: boolean): Uint8Array | null {
  if (encoding === "utf-8") {
    const out = new TextEncoder().encode(bom ? "\ufeff" + text : text);
    // The encoder writes an unpaired surrogate as U+FFFD (EF BF BD); look closer only if that is there.
    const view = Buffer.from(out.buffer, out.byteOffset, out.byteLength);
    return view.indexOf(REPLACEMENT_UTF8) >= 0 && hasLoneSurrogate(text) ? null : out;
  }
  if (encoding === "windows-1252") {
    const pre = bom ? 3 : 0;
    const out = Buffer.alloc(pre + text.length);
    if (bom) out.set([0xef, 0xbb, 0xbf]);
    // Latin-1 writes U+00b as byte b; then the characters outside it are put right, or refused.
    out.write(text, pre, "latin1");
    const outside = /[^\x00-\x7f\xa0-\xff]/g;
    for (let m = outside.exec(text); m; m = outside.exec(text)) {
      const b = cp1252Byte(text.charCodeAt(m.index));
      if (b < 0) return null;
      out[pre + m.index] = b;
    }
    return out;
  }
  if (hasLoneSurrogate(text)) return null;
  const le = encoding === "utf-16le";
  const pre = bom ? 2 : 0;
  const out = new Uint8Array(pre + 2 * text.length);
  if (bom) out.set(le ? [0xff, 0xfe] : [0xfe, 0xff]);
  for (let i = 0, o = pre; i < text.length; i++, o += 2) {
    const c = text.charCodeAt(i);
    out[o + (le ? 0 : 1)] = c & 0xff;
    out[o + (le ? 1 : 0)] = c >> 8;
  }
  return out;
}

const QUOTE = 0x22;
const CR = 0x0d;
const LF = 0x0a;

/**
 * Read a delimited file. `utf8Backup` reads the bytes as UTF-8 (a hot-exit
 * backup, written in UTF-8 whatever the file's own encoding is).
 */
export function parseDelimited(
  bytes: Uint8Array,
  delimiter: string,
  utf8Backup = false,
): DelimitedFormat & { rows: string[][] } {
  let text: string;
  let bom: boolean;
  let encoding: TextEncodingName;
  if (utf8Backup) {
    text = new TextDecoder("utf-8", { ignoreBOM: true }).decode(bytes);
    bom = text.charCodeAt(0) === 0xfeff;
    if (bom) text = text.slice(1);
    encoding = "utf-8";
  } else {
    ({ text, bom, encoding } = decodeText(bytes));
  }
  // Line endings are counted where rows end, so a line break inside a quoted field is not one.
  let crlf = 0;
  let lf = 0;
  let cr = 0;
  let trailingNewline = false;

  // Fields are cut from the text with slice(): building them a character at a
  // time leaves chains of concatenated strings that cost several times the text.
  const rows: string[][] = [];
  const delim = delimiter.charCodeAt(0);
  let row: string[] = [];
  let i = 0;
  const n = text.length;
  while (i < n) {
    let field: string;
    if (text.charCodeAt(i) === QUOTE) {
      // A quote only opens a quoted field at the start of the field. "" inside is one quote,
      // and text after the closing quote belongs to the field too.
      field = "";
      let start = ++i;
      for (;;) {
        const q = text.indexOf('"', i);
        if (q < 0) {
          // Unterminated: the rest of the file is the field.
          field += text.slice(start);
          i = n;
          break;
        }
        if (text.charCodeAt(q + 1) === QUOTE) {
          field += text.slice(start, q + 1);
          i = start = q + 2;
          continue;
        }
        field += text.slice(start, q);
        i = q + 1;
        break;
      }
      start = i;
      while (i < n) {
        const ch = text.charCodeAt(i);
        if (ch === delim || ch === CR || ch === LF) break;
        i++;
      }
      if (i > start) field += text.slice(start, i);
    } else {
      const start = i;
      while (i < n) {
        const ch = text.charCodeAt(i);
        if (ch === delim || ch === CR || ch === LF) break;
        i++;
      }
      field = text.slice(start, i);
    }
    row.push(field);
    if (i >= n) {
      rows.push(row);
      row = [];
      break;
    }
    const ch = text.charCodeAt(i);
    if (ch === delim) {
      i++;
      // A delimiter at the very end leaves one more, empty, field.
      if (i >= n) {
        row.push("");
        rows.push(row);
        row = [];
      }
      continue;
    }
    rows.push(row);
    row = [];
    const loneCr = ch === CR && text.charCodeAt(i + 1) !== LF;
    if (loneCr) cr++;
    else if (ch === CR) crlf++;
    else lf++;
    i += ch === CR && !loneCr ? 2 : 1;
    if (i >= n) {
      // A lone CR at the very end is not a trailing newline: one more, empty, row follows.
      if (loneCr) rows.push([""]);
      else trailingNewline = true;
    }
  }
  if (rows.length === 0) rows.push([""]);
  // The most common line ending, for rows that have none of their own. A tie keeps CRLF, then LF.
  const eol = crlf === 0 && lf === 0 && cr === 0 ? "\n" : crlf >= lf && crlf >= cr ? "\r\n" : lf >= cr ? "\n" : "\r";
  return { rows, bom, eol, trailingNewline, encoding };
}

function quoteField(value: string, delimiter: string): string {
  return value.includes('"') || value.includes(delimiter) || value.includes("\n") || value.includes("\r")
    ? '"' + value.replace(/"/g, '""') + '"'
    : value;
}

/** The file's text, without its BOM. encodeText() turns it into bytes. */
export function serializeDelimited(rows: string[][], delimiter: string, format: DelimitedFormat): string {
  const body = rows.map((r) => r.map((v) => quoteField(v ?? "", delimiter)).join(delimiter)).join(format.eol);
  if (format.trailingNewline) return body + format.eol;
  // A last row holding one empty field, after a line break and with nothing after it, would read
  // as no row at all: write it as "". After a lone CR it reads as an empty row already.
  return format.eol !== "\r" && isEmptyRow(rows[rows.length - 1]) && rows.length > 1 ? body + '""' : body;
}

function isEmptyRow(row: string[] | undefined): boolean {
  return !row || row.length === 0 || (row.length === 1 && !row[0]);
}
