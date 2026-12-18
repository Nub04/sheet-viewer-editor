// CSV / TSV codec that keeps every field as the exact text in the file and
// remembers the encoding, BOM, line ending and trailing newline, so a file
// saved without edits is byte-for-byte unchanged.

/**
 * How a delimited file's bytes are read and written back. A file that is not
 * valid UTF-8 (or UTF-16 after its BOM) is read as Windows-1252, which maps
 * every byte to a character and back, so its bytes survive a save; unless it
 * is mostly UTF-8, see `strayBytes`.
 */
export type TextEncodingName = "utf-8" | "windows-1252" | "utf-16le" | "utf-16be";

export interface DelimitedFormat {
  bom: boolean;
  eol: string;
  trailingNewline: boolean;
  encoding: TextEncodingName;
  /**
   * A UTF-8 file with some bytes that are not UTF-8. Each such byte b is read
   * as the unpaired surrogate U+DC00 + b and written back as b, so the rest
   * is not misread as Windows-1252, and a save keeps the byte.
   */
  strayBytes?: boolean;
  /**
   * A file read as Windows-1252 that also holds valid UTF-8 characters, so
   * which encoding it is in is not clear. A character Windows-1252 cannot
   * store is then written in UTF-8, as such a file already holds some, and
   * every other character as its Windows-1252 byte: the bytes of text that
   * was not edited stay as they were, never converted.
   */
  mixedUtf8?: boolean;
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

/** Length of the valid UTF-8 sequence at `i` (a byte 0x80 or above), or 0 when none starts there. */
function utf8Length(bytes: Uint8Array, i: number): number {
  const b = bytes[i];
  // Past the end, bytes[k] is undefined and fails every test below.
  const b1 = bytes[i + 1];
  if (b < 0xc2 || b > 0xf4 || (b1 & 0xc0) !== 0x80) return 0;
  if (b < 0xe0) return 2;
  if ((bytes[i + 2] & 0xc0) !== 0x80) return 0;
  // E0 needs A0-BF next (no overlong forms), ED 80-9F (no surrogates).
  if (b < 0xf0) return (b === 0xe0 && b1 < 0xa0) || (b === 0xed && b1 > 0x9f) ? 0 : 3;
  // F0 needs 90-BF next (no overlong forms), F4 80-8F (nothing past U+10FFFF).
  if ((bytes[i + 3] & 0xc0) !== 0x80 || (b === 0xf0 && b1 < 0x90) || (b === 0xf4 && b1 > 0x8f)) return 0;
  return 4;
}

/**
 * Bytes that failed to decode as UTF-8, read as UTF-8 with each byte that
 * does not fit read as U+DC00 + byte; or text null when they look more like
 * another encoding: fewer valid multi-byte characters than stray bytes.
 * `utf8Chars`: the bytes hold at least one valid multi-byte UTF-8 character.
 */
function decodeStrayUtf8(bytes: Uint8Array): { text: string | null; utf8Chars: boolean; counts: Utf8Counts } {
  const { stray, utf8Chars, counts } = utf8Verdict(bytes);
  if (!stray) return { text: null, utf8Chars, counts };
  return { text: decodeStrayBytes(bytes), utf8Chars, counts };
}

/** Bytes read as UTF-8, each byte that does not fit as U+DC00 + byte. */
function decodeStrayBytes(bytes: Uint8Array): string {
  const decoder = new TextDecoder("utf-8", { ignoreBOM: true });
  const parts: string[] = [];
  let from = 0;
  for (let i = 0; i < bytes.length; ) {
    if (bytes[i] < 0x80) {
      i++;
      continue;
    }
    const len = utf8Length(bytes, i);
    if (len) {
      i += len;
      continue;
    }
    if (i > from) parts.push(decoder.decode(bytes.subarray(from, i)));
    parts.push(String.fromCharCode(0xdc00 + bytes[i]));
    from = ++i;
  }
  if (bytes.length > from) parts.push(decoder.decode(bytes.subarray(from)));
  return parts.join("");
}

/**
 * For bytes that are not valid UTF-8: `stray`, whether to read them as UTF-8
 * with stray bytes (at least as many valid multi-byte characters as bytes
 * that do not fit), and `utf8Chars`, whether a valid multi-byte character
 * came before the scan stopped. It stops once the bytes are plainly another
 * encoding, so a Windows-1252 file is not read to its end: `utf8Chars` is
 * then false even if a UTF-8 character comes later (see cp1252HoldsUtf8()).
 */
function utf8Verdict(bytes: Uint8Array): { stray: boolean; utf8Chars: boolean; counts: Utf8Counts } {
  const counts = utf8Counts(bytes, true);
  const { good, stray, stoppedAt } = counts;
  return { stray: stoppedAt < 0 && good > 0 && good >= stray, utf8Chars: good > 0, counts };
}

/**
 * What decides how bytes that are not valid UTF-8 are read (see utf8Verdict()):
 * the valid multi-byte characters and the stray bytes; `peak`, the most
 * stray - 4 * good came to at any point; `stoppedAt`, with `stop`, the offset
 * of the stray byte at which it passed 64, the point the verdict stops, or -1.
 */
export interface Utf8Counts {
  good: number;
  stray: number;
  peak: number;
  stoppedAt: number;
}

function utf8Counts(bytes: Uint8Array, stop: boolean): Utf8Counts {
  let good = 0;
  let stray = 0;
  let peak = 0;
  for (let i = 0; i < bytes.length; ) {
    if (bytes[i] < 0x80) {
      i++;
      continue;
    }
    const len = utf8Length(bytes, i);
    if (len) good++;
    else if (++stray - 4 * good > peak) {
      peak = stray - 4 * good;
      // Far more stray bytes than characters so far: another encoding, without counting on.
      if (stop && peak > 64) return { good, stray, peak, stoppedAt: i };
    }
    i += len || 1;
  }
  return { good, stray, peak, stoppedAt: -1 };
}

/**
 * True when decodeText() reads `bytes` as Windows-1252 with BOM `bom`,
 * without building the text: then the text is what the bytes were written
 * from, since Windows-1252 maps each byte to one character and back.
 */
export function readsAsCp1252(bytes: Uint8Array, bom: boolean): boolean {
  const b0 = bytes[0];
  const b1 = bytes[1];
  // A UTF-16 BOM: decodeText tries UTF-16 first.
  if ((b0 === 0xff && b1 === 0xfe) || (b0 === 0xfe && b1 === 0xff)) return false;
  const hasBom = b0 === 0xef && b1 === 0xbb && bytes[2] === 0xbf;
  if (hasBom !== bom) return false;
  const body = hasBom ? bytes.subarray(3) : bytes;
  try {
    // Fails at the first byte that is not UTF-8, which in such a file is mostly near the start.
    new TextDecoder("utf-8", { fatal: true, ignoreBOM: true }).decode(body);
    return false;
  } catch {
    return !utf8Verdict(body).stray;
  }
}

/**
 * The text and how it was encoded. Strict: bytes that do not decode fall back
 * to Windows-1252, or for a file that is mostly UTF-8 are kept as stray
 * bytes, never read as U+FFFD.
 */
export function decodeText(bytes: Uint8Array): {
  text: string;
  bom: boolean;
  encoding: TextEncodingName;
  strayBytes?: boolean;
  mixedUtf8?: boolean;
  /** For bytes that are not valid UTF-8: what the guess was made from. */
  counts?: Utf8Counts;
} {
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
    const { text, utf8Chars, counts } = decodeStrayUtf8(body);
    if (text !== null) return { text, bom, encoding: "utf-8", strayBytes: true, counts };
    return { text: decodeCp1252(body), bom, encoding: "windows-1252", ...(utf8Chars && { mixedUtf8: true }), counts };
  }
}

const LONE_SURROGATE = /[\ud800-\udbff](?![\udc00-\udfff])|(?<![\ud800-\udbff])[\udc00-\udfff]/g;

/**
 * True when `text` has a UTF-16 surrogate without its pair, which no encoding
 * can write; with `strayBytes`, one that is not U+DC80-U+DCFF (a stray byte).
 */
function hasLoneSurrogate(text: string, strayBytes = false): boolean {
  if (!/[\ud800-\udfff]/.test(text)) return false;
  LONE_SURROGATE.lastIndex = 0;
  for (let m = LONE_SURROGATE.exec(text); m; m = LONE_SURROGATE.exec(text)) {
    const c = text.charCodeAt(m.index);
    if (!strayBytes || c < 0xdc80 || c > 0xdcff) return true;
  }
  return false;
}

/** True when `text` can be written in `encoding` and read back the same. */
export function representable(text: string, encoding: TextEncodingName, strayBytes = false): boolean {
  if (encoding !== "windows-1252") return !hasLoneSurrogate(text, strayBytes && encoding === "utf-8");
  for (let i = 0; i < text.length; i++) if (cp1252Byte(text.charCodeAt(i)) < 0) return false;
  return true;
}

/** How many stray bytes (unpaired U+DC80-U+DCFF) `text` holds. */
export function countStrayBytes(text: string): number {
  let n = 0;
  LONE_SURROGATE.lastIndex = 0;
  for (let m = LONE_SURROGATE.exec(text); m; m = LONE_SURROGATE.exec(text)) if (text.charCodeAt(m.index) >= 0xdc80) n++;
  return n;
}

/**
 * `text` in UTF-8, with each U+DC80-U+DCFF that has no pair written as the
 * byte it stands for; null when it has another unpaired surrogate.
 */
function encodeStrayUtf8(text: string): Uint8Array | null {
  const encoder = new TextEncoder();
  const parts: Uint8Array[] = [];
  let from = 0;
  LONE_SURROGATE.lastIndex = 0;
  for (let m = LONE_SURROGATE.exec(text); m; m = LONE_SURROGATE.exec(text)) {
    const c = text.charCodeAt(m.index);
    if (c < 0xdc80 || c > 0xdcff) return null;
    if (m.index > from) parts.push(encoder.encode(text.slice(from, m.index)));
    parts.push(new Uint8Array([c - 0xdc00]));
    from = m.index + 1;
  }
  if (from === 0) return encoder.encode(text);
  if (text.length > from) parts.push(encoder.encode(text.slice(from)));
  return Buffer.concat(parts);
}

function cp1252Byte(code: number): number {
  if (code < 0x80 || (code >= 0xa0 && code <= 0xff)) return code;
  if (!cp1252Bytes) {
    cp1252Bytes = new Map();
    for (let i = 0; i < 32; i++) cp1252Bytes.set(CP1252_HIGH.charCodeAt(i), 0x80 + i);
  }
  return cp1252Bytes.get(code) ?? -1;
}

/**
 * `text` in `encoding`, with its BOM if `bom`; null when some character
 * cannot be written in it. `strayBytes` and `mixedUtf8`: see DelimitedFormat.
 */
export function encodeText(
  text: string,
  encoding: TextEncodingName,
  bom: boolean,
  strayBytes = false,
  mixedUtf8 = false,
): Uint8Array | null {
  if (encoding === "utf-8") {
    if (strayBytes) return encodeStrayUtf8(bom ? "\ufeff" + text : text);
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
      if (b < 0) return mixedUtf8 ? encodeCp1252OrUtf8(text, bom) : null;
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

/** `text` in Windows-1252, each character it cannot store as `?`. */
function cp1252Lossy(text: string): Buffer {
  const out = Buffer.allocUnsafe(text.length);
  out.write(text, 0, "latin1");
  const outside = /[^\x00-\x7f\xa0-\xff]/g;
  for (let m = outside.exec(text); m; m = outside.exec(text)) {
    const b = cp1252Byte(text.charCodeAt(m.index));
    out[m.index] = b < 0 ? 0x3f : b;
  }
  return out;
}

/**
 * True when the Windows-1252 bytes of `text` hold a valid multi-byte UTF-8
 * character: the file mixes the two (see DelimitedFormat.mixedUtf8), though
 * the open, which stops early, may not have seen it.
 */
export function cp1252HoldsUtf8(text: string): boolean {
  // A lead byte (C2-F4, read as Â-ô) then a continuation byte (80-BF: U+00A0-U+00BF or a Windows-1252 extra); then look closer.
  const pair = new RegExp(`[\u00c2-\u00f4][\u00a0-\u00bf${CP1252_HIGH}]`, "g");
  for (let m = pair.exec(text); m; m = pair.exec(text)) {
    if (utf8Length(cp1252Lossy(text.slice(m.index, m.index + 4)), 0)) return true;
    pair.lastIndex = m.index + 1;
  }
  return false;
}

/**
 * `text` with each character Windows-1252 can store as its byte, and each
 * other character in UTF-8 (see DelimitedFormat.mixedUtf8); null when it has
 * an unpaired surrogate. The runs between such characters are written as a
 * whole, not character by character.
 */
function encodeCp1252OrUtf8(text: string, bom: boolean): Uint8Array | null {
  if (hasLoneSurrogate(text)) return null;
  // Latin-1 first, then one pass puts right the Windows-1252 extras and cuts out the characters it has no byte for.
  const latin = Buffer.allocUnsafe(text.length);
  latin.write(text, 0, "latin1");
  const parts: Uint8Array[] = bom ? [new Uint8Array([0xef, 0xbb, 0xbf])] : [];
  const encoder = new TextEncoder();
  let from = 0;
  for (let i = 0; i < text.length; i++) {
    const c = text.charCodeAt(i);
    if (c < 0x80 || (c >= 0xa0 && c <= 0xff)) continue;
    const b = cp1252Byte(c);
    if (b >= 0) {
      latin[i] = b;
      continue;
    }
    // A surrogate pair (no lone one is left) is one character.
    const end = c >= 0xd800 && c <= 0xdbff ? i + 2 : i + 1;
    if (i > from) parts.push(latin.subarray(from, i));
    parts.push(encoder.encode(text.slice(i, end)));
    from = end;
    i = end - 1;
  }
  if (from < text.length) parts.push(latin.subarray(from));
  return Buffer.concat(parts);
}

const QUOTE = 0x22;
const CR = 0x0d;
const LF = 0x0a;

/**
 * Where each row of a delimited file sits in its text, so a save writes the
 * rows that were not edited exactly as they were: their quotes, line endings
 * and all. Offsets into the text the parse already made, not copies of it.
 *
 * What it costs: the decoded text stays alive as long as the document is
 * open, plus 16 bytes per row (two offsets and one slot in `rows`). When
 * fields are 13 or more characters, V8 cuts them as slices that keep the
 * text alive anyway, so only the 16 bytes per row are extra. Shorter fields
 * are copies, so the text is one more copy of the file: 50,000 rows of short
 * fields (5.2 MB) keep 29.2 MB instead of 23.2 MB.
 */
export interface DelimitedSource {
  text: string;
  delimiter: string;
  /**
   * The row arrays the parse made, in file order. Edits change a row array
   * in place, and row inserts and deletes move whole arrays, so an array
   * still names the source row it came from.
   */
  rows: string[][];
  /**
   * bounds[2k] is where row k starts, bounds[2k+1] where its fields end and
   * its line ending starts; bounds[2 * rows.length] is the text's length.
   */
  bounds: Uint32Array;
  /**
   * Set when `text` was decoded from the file's own bytes (not a backup), so
   * written back in the same encoding it gives those bytes again.
   */
  exact?: boolean;
  /** For a file that is not valid UTF-8, read from its own bytes: how its encoding was guessed. */
  counts?: Utf8Counts;
}

/** What serializeDelimited() wrote afresh, for rereadsSame(). */
export interface SourceChanges {
  /** Rows written afresh: their index, the source row they came from (or -1), and their text without line ending. */
  fresh: { r: number; o: number; line: string }[];
  /** Source rows the text no longer has. */
  dropped: number[];
  /** False when kept rows changed order, or the text was not written from the source. */
  inOrder: boolean;
}

/**
 * Read a delimited file. `backup` reads the bytes of a hot-exit backup, which
 * holds the text in UTF-8, or in UTF-16LE code units when it has an unpaired
 * surrogate, whatever the file's own encoding is.
 */
export function parseDelimited(
  bytes: Uint8Array,
  delimiter: string,
  backup?: "utf-8" | "utf-16le",
): DelimitedFormat & { rows: string[][]; source: DelimitedSource } {
  let text: string;
  let bom: boolean;
  let encoding: TextEncodingName;
  let strayBytes: boolean | undefined;
  let mixedUtf8: boolean | undefined;
  let counts: Utf8Counts | undefined;
  if (backup) {
    // Node's UTF-16LE decoder keeps unpaired surrogates; TextDecoder would make them U+FFFD.
    text =
      backup === "utf-16le"
        ? Buffer.from(bytes.buffer, bytes.byteOffset, bytes.byteLength).toString("utf16le")
        : new TextDecoder("utf-8", { ignoreBOM: true }).decode(bytes);
    bom = text.charCodeAt(0) === 0xfeff;
    if (bom) text = text.slice(1);
    encoding = "utf-8";
  } else {
    ({ text, bom, encoding, strayBytes, mixedUtf8, counts } = decodeText(bytes));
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
  let bounds = new Uint32Array(1024);
  let nb = 0;
  const mark = (start: number, end: number) => {
    if (nb + 3 > bounds.length) {
      const grown = new Uint32Array(bounds.length * 2);
      grown.set(bounds);
      bounds = grown;
    }
    bounds[nb++] = start;
    bounds[nb++] = end;
  };
  let rowStart = 0;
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
      mark(rowStart, n);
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
        mark(rowStart, n);
        row = [];
      }
      continue;
    }
    rows.push(row);
    mark(rowStart, i);
    row = [];
    const loneCr = ch === CR && text.charCodeAt(i + 1) !== LF;
    if (loneCr) cr++;
    else if (ch === CR) crlf++;
    else lf++;
    i += ch === CR && !loneCr ? 2 : 1;
    rowStart = i;
    if (i >= n) {
      // A lone CR at the very end is not a trailing newline: one more, empty, row follows.
      if (loneCr) {
        rows.push([""]);
        mark(n, n);
      } else trailingNewline = true;
    }
  }
  if (rows.length === 0) {
    rows.push([""]);
    mark(0, 0);
  }
  bounds[nb++] = n;
  // The most common line ending, for rows that have none of their own. A tie keeps CRLF, then LF.
  const eol = crlf === 0 && lf === 0 && cr === 0 ? "\n" : crlf >= lf && crlf >= cr ? "\r\n" : lf >= cr ? "\n" : "\r";
  const source: DelimitedSource = { text, delimiter, rows: rows.slice(), bounds: bounds.slice(0, nb), ...(!backup && { exact: true }), ...(counts && { counts }) };
  return { rows, bom, eol, trailingNewline, encoding, ...(strayBytes && { strayBytes }), ...(mixedUtf8 && { mixedUtf8 }), source };
}

function quoteField(value: string, delimiter: string): string {
  // One look at each character: four includes() calls cost more on the short values most cells hold.
  const delim = delimiter.charCodeAt(0);
  for (let i = 0; i < value.length; i++) {
    const ch = value.charCodeAt(i);
    if (ch === QUOTE || ch === delim || ch === LF || ch === CR) return '"' + value.replace(/"/g, '""') + '"';
  }
  return value;
}

/**
 * The file's text, without its BOM. encodeText() turns it into bytes. With the
 * `source` the rows were read from, a row whose cells all read as they did is
 * written as its original text, and an edited row keeps the original text of
 * its unchanged fields and its own line ending. Rows from nowhere get the
 * most common line ending.
 */
export function serializeDelimited(
  rows: string[][],
  delimiter: string,
  format: DelimitedFormat,
  source?: DelimitedSource,
  changes?: SourceChanges,
): string {
  const text = serializeRows(rows, delimiter, format, source, changes);
  const quoted = quoteLeadingBom(text, delimiter, format);
  if (changes && quoted !== text) changes.inOrder = false;
  return quoted;
}

/**
 * `text` with its first field quoted when, unquoted, it would start the file
 * with the bytes of a UTF-8 byte order mark (U+FEFF, or "ï»¿" in Windows-1252)
 * and so be read as one and dropped. A file read without a BOM never started
 * that way unquoted, so no unedited bytes change.
 */
function quoteLeadingBom(text: string, delimiter: string, format: DelimitedFormat): string {
  if (format.bom || text.charCodeAt(0) === QUOTE) return text;
  const lead = text.startsWith("\ufeff") || (format.encoding === "windows-1252" && text.startsWith("\u00ef\u00bb\u00bf"));
  if (!lead) return text;
  const delim = delimiter.charCodeAt(0);
  let end = 0;
  while (end < text.length) {
    const ch = text.charCodeAt(end);
    if (ch === delim || ch === CR || ch === LF) break;
    end++;
  }
  return '"' + text.slice(0, end).replace(/"/g, '""') + '"' + text.slice(end);
}

function serializeRows(rows: string[][], delimiter: string, format: DelimitedFormat, source?: DelimitedSource, changes?: SourceChanges): string {
  if (source && source.delimiter === delimiter && rows.length > 0) return serializeFromSource(rows, format, source, changes);
  if (changes) changes.inOrder = false;
  const body = rows.map((r) => r.map((v) => quoteField(v ?? "", delimiter)).join(delimiter)).join(format.eol);
  if (format.trailingNewline) {
    // The file's own final line ending, which need not be the most common one.
    const finalEol = source ? source.text.slice(source.bounds[source.bounds.length - 2], source.text.length) : format.eol;
    // An empty last row after a lone CR would join an LF into a CRLF: write it as "".
    const joins = format.eol === "\r" && finalEol.charCodeAt(0) === LF && rows.length > 1 && isEmptyRow(rows[rows.length - 1]);
    return (joins ? body + '""' : body) + finalEol;
  }
  // A last row holding one empty field, after a line break and with nothing after it, would read
  // as no row at all: write it as "". After a lone CR it reads as an empty row already.
  return format.eol !== "\r" && isEmptyRow(rows[rows.length - 1]) && rows.length > 1 ? body + '""' : body;
}

function isEmptyRow(row: string[] | undefined): boolean {
  return !row || row.length === 0 || (row.length === 1 && !row[0]);
}

// Where readField() found the field: its value is text[valueStart, valueEnd)
// when `plain`, and otherwise has to be built by fieldValue().
let valueStart = 0;
let valueEnd = 0;
let plain = true;
let unclosed = false;

/**
 * Find the field that starts at `i` in a row whose fields end at `end`, the
 * way parseDelimited() reads it. Returns where the field ends: at a
 * delimiter, or at `end`. Within a row no line break is outside quotes.
 */
function readField(text: string, i: number, end: number, delim: number): number {
  unclosed = false;
  if (text.charCodeAt(i) !== QUOTE) {
    let k = i;
    while (k < end && text.charCodeAt(k) !== delim) k++;
    valueStart = i;
    valueEnd = k;
    plain = true;
    return k;
  }
  plain = true;
  let q = i + 1;
  for (;;) {
    q = text.indexOf('"', q);
    if (q < 0 || q >= end) {
      // Not closed: the field runs to the end of the file.
      unclosed = true;
      valueStart = i + 1;
      valueEnd = end;
      return end;
    }
    if (text.charCodeAt(q + 1) === QUOTE) {
      plain = false;
      q += 2;
      continue;
    }
    break;
  }
  valueStart = i + 1;
  valueEnd = q;
  let k = q + 1;
  while (k < end && text.charCodeAt(k) !== delim) k++;
  if (k > q + 1) plain = false;
  return k;
}

/** The value of a quoted field at `i` that readField() found not plain. */
function fieldValue(text: string, i: number, fieldEnd: number): string {
  let value = "";
  let start = i + 1;
  for (;;) {
    const q = text.indexOf('"', start);
    if (q < 0 || q >= fieldEnd) return value + text.slice(start, fieldEnd);
    if (text.charCodeAt(q + 1) === QUOTE) {
      value += text.slice(start, q + 1);
      start = q + 2;
      continue;
    }
    return value + text.slice(start, q) + text.slice(q + 1, fieldEnd);
  }
}

/** True when the field readField() just found at `i` reads as `value`. */
function fieldIs(text: string, i: number, fieldEnd: number, value: string): boolean {
  // slice() and === compare faster than startsWith() at an offset.
  if (plain) return valueEnd - valueStart === value.length && text.slice(valueStart, valueEnd) === value;
  return fieldValue(text, i, fieldEnd) === value;
}

/**
 * Source row `o` written for `row`: null when every field reads the same,
 * or else each unchanged field's original text and each other field quoted
 * afresh. `last`: nothing comes after this row in the file, the one place
 * where a field that never closes its quote can be kept.
 */
function sourceLine(source: DelimitedSource, o: number, row: string[], last: boolean): string | null {
  const { text, bounds } = source;
  const delimiter = source.delimiter;
  const delim = delimiter.charCodeAt(0);
  const start = bounds[2 * o];
  const end = bounds[2 * o + 1];
  const width = row.length || 1;
  // One pass. Nothing is built until a field differs; the fields before it are kept as one slice.
  let parts: string[] | undefined;
  let i = start;
  let c = 0;
  for (;;) {
    if (c >= width) {
      // The source row has more fields than the row: drop the rest.
      return parts ? parts.join(delimiter) : text.slice(start, i - 1);
    }
    const fieldEnd = readField(text, i, end, delim);
    const value = row[c] ?? "";
    const keep = fieldIs(text, i, fieldEnd, value) && (!unclosed || (last && c === width - 1));
    if (!keep && !parts) parts = c > 0 ? [text.slice(start, i - 1)] : [];
    if (parts) parts.push(keep ? text.slice(i, fieldEnd) : quoteField(value, delimiter));
    c++;
    if (fieldEnd >= end) break;
    i = fieldEnd + 1;
  }
  if (!parts) {
    if (c === width) return null;
    parts = [text.slice(start, end)];
  }
  for (; c < width; c++) parts.push(quoteField(row[c] ?? "", delimiter));
  return parts.join(delimiter);
}

function serializeFromSource(rows: string[][], format: DelimitedFormat, source: DelimitedSource, changes?: SourceChanges): string {
  const { text, bounds } = source;
  const delimiter = source.delimiter;
  const srcRows = source.rows;
  const nSrc = srcRows.length;
  // The file's own final line ending (or none), for whichever row ends up last.
  const finalEol = text.slice(bounds[2 * nSrc - 1], bounds[2 * nSrc]);
  const parts: string[] = [];
  // Unchanged source rows that follow each other are written as one slice of the text.
  let runStart = -1;
  let runEnd = -1;
  let index: Map<string[], number> | undefined;
  let next = 0;
  let afterLoneCr = false;
  const n = rows.length;
  const used = changes ? new Uint8Array(nSrc) : undefined;
  let lastO = -1;
  for (let r = 0; r < n; r++) {
    const row = rows[r];
    const last = r === n - 1;
    // Which source row this is. Rows are mostly where they were, so the next one is tried first.
    let o = -1;
    if (next < nSrc && srcRows[next] === row) o = next++;
    else {
      index ??= new Map(srcRows.map((x, k) => [x, k]));
      const k = index.get(row);
      if (k !== undefined) {
        o = k;
        next = k + 1;
      }
    }
    let eol: string;
    if (last) eol = finalEol;
    else if (o >= 0 && bounds[2 * o + 2] > bounds[2 * o + 1]) eol = text.slice(bounds[2 * o + 1], bounds[2 * o + 2]);
    else eol = format.eol;
    let line = o >= 0 ? sourceLine(source, o, row, last) : row.map((v) => quoteField(v ?? "", delimiter)).join(delimiter);
    const empty = line === null ? bounds[2 * o] === bounds[2 * o + 1] : line === "";
    // An empty line reads as no row at the very end of the file (unless a lone CR comes
    // before it, or it is the only row), and an LF right after a lone CR joins it into a
    // CRLF. "" is an empty row either way.
    if (empty && ((eol === "" && r > 0 && !afterLoneCr) || (afterLoneCr && eol.charCodeAt(0) === LF))) line = '""';
    if (changes && used) {
      if (o >= 0) {
        if (o < lastO || used[o]) changes.inOrder = false;
        used[o] = 1;
        lastO = o;
      }
      if (line !== null) changes.fresh.push({ r, o, line });
    }
    afterLoneCr = eol === "\r";
    if (line === null) {
      // Unchanged: the original text, up to the end of its line ending when that is the one it gets.
      const from = bounds[2 * o];
      const ownEol = bounds[2 * o + 2] - bounds[2 * o + 1] === eol.length && text.startsWith(eol, bounds[2 * o + 1]);
      const to = ownEol ? bounds[2 * o + 2] : bounds[2 * o + 1];
      if (from !== runEnd || runStart < 0) {
        if (runStart >= 0) parts.push(text.slice(runStart, runEnd));
        runStart = from;
      }
      runEnd = to;
      if (ownEol) continue;
      parts.push(text.slice(runStart, runEnd), eol);
      runStart = -1;
      continue;
    }
    if (runStart >= 0) parts.push(text.slice(runStart, runEnd));
    runStart = -1;
    parts.push(line, eol);
  }
  if (runStart >= 0) parts.push(text.slice(runStart, runEnd));
  if (changes && used) for (let k = 0; k < nSrc; k++) if (!used[k]) changes.dropped.push(k);
  return parts.join("");
}

/** The text's characters outside ASCII, in order, each run of ASCII between them as one NUL. */
function nonAsciiRuns(text: string): string {
  return /[^\x00-\x7f]/.test(text) ? text.replace(/[\x00-\x7f]+/g, "\u0000") : "";
}

/**
 * How decodeText() reads the saved bytes, from the counts the open made and
 * the rows that changed, without reading the rest; undefined when that does
 * not settle it. Rows are cut at ASCII bytes, which count for nothing, so the
 * counts of the file are those of its rows added up.
 */
function sameMode(
  format: DelimitedFormat,
  source: DelimitedSource,
  changes: SourceChanges,
): { encoding: TextEncodingName; bom: boolean; strayBytes: boolean } | undefined {
  const counts = source.counts;
  if (!counts || (format.encoding !== "windows-1252" && !format.strayBytes)) return undefined;
  const { text, bounds } = source;
  const bytesOf = (line: string) => encodeText(line, format.encoding, false, format.strayBytes, format.mixedUtf8);
  const same = { encoding: format.encoding, bom: format.bom, strayBytes: !!format.strayBytes };
  if (counts.stoppedAt >= 0) {
    // Read as Windows-1252 at a stray byte in the file's start (one byte per character): settled when no row up to it changed.
    if (format.encoding !== "windows-1252") return undefined;
    let row = 0;
    while (row < source.rows.length && bounds[2 * row + 2] <= counts.stoppedAt) row++;
    return changes.fresh.every((f) => f.r > row) && changes.dropped.every((o) => o > row) ? same : undefined;
  }
  let good = counts.good;
  let stray = counts.stray;
  // Each change can raise the running stray - 4 * good by its own rise at most, and a new row inside itself by its peak.
  let rise = 0;
  let inner = 0;
  const add = (line: string, sign: 1 | -1): boolean => {
    if (!/[^\x00-\x7f]/.test(line)) return true;
    const b = bytesOf(line);
    if (!b) return false;
    const c = utf8Counts(b, false);
    good += sign * c.good;
    stray += sign * c.stray;
    if (sign > 0) inner = Math.max(inner, c.peak);
    return true;
  };
  const sourceRow = (o: number) => text.slice(bounds[2 * o], bounds[2 * o + 1]);
  for (const f of changes.fresh) {
    const g0 = good;
    const s0 = stray;
    if (!add(f.line, 1) || (f.o >= 0 && !add(sourceRow(f.o), -1))) return undefined;
    rise += Math.max(0, stray - s0 - 4 * (good - g0));
  }
  for (const o of changes.dropped) {
    const g0 = good;
    const s0 = stray;
    if (!add(sourceRow(o), -1)) return undefined;
    rise += Math.max(0, stray - s0 - 4 * (good - g0));
  }
  if (counts.peak + rise + inner > 64) return undefined;
  // No stray byte left: the file may now be valid UTF-8.
  if (stray === 0) return undefined;
  const strayRead = good > 0 && good >= stray;
  return strayRead ? { encoding: "utf-8", bom: format.bom, strayBytes: true } : { encoding: "windows-1252", bom: format.bom, strayBytes: false };
}

/** How decodeText() reads `bytes`, without building the text. */
function decodeMode(bytes: Uint8Array): { encoding: TextEncodingName; bom: boolean; strayBytes: boolean } {
  const b0 = bytes[0];
  const b1 = bytes[1];
  if ((b0 === 0xff && b1 === 0xfe) || (b0 === 0xfe && b1 === 0xff)) return { encoding: "utf-16le", bom: true, strayBytes: false };
  const bom = b0 === 0xef && b1 === 0xbb && bytes[2] === 0xbf;
  const body = bom ? bytes.subarray(3) : bytes;
  try {
    new TextDecoder("utf-8", { fatal: true, ignoreBOM: true }).decode(body);
    return { encoding: "utf-8", bom, strayBytes: false };
  } catch {
    return utf8Verdict(body).stray ? { encoding: "utf-8", bom, strayBytes: true } : { encoding: "windows-1252", bom, strayBytes: false };
  }
}

/**
 * Whether `bytes`, written by encodeText() from the text serializeDelimited()
 * made with `changes`, read back as that text, found without decoding the
 * whole file. `true`: they do. A map: they are read the same way (the same
 * encoding), and the rows written afresh that read otherwise are these, with
 * the text each reads as. `undefined`: not known this way (read in another
 * encoding, or the source was not decoded from bytes), so decode them all.
 *
 * Why it holds: a row kept from the source is its original bytes, and ASCII
 * bytes (line endings are ASCII) never join with others into a character, so
 * when the file is read the same way each fresh row reads as it would alone.
 * And when every fresh row has the same characters outside ASCII as its
 * source row, in the same order, and no other row changed place or went
 * away unless it was all ASCII, the bytes outside ASCII are those of the
 * original file, so the way it is read (which only they decide) is the same.
 */
export function rereadsSame(
  bytes: Uint8Array,
  format: DelimitedFormat,
  source: DelimitedSource | undefined,
  changes: SourceChanges,
): true | Map<number, string> | undefined {
  if (!source?.exact || !changes.inOrder) return undefined;
  const { text, bounds } = source;
  const sourceRow = (o: number) => text.slice(bounds[2 * o], bounds[2 * o + 1]);
  // Bytes read as a byte order mark the file did not have: a first row written afresh, or a row
  // that is first now, or a file that started so and read as something else. decodeText() decides.
  const [b0, b1, b2] = bytes;
  // A file that started with a UTF-16 byte order mark and did not decode as UTF-16 was read as Windows-1252 for that alone.
  if (!format.bom && /^(\u00ff\u00fe|\u00fe\u00ff)/.test(source.text)) return undefined;
  if (!format.bom && ((b0 === 0xff && b1 === 0xfe) || (b0 === 0xfe && b1 === 0xff) || (b0 === 0xef && b1 === 0xbb && b2 === 0xbf))) return undefined;
  const ascii = (t: string) => !/[^\x00-\x7f]/.test(t);
  const unchanged =
    changes.fresh.every((f) => (f.o >= 0 ? nonAsciiRuns(f.line) === nonAsciiRuns(sourceRow(f.o)) : ascii(f.line))) &&
    changes.dropped.every((o) => ascii(sourceRow(o)));
  if (unchanged) return true;
  // Otherwise: read the way the file was read, each fresh row then reads as it does alone.
  const mode = sameMode(format, source, changes) ?? decodeMode(bytes);
  if (mode.bom !== format.bom || mode.encoding !== format.encoding || mode.strayBytes !== !!format.strayBytes) return undefined;
  const differ = new Map<number, string>();
  for (const f of changes.fresh) {
    if (ascii(f.line)) continue;
    const own = encodeText(f.line, format.encoding, false, format.strayBytes, format.mixedUtf8);
    if (!own) return undefined;
    const back = mode.encoding === "windows-1252" ? decodeCp1252(own) : mode.strayBytes ? decodeStrayBytes(own) : new TextDecoder().decode(own);
    if (back !== f.line) differ.set(f.r, back);
  }
  return differ.size ? differ : true;
}
