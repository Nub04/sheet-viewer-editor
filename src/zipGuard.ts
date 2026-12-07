// The one way this extension calls fflate's unzipSync, in the host and in the webviews.
//
// unzipSync takes the entry count from the zip's end record and walks that many
// central directory records. It never checks that the records are there: past the
// end of the file it reads zeros, so each missing record counts as an empty one 46
// bytes further on. A 98-byte file that claims 4,294,967,295 entries in a zip64 end
// record kept the extension host busy for minutes, or out of memory where every
// entry is listed. So the count is checked first: each record takes at least 46
// bytes, and all of them must fit between the directory's start and the end record.
// A real zip always passes, since its records are there.
//
// No Node.js imports: the EPUB and XMind webviews use this file too.
import { unzipSync as fflateUnzipSync, UnzipOptions, Unzipped } from "fflate";

/** The fixed part of a central directory record; its name, extra field and comment come after. */
const CD_RECORD_BYTES = 46;

const SIG_END = 0x06054b50;
const SIG_END64 = 0x06064b50;
const SIG_END64_LOCATOR = 0x07064b50;

export class ZipDirectoryError extends Error {
  constructor() {
    super("This file is damaged: its zip directory lists more entries than the file can hold.");
    this.name = "ZipDirectoryError";
  }
}

// Read as fflate reads them: a byte past either end of the array counts as 0.
const b2 = (d: Uint8Array, at: number): number => d[at] | (d[at + 1] << 8);
const b4 = (d: Uint8Array, at: number): number => (d[at] | (d[at + 1] << 8) | (d[at + 2] << 16) | (d[at + 3] << 24)) >>> 0;

/**
 * Throws ZipDirectoryError when the end record fflate would use claims more central
 * directory records than fit before it. The record is found, and the zip64 one followed,
 * exactly as fflate's unzipSync does, so this checks the same numbers that loop uses.
 * Bytes with no end record at all are left to fflate, which says the data is not a zip.
 */
export function checkZipDirectory(bytes: Uint8Array): void {
  let e = bytes.length - 22;
  for (; b4(bytes, e) !== SIG_END; --e) {
    if (!e || bytes.length - e > 65558) return;
  }
  let count = b2(bytes, e + 8);
  if (!count) return;
  let offset = b4(bytes, e + 16);
  let end = e;
  if (b4(bytes, e - 20) === SIG_END64_LOCATOR) {
    const z = b4(bytes, e - 12);
    if (b4(bytes, z) === SIG_END64) {
      count = b4(bytes, z + 32);
      offset = b4(bytes, z + 48);
      end = Math.min(z, e);
    }
  }
  if (offset + count * CD_RECORD_BYTES > end) throw new ZipDirectoryError();
}

/** One central directory entry, with the numbers fflate's unzipSync uses for it. */
export interface ZipDirectoryEntry {
  /** 0 stored, 8 deflated. */
  compression: number;
  compressedSize: number;
  /** The uncompressed size the record declares. */
  originalSize: number;
  /** Where the entry's data starts. */
  dataStart: number;
}

const b8 = (d: Uint8Array, at: number): number => b4(d, at) + b4(d, at + 4) * 4294967296;

/**
 * Every central directory entry, duplicates included, read exactly as fflate's unzipSync
 * walks the directory (after checkZipDirectory), so a caller can read one entry at a time.
 * Throws where unzipSync throws for the directory.
 */
export function zipDirectory(bytes: Uint8Array): ZipDirectoryEntry[] {
  checkZipDirectory(bytes);
  let e = bytes.length - 22;
  for (; b4(bytes, e) !== SIG_END; --e) {
    if (!e || bytes.length - e > 65558) throw new Error("invalid zip data");
  }
  let count = b2(bytes, e + 8);
  if (!count) return [];
  let o = b4(bytes, e + 16);
  let zip64 = b4(bytes, e - 20) === SIG_END64_LOCATOR;
  if (zip64) {
    const z = b4(bytes, e - 12);
    zip64 = b4(bytes, z) === SIG_END64;
    if (zip64) {
      count = b4(bytes, z + 32);
      o = b4(bytes, z + 48);
    }
  }
  const out: ZipDirectoryEntry[] = [];
  for (let i = 0; i < count; ++i) {
    const nameLength = b2(bytes, o + 28);
    const extraLength = b2(bytes, o + 30);
    const extra = o + 46 + nameLength;
    let compressedSize = b4(bytes, o + 20);
    let originalSize = b4(bytes, o + 24);
    let offset = b4(bytes, o + 42);
    const wideCompressed = compressedSize === 0xffffffff;
    const wideOriginal = originalSize === 0xffffffff;
    const wideOffset = offset === 0xffffffff;
    if (zip64 && (wideCompressed || wideOriginal || wideOffset)) {
      let field = -1;
      for (let b = extra; b + 4 < extra + extraLength; b += 4 + b2(bytes, b + 2)) {
        if (b2(bytes, b) === 1) {
          field = b;
          break;
        }
      }
      if (field === -1) throw new Error("invalid zip data");
      const nu = wideOriginal ? 1 : 0;
      const nc = wideCompressed ? 1 : 0;
      if (wideCompressed) compressedSize = b8(bytes, field + 4 + 8 * nu);
      if (wideOriginal) originalSize = b8(bytes, field + 4);
      if (wideOffset) offset = b8(bytes, field + 4 + 8 * (nu + nc));
    }
    out.push({ compression: b2(bytes, o + 10), compressedSize, originalSize, dataStart: offset + 30 + b2(bytes, offset + 26) + b2(bytes, offset + 28) });
    o = extra + extraLength + b2(bytes, o + 32);
  }
  return out;
}

/**
 * The sizes in the last zip64 field among the extra fields of `length` bytes at `start`, as
 * SheetJS reads them: uncompressed size first, then compressed, whatever the record holds, and
 * a byte past the extra fields read as 0.
 */
function sheetJsZip64Sizes(d: Uint8Array, start: number, length: number): { original: number; compressed: number } | undefined {
  const end = Math.min(start + length, d.length);
  const byte = (at: number): number => (at < end ? d[at] : 0);
  const u32 = (at: number): number => (byte(at) | (byte(at + 1) << 8) | (byte(at + 2) << 16) | (byte(at + 3) << 24)) >>> 0;
  let sizes: { original: number; compressed: number } | undefined;
  for (let at = start; at <= end - 4; at += 4 + b2(d, at + 2)) {
    if (b2(d, at) !== 1) continue;
    const q = at + 4;
    sizes = { original: u32(q + 4) * 4294967296 + u32(q), compressed: u32(q + 12) * 4294967296 + u32(q + 8) };
  }
  return sizes;
}

/**
 * How the zip reader inside SheetJS (parse_zip in xlsx 0.20.3) reads `bytes`, when it reads the
 * same data as zipDirectory's `entries`: as many entries, in the same order, each starting at
 * the same place with the same method, a stored one for the same length, and a deflated one
 * inflated to the same size. Then the sizes the directory declares bound what SheetJS unpacks.
 * For each entry, whether SheetJS inflates it with no size given (its local header says 0, as
 * when a data descriptor follows): it then grows its buffer to the end of the deflate stream,
 * so the entry must be inflated first to see that it holds no more than it declares.
 * Undefined when the readers differ. They can: SheetJS takes the last end record signature
 * from 4 bytes before the end of the file, ignores zip64 records, takes a zip64 field's sizes
 * whenever there is one, and reads the method, and a stored entry's size, from the local header.
 */
export function sheetJsReading(bytes: Uint8Array, entries: readonly ZipDirectoryEntry[]): { unsized: boolean[] } | undefined {
  const len = bytes.length;
  let e = len - 4;
  while (e >= 0 && b4(bytes, e) !== SIG_END) --e;
  if (e < 0 || e + 20 > len || b2(bytes, e + 8) !== entries.length) return undefined;
  let p = b4(bytes, e + 16);
  const unsized: boolean[] = [];
  for (const entry of entries) {
    if (p + 46 > len) return undefined;
    const nameLength = b2(bytes, p + 28);
    const extraLength = b2(bytes, p + 30);
    const offset = b4(bytes, p + 42);
    const wide = sheetJsZip64Sizes(bytes, p + 46 + nameLength, extraLength);
    p += 46 + nameLength + extraLength + b2(bytes, p + 32);
    if (offset + 30 > len) return undefined;
    const method = b2(bytes, offset + 8);
    let compressed = b4(bytes, offset + 18);
    let original = b4(bytes, offset + 22);
    const localName = b2(bytes, offset + 26);
    const localExtra = b2(bytes, offset + 28);
    if (localExtra) {
      // The local zip64 field, then the directory's, as SheetJS overrides them.
      for (const sizes of [sheetJsZip64Sizes(bytes, offset + 30 + localName, localExtra), wide]) {
        if (sizes?.original) original = sizes.original;
        if (sizes?.compressed) compressed = sizes.compressed;
      }
    }
    if (method !== entry.compression || offset + 30 + localName + localExtra !== entry.dataStart) return undefined;
    if (method === 0 && compressed !== entry.compressedSize) return undefined;
    if (method === 8 && original !== 0 && original !== entry.originalSize) return undefined;
    unsized.push(method === 8 && original === 0);
  }
  return { unsized };
}

/**
 * How much one unzipSync call may unpack, by what the zip declares: each entry, and all the
 * entries it unpacks together. fflate makes room for a deflated entry at the size its record
 * declares, before it inflates it, and copies a stored one at its packed size.
 */
export interface ZipBudget {
  entryBytes: number;
  totalBytes: number;
}

const MB = 1024 * 1024;

/**
 * The budget of every call that names none: 512 MB an entry, the most the preview reads of any
 * file, and 1,024 MB in all, as for a workbook's parts (see sheet/limits.ts).
 */
export const ZIP_BUDGET: ZipBudget = { entryBytes: 512 * MB, totalBytes: 1024 * MB };

export class ZipSizeError extends Error {
  constructor(message: string) {
    super(message);
    this.name = "ZipSizeError";
  }
}

export class ZipOverlapError extends Error {
  constructor() {
    super("This file is damaged: two of its zip entries share their data.");
    this.name = "ZipOverlapError";
  }
}

/**
 * For each entry of `entries`, whether its data overlaps the data of an entry that starts
 * before it (or at the same place, listed earlier). Of entries whose data overlap, only the
 * first by its start is not marked, so any two that overlap include one that is.
 */
function overlapping(entries: readonly ZipDirectoryEntry[]): boolean[] {
  const marked = new Array<boolean>(entries.length).fill(false);
  const order = entries.map((_, i) => i).filter((i) => entries[i].compressedSize > 0);
  order.sort((a, b) => entries[a].dataStart - entries[b].dataStart || a - b);
  let end = -1;
  for (const i of order) {
    const e = entries[i];
    if (e.dataStart < end) marked[i] = true;
    end = Math.max(end, e.dataStart + e.compressedSize);
  }
  return marked;
}

/**
 * fflate's unzipSync, after checkZipDirectory, within `budget`. Every entry it would unpack
 * (each one `opts.filter` takes) is counted at the size fflate makes for it, duplicates
 * included, and the call throws ZipSizeError before it unpacks an entry past either limit. It
 * throws ZipOverlapError before it unpacks an entry whose data overlaps another's: no zip
 * writer shares data between entries, and a directory of many records that point at one large
 * entry would unpack it once for each (the count check above does not see it, as the records
 * are there). Entries it skips are not counted or checked, so listing a zip is as before.
 */
export function unzipSync(bytes: Uint8Array, opts?: UnzipOptions, budget: ZipBudget = ZIP_BUDGET): Unzipped {
  checkZipDirectory(bytes);
  const wanted = opts?.filter;
  let marked: boolean[] | undefined;
  let index = 0;
  let total = 0;
  return fflateUnzipSync(bytes, {
    ...opts,
    filter: (file) => {
      const i = index++;
      if (wanted && !wanted(file)) return false;
      const size = file.compression === 0 ? file.size : file.originalSize;
      if (size > budget.entryBytes) {
        throw new ZipSizeError(`This file cannot be read here: one of its parts unpacks to more than ${budget.entryBytes / MB} MB.`);
      }
      total += size;
      if (total > budget.totalBytes) {
        throw new ZipSizeError(`This file cannot be read here: its parts unpack to more than ${budget.totalBytes / MB} MB together.`);
      }
      // Read once, and only when an entry is unpacked.
      marked ??= overlapping(zipDirectory(bytes));
      if (marked[i]) throw new ZipOverlapError();
      return true;
    },
  });
}
