import { inflateSync } from "fflate";

/**
 * The zip layout of a deck, read only when there is one way to read it.
 *
 * Zip readers find the central directory in different ways: from the last end record or the
 * first one that fits, through a zip64 locator always or only for 0xFFFF / 0xFFFFFFFF fields,
 * with offsets from the start of the file or corrected for leading bytes, by the entry count
 * or by the directory size, by the directory records or by walking the local headers. A file
 * built so that two of these give two sets of parts could show this check one set and
 * PowerPoint another. So the PowerPoint path accepts only a layout where all of them agree:
 *
 * - one end record: the last one whose comment, and at most 16 bytes of NUL, tab, line feed,
 *   carriage return or space after it, reach the end of the file;
 * - with a zip64 locator right before it: a zip64 record where the locator points, ending
 *   where the locator starts, and each 32-bit field 0xFFFF / 0xFFFFFFFF or equal to its
 *   zip64 value; without one, no 0xFFFF / 0xFFFFFFFF fields at all;
 * - the directory ends where the zip64 record (or the end record) starts;
 * - every directory record has its signature, and the entry count fills the directory
 *   exactly; both entry counts agree; nothing names a second disk;
 * - each local header has its signature and says what its directory record says: the same
 *   name, flags, method, CRC and sizes (or, when the flags say a data descriptor follows the
 *   data, zeros there and the same values in the descriptor); no entry is encrypted;
 * - in the order of their offsets, the first local header is at 0, each next one starts where
 *   the entry before it (with its data descriptor) ends, and the last entry ends where the
 *   directory starts, so every byte before the directory belongs to one entry;
 * - another end record signature only inside an entry's data (an embedded workbook stored as
 *   it is, as in PowerPoint's chart decks) or inside the directory, never in the comment,
 *   after the end record, or anywhere else;
 * - entry names are ASCII, or UTF-8 marked as UTF-8 in both headers, with no control
 *   characters (a reader written in C may end a name at a NUL byte);
 * - a stored entry's two sizes are equal (fflate reads one, other readers the other).
 *
 * entryData then reads an entry only when it holds exactly the size its record declares and
 * its data has the CRC-32 its record gives.
 *
 * Decks that ordinary writers save meet all of these (see test/pptx-zip-layout.test.js).
 */

export interface ZipEntry {
  /** The name in the directory record. */
  name: string;
  /** 0 stored, 8 deflated. */
  method: number;
  compressedSize: number;
  /** The uncompressed size the directory record declares. */
  size: number;
  /** Where the entry's data starts. */
  dataStart: number;
  /** The CRC-32 of the uncompressed data, as the directory record gives it. */
  crc: number;
}

const END = 0x06054b50;
const ZIP64_END = 0x06064b50;
const ZIP64_LOCATOR = 0x07064b50;
const DIRECTORY = 0x02014b50;
const LOCAL = 0x04034b50;
const DESCRIPTOR = 0x08074b50;
const MAX_COMMENT = 0xffff;
const UTF8_FLAG = 0x800;
const DESCRIPTOR_FLAG = 0x8;
/** Encrypted, strong encryption, and local header values masked. */
const ENCRYPTED_FLAGS = 0x1 | 0x40 | 0x2000;
/** Bytes some writers leave after the end record: at most this many, each one of WHITE. */
const MAX_TRAILING = 16;
const WHITE = new Set([0x00, 0x09, 0x0a, 0x0d, 0x20]);

/** CRC-32 (IEEE), table driven. Node's zlib.crc32 is newer than the Node of the oldest VS Code this supports. */
const CRC_TABLE = (() => {
  const table = new Int32Array(256);
  for (let n = 0; n < 256; n++) {
    let c = n;
    for (let k = 0; k < 8; k++) c = c & 1 ? 0xedb88320 ^ (c >>> 1) : c >>> 1;
    table[n] = c;
  }
  return table;
})();
export function crc32(data: Uint8Array): number {
  let c = -1;
  for (let i = 0; i < data.length; i++) c = CRC_TABLE[(c ^ data[i]) & 0xff] ^ (c >>> 8);
  return (c ^ -1) >>> 0;
}

const utf8 = new TextDecoder("utf-8", { fatal: true });

/** A name as the directory record gives it, or undefined when readers could decode it differently. */
function entryName(bytes: Uint8Array, flags: number): string | undefined {
  let ascii = true;
  for (const b of bytes) {
    if (b < 0x20 || b === 0x7f) return undefined;
    if (b >= 0x80) ascii = false;
  }
  if (ascii) {
    // In pieces: a name can be 65,535 bytes, and each byte would be one argument on the stack.
    let s = "";
    for (let at = 0; at < bytes.length; at += 8192) s += String.fromCharCode(...bytes.subarray(at, at + 8192));
    return s;
  }
  if (!(flags & UTF8_FLAG)) return undefined;
  try {
    return utf8.decode(bytes);
  } catch {
    return undefined;
  }
}

/** The entries of a zip with one reading, or the reason it has more than one (or none). */
export function readZipLayout(bytes: Uint8Array): { entries: ZipEntry[] } | { problem: string } {
  const len = bytes.length;
  const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
  const u16 = (o: number): number => view.getUint16(o, true);
  const u32 = (o: number): number => view.getUint32(o, true);
  // Exact below 2^53, far above any file this reads.
  const u64 = (o: number): number => u32(o + 4) * 0x1_0000_0000 + u32(o);
  const fail = (problem: string) => ({ problem });
  if (len < 22) return fail("it is too short to be a zip");

  // The last end record whose comment, and any trailing white space, reach the end of the file.
  let end = -1;
  let signatures = 0;
  for (let p = len - 22; p >= Math.max(0, len - 22 - MAX_COMMENT - MAX_TRAILING); p--) {
    if (bytes[p] !== 0x50 || u32(p) !== END) continue;
    signatures++;
    const tail = p + 22 + u16(p + 20);
    if (tail <= len && len - tail <= MAX_TRAILING && bytes.subarray(tail).every((b) => WHITE.has(b))) {
      end = p;
      break;
    }
  }
  if (end === -1) return fail(signatures ? "its zip comment does not end at the end of the file" : "its zip has no end of central directory record");

  const disk = u16(end + 4);
  const directoryDisk = u16(end + 6);
  const diskCount32 = u16(end + 8);
  const count32 = u16(end + 10);
  const size32 = u32(end + 12);
  const offset32 = u32(end + 16);
  let count = count32;
  let directorySize = size32;
  let directoryOffset = offset32;
  let directoryEnd = end;
  const zip64 = end >= 20 && u32(end - 20) === ZIP64_LOCATOR;
  if (zip64) {
    const locator = end - 20;
    const at = u64(locator + 8);
    if (u32(locator + 4) !== 0 || u32(locator + 16) > 1) return fail("its zip64 locator names another disk");
    if (at + 56 > locator || u32(at) !== ZIP64_END) return fail("its zip64 locator does not point at a zip64 record");
    if (at + 12 + u64(at + 4) !== locator) return fail("its zip64 record does not end where the locator starts");
    if (u32(at + 16) !== 0 || u32(at + 20) !== 0) return fail("its zip64 record names another disk");
    const diskCount64 = u64(at + 24);
    const count64 = u64(at + 32);
    const size64 = u64(at + 40);
    const offset64 = u64(at + 48);
    if (diskCount64 !== count64) return fail("its zip64 record gives two entry counts");
    const agrees = (v32: number, sentinel: number, v64: number) => v32 === sentinel || v32 === v64;
    if (
      !agrees(count32, 0xffff, count64) ||
      !agrees(diskCount32, 0xffff, count64) ||
      !agrees(size32, 0xffffffff, size64) ||
      !agrees(offset32, 0xffffffff, offset64) ||
      !agrees(disk, 0xffff, 0) ||
      !agrees(directoryDisk, 0xffff, 0)
    ) {
      return fail("its end record and its zip64 record disagree");
    }
    count = count64;
    directorySize = size64;
    directoryOffset = offset64;
    directoryEnd = at;
  } else {
    if (disk !== 0 || directoryDisk !== 0) return fail("its end record names another disk");
    if (diskCount32 !== count32) return fail("its end record gives two entry counts");
    if (count32 === 0xffff || size32 === 0xffffffff || offset32 === 0xffffffff) return fail("its end record has zip64 values but no zip64 record");
  }
  if (count < 1) return fail("its zip has no entries");
  if (directoryOffset + directorySize !== directoryEnd) return fail("its central directory does not end where the end record starts");

  const entries: ZipEntry[] = [];
  /** Each entry's local header offset and where it may end: after its data, or after one of its descriptor forms. */
  const spans: { local: number; dataStart: number; dataEnd: number; ends: number[] }[] = [];
  let p = directoryOffset;
  for (let i = 0; i < count; i++) {
    // Bounded by the directory's bytes, not by the count it states.
    if (p + 46 > directoryEnd) return fail("its entry count is more than its central directory holds");
    if (u32(p) !== DIRECTORY) return fail("a central directory record has no signature");
    const flags = u16(p + 8);
    const method = u16(p + 10);
    const crc = u32(p + 16);
    let compressedSize = u32(p + 20);
    let size = u32(p + 24);
    const nameLength = u16(p + 28);
    const extraLength = u16(p + 30);
    const next = p + 46 + nameLength + extraLength + u16(p + 32);
    let startDisk = u16(p + 34);
    let local = u32(p + 42);
    if (next > directoryEnd) return fail("a central directory record runs past the directory");
    const nameBytes = bytes.subarray(p + 46, p + 46 + nameLength);
    const name = entryName(nameBytes, flags);
    if (name === undefined) return fail("an entry name is not plain ASCII or marked UTF-8");
    if (flags & ENCRYPTED_FLAGS) return fail("an entry is encrypted");
    const wide = [size === 0xffffffff, compressedSize === 0xffffffff, local === 0xffffffff];
    if (wide.some(Boolean) || startDisk === 0xffff) {
      if (!zip64) return fail("a central directory record has zip64 values but the zip has no zip64 record");
      // The zip64 extra field holds the 64-bit value of each field that is 0xFFFFFFFF, in this
      // order. Exactly one, so readers that take the first and those that take the last agree.
      const field = zip64Field(p + 46 + nameLength, extraLength);
      if (field === "malformed") return fail("a central directory record's extra fields are malformed");
      if (field === "two") return fail("a central directory record has two zip64 extra fields");
      const needed = 8 * wide.filter(Boolean).length + (startDisk === 0xffff ? 4 : 0);
      if (field === undefined || u16(field + 2) < needed) return fail("a central directory record has zip64 values but no zip64 extra field");
      let q = field + 4;
      if (wide[0]) (size = u64(q)), (q += 8);
      if (wide[1]) (compressedSize = u64(q)), (q += 8);
      if (wide[2]) (local = u64(q)), (q += 8);
      if (startDisk === 0xffff) startDisk = u32(q);
    }
    if (startDisk !== 0) return fail("an entry names another disk");
    if (local + 30 > directoryOffset) return fail("an entry's local header is not among the entries");
    if (u32(local) !== LOCAL) return fail("an entry's local header has no signature");
    const localNameLength = u16(local + 26);
    const localExtraLength = u16(local + 28);
    if (localNameLength !== nameLength || !nameBytes.every((b, k) => bytes[local + 30 + k] === b)) {
      return fail("an entry's local header names another file than its directory record");
    }
    if (u16(local + 6) !== flags) return fail("an entry's local header has other flags than its directory record");
    if (u16(local + 8) !== method) return fail("an entry's local header gives another compression method than its directory record");
    // The local header's CRC and sizes, a size of 0xFFFFFFFF read from its zip64 extra field.
    let localCompressed = u32(local + 18);
    let localSize = u32(local + 22);
    if (localCompressed === 0xffffffff || localSize === 0xffffffff) {
      const field = zip64Field(local + 30 + localNameLength, localExtraLength);
      if (field === "malformed" || field === "two" || field === undefined || u16(field + 2) < 16) {
        return fail("an entry's local header has zip64 sizes but no single zip64 extra field");
      }
      if (localSize === 0xffffffff) localSize = u64(field + 4);
      if (localCompressed === 0xffffffff) localCompressed = u64(field + 12);
    }
    const localCrc = u32(local + 14);
    const descriptor = (flags & DESCRIPTOR_FLAG) !== 0;
    // With a data descriptor the local header may hold zeros, or the same values.
    const same = (v: number, expected: number) => v === expected || (descriptor && v === 0);
    if (!same(localCrc, crc) || !same(localCompressed, compressedSize) || !same(localSize, size)) {
      return fail("an entry's local header gives another CRC or size than its directory record");
    }
    if (method === 0 && compressedSize !== size) return fail("a stored entry gives two sizes");
    const dataStart = local + 30 + localNameLength + localExtraLength;
    const dataEnd = dataStart + compressedSize;
    if (dataEnd > directoryOffset) return fail("an entry's data runs into the central directory");
    // A descriptor with or without its signature, with 4- or 8-byte sizes: each form whose
    // values are the directory record's.
    const ends: number[] = [];
    if (!descriptor) ends.push(dataEnd);
    else {
      for (const signed of [true, false]) {
        if (signed && (dataEnd + 4 > directoryOffset || u32(dataEnd) !== DESCRIPTOR)) continue;
        const at = dataEnd + (signed ? 4 : 0);
        for (const width of [4, 8]) {
          const stop = at + 4 + 2 * width;
          if (stop > directoryOffset) continue;
          const read = width === 4 ? u32 : u64;
          if (u32(at) === crc && read(at + 4) === compressedSize && read(at + 4 + width) === size) ends.push(stop);
        }
      }
      if (ends.length === 0) return fail("an entry's data descriptor gives another CRC or size than its directory record");
    }
    entries.push({ name, method, compressedSize, size, dataStart, crc });
    spans.push({ local, dataStart, dataEnd, ends });
    p = next;
  }
  if (p !== directoryEnd) return fail("its central directory holds more records than its entry count");

  // Every byte before the directory belongs to one entry, in the order of their offsets.
  const order = [...spans].sort((x, y) => x.local - y.local);
  if (order[0].local !== 0) return fail("its zip does not start with its first entry");
  for (let i = 0; i < order.length; i++) {
    const nextStart = i + 1 < order.length ? order[i + 1].local : directoryOffset;
    if (!order[i].ends.includes(nextStart)) return fail("its zip has bytes between its entries that no entry accounts for");
  }

  // Another end record signature is no rival inside an entry's data or inside the directory,
  // unless its comment, with up to MAX_TRAILING bytes after it, reaches the end of the file: a
  // reader that wants the comment to end exactly at the end of the file, or that takes the
  // first record that ends there, could take that one, whatever bytes follow it.
  for (let q = bytes.indexOf(0x50); q !== -1 && q + 4 <= len; q = bytes.indexOf(0x50, q + 1)) {
    if (q === end || u32(q) !== END) continue;
    if (q > end) return fail("its zip has another end of central directory record in its comment or after it");
    if (q + 22 <= len) {
      const short = len - (q + 22 + u16(q + 20));
      if (short >= 0 && short <= MAX_TRAILING) return fail("its zip has another end of central directory record whose comment reaches the end of the file");
    }
    if (q >= directoryOffset && q + 4 <= directoryEnd) continue;
    // The last entry starting at or before q.
    let lo = 0;
    let hi = order.length - 1;
    while (lo < hi) {
      const mid = (lo + hi + 1) >> 1;
      if (order[mid].local <= q) lo = mid;
      else hi = mid - 1;
    }
    const span = order[lo];
    if (!(q >= span.dataStart && q + 4 <= span.dataEnd)) return fail("its zip has another end of central directory record outside its entries' data");
  }
  return { entries };

  /** The one zip64 extra field among the extra fields of `length` bytes at `start`, "two", "malformed", or undefined. */
  function zip64Field(start: number, length: number): number | "two" | "malformed" | undefined {
    let field: number | undefined;
    const stop = start + length;
    for (let q = start; q < stop; ) {
      if (q + 4 > stop || q + 4 + u16(q + 2) > stop) return "malformed";
      if (u16(q) === 1) {
        if (field !== undefined) return "two";
        field = q;
      }
      q += 4 + u16(q + 2);
    }
    return field;
  }
}

/**
 * The data of one entry. Throws for a method other than stored or deflated, and for a
 * deflated entry that does not hold exactly the size its record declares: fflate's
 * unzipSync cuts such an entry at that size without an error, so this check could read
 * less of a part than PowerPoint does. The caller caps `entry.size` first.
 */
export function entryData(bytes: Uint8Array, entry: ZipEntry): Uint8Array {
  const data = bytes.subarray(entry.dataStart, entry.dataStart + entry.compressedSize);
  if (entry.method === 0) {
    if (crc32(data) !== entry.crc) throw new Error("an entry's data does not match its CRC-32");
    return data.slice();
  }
  if (entry.method !== 8) throw new Error(`unknown compression method ${entry.method}`);
  // One byte more than declared: a stream that fills it holds more than its record says.
  const out = inflateSync(data, { out: new Uint8Array(entry.size + 1) });
  if (out.length !== entry.size) throw new Error("an entry does not hold the size its record declares");
  if (crc32(out) !== entry.crc) throw new Error("an entry's data does not match its CRC-32");
  return out;
}
