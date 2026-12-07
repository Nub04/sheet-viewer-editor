import { inflateSync } from "fflate";

/**
 * The zip layout of a deck, read only when there is one way to read it.
 *
 * Zip readers find the central directory in different ways: from the last end record or the
 * first one that fits, through a zip64 locator always or only for 0xFFFF / 0xFFFFFFFF fields,
 * with offsets from the start of the file or corrected for leading bytes, by the entry count
 * or by the directory size, by the directory records or by walking the local headers. A file
 * built so that two of these give two directories could show this check one set of parts and
 * PowerPoint another. So the PowerPoint path accepts only a layout where all of them agree:
 *
 * - exactly one end record in the bytes readers search (the last 22 + 65,535), and its
 *   comment ends at the end of the file;
 * - with a zip64 locator right before it: a zip64 record where the locator points, ending
 *   where the locator starts, and each 32-bit field 0xFFFF / 0xFFFFFFFF or equal to its
 *   zip64 value; without one, no 0xFFFF / 0xFFFFFFFF fields at all;
 * - the directory ends where the zip64 record (or the end record) starts;
 * - every directory record has its signature, and the entry count fills the directory
 *   exactly; both entry counts agree; nothing names a second disk;
 * - the lowest local header offset is 0, and each local header has its signature and the
 *   same name as its directory record;
 * - entry names are ASCII, or UTF-8 marked as UTF-8 in both headers, with no control
 *   characters (a reader written in C may end a name at a NUL byte);
 * - a stored entry's two sizes are equal (fflate reads one, other readers the other).
 *
 * entryData then reads an entry only when it holds exactly the size its record declares.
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
}

const END = 0x06054b50;
const ZIP64_END = 0x06064b50;
const ZIP64_LOCATOR = 0x07064b50;
const DIRECTORY = 0x02014b50;
const LOCAL = 0x04034b50;
const MAX_COMMENT = 0xffff;
const UTF8_FLAG = 0x800;

const utf8 = new TextDecoder("utf-8", { fatal: true });

/** A name as the directory record gives it, or undefined when readers could decode it differently. */
function entryName(bytes: Uint8Array, flags: number): string | undefined {
  let ascii = true;
  for (const b of bytes) {
    if (b < 0x20 || b === 0x7f) return undefined;
    if (b >= 0x80) ascii = false;
  }
  if (ascii) return String.fromCharCode(...bytes);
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

  let end = -1;
  for (let p = len - 22; p >= Math.max(0, len - 22 - MAX_COMMENT); p--) {
    if (bytes[p] === 0x50 && u32(p) === END) {
      if (end !== -1) return fail("its zip has more than one end of central directory record");
      end = p;
    }
  }
  if (end === -1) return fail("its zip has no end of central directory record");
  if (end + 22 + u16(end + 20) !== len) return fail("its zip comment does not end at the end of the file");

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
  let lowest = Infinity;
  let p = directoryOffset;
  for (let i = 0; i < count; i++) {
    // Bounded by the directory's bytes, not by the count it states.
    if (p + 46 > directoryEnd) return fail("its entry count is more than its central directory holds");
    if (u32(p) !== DIRECTORY) return fail("a central directory record has no signature");
    const flags = u16(p + 8);
    const method = u16(p + 10);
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
    const wide = [size === 0xffffffff, compressedSize === 0xffffffff, local === 0xffffffff];
    if (wide.some(Boolean) || startDisk === 0xffff) {
      if (!zip64) return fail("a central directory record has zip64 values but the zip has no zip64 record");
      // The zip64 extra field holds the 64-bit value of each field that is 0xFFFFFFFF, in this
      // order. Exactly one, so readers that take the first and those that take the last agree.
      let field = -1;
      const extraEnd = p + 46 + nameLength + extraLength;
      for (let q = p + 46 + nameLength; q < extraEnd; ) {
        if (q + 4 > extraEnd || q + 4 + u16(q + 2) > extraEnd) return fail("a central directory record's extra fields are malformed");
        if (u16(q) === 1) {
          if (field !== -1) return fail("a central directory record has two zip64 extra fields");
          field = q;
        }
        q += 4 + u16(q + 2);
      }
      const needed = 8 * wide.filter(Boolean).length + (startDisk === 0xffff ? 4 : 0);
      if (field === -1 || u16(field + 2) < needed) return fail("a central directory record has zip64 values but no zip64 extra field");
      let q = field + 4;
      if (wide[0]) (size = u64(q)), (q += 8);
      if (wide[1]) (compressedSize = u64(q)), (q += 8);
      if (wide[2]) (local = u64(q)), (q += 8);
      if (startDisk === 0xffff) startDisk = u32(q);
    }
    if (startDisk !== 0) return fail("an entry names another disk");
    lowest = Math.min(lowest, local);
    if (local + 30 > directoryOffset) return fail("an entry's local header is not among the entries");
    if (u32(local) !== LOCAL) return fail("an entry's local header has no signature");
    const localNameLength = u16(local + 26);
    if (localNameLength !== nameLength || !nameBytes.every((b, k) => bytes[local + 30 + k] === b)) {
      return fail("an entry's local header names another file than its directory record");
    }
    if (!/^[\x20-\x7e]*$/.test(name) && !(u16(local + 6) & UTF8_FLAG)) return fail("an entry's local header does not mark its name UTF-8");
    if (method === 0 && compressedSize !== size) return fail("a stored entry gives two sizes");
    const dataStart = local + 30 + localNameLength + u16(local + 28);
    if (dataStart + compressedSize > directoryOffset) return fail("an entry's data runs into the central directory");
    entries.push({ name, method, compressedSize, size, dataStart });
    p = next;
  }
  if (p !== directoryEnd) return fail("its central directory holds more records than its entry count");
  if (lowest !== 0) return fail("its zip does not start with its first entry");
  return { entries };
}

/**
 * The data of one entry. Throws for a method other than stored or deflated, and for a
 * deflated entry that does not hold exactly the size its record declares: fflate's
 * unzipSync cuts such an entry at that size without an error, so this check could read
 * less of a part than PowerPoint does. The caller caps `entry.size` first.
 */
export function entryData(bytes: Uint8Array, entry: ZipEntry): Uint8Array {
  const data = bytes.subarray(entry.dataStart, entry.dataStart + entry.compressedSize);
  if (entry.method === 0) return data.slice();
  if (entry.method !== 8) throw new Error(`unknown compression method ${entry.method}`);
  // One byte more than declared: a stream that fills it holds more than its record says.
  const out = inflateSync(data, { out: new Uint8Array(entry.size + 1) });
  if (out.length !== entry.size) throw new Error("an entry does not hold the size its record declares");
  return out;
}
