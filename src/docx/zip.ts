// Replaces entries of a .docx (a zip) without touching the others: every
// unchanged entry's local header and compressed bytes are copied as they are,
// and only the replaced entries are deflated. A one-paragraph save of a file
// with large pictures then costs one deflate of word/document.xml instead of
// an inflate and deflate of the whole package.
//
// Anything unusual (zip64, encryption, split archives, data before or between
// entries that cannot be accounted for) returns undefined, and the caller
// falls back to a full unzip and zip.
import * as zlib from "zlib";

const SIG_LOCAL = 0x04034b50;
const SIG_CENTRAL = 0x02014b50;
const SIG_END = 0x06054b50;
const FLAG_ENCRYPTED = 0x0001;
const FLAG_UTF8 = 0x0800;

let crcTable: Int32Array | undefined;

/** CRC-32 as zip uses it. */
export function crc32(data: Uint8Array): number {
  // Node 20.15+ has a native one, many times faster; the table below is the fallback.
  const native = (zlib as unknown as { crc32?: (d: Uint8Array) => number }).crc32;
  if (typeof native === "function") return native(data) >>> 0;
  if (!crcTable) {
    crcTable = new Int32Array(256);
    for (let n = 0; n < 256; n++) {
      let c = n;
      for (let k = 0; k < 8; k++) c = c & 1 ? 0xedb88320 ^ (c >>> 1) : c >>> 1;
      crcTable[n] = c;
    }
  }
  let crc = -1;
  for (let i = 0; i < data.length; i++) crc = crcTable[(crc ^ data[i]) & 0xff] ^ (crc >>> 8);
  return (crc ^ -1) >>> 0;
}

interface CentralEntry {
  /** Offset of the central directory record. */
  record: number;
  /** Length of the central directory record. */
  recordLength: number;
  name: string;
  flags: number;
  localOffset: number;
}

/** Finds the end of central directory record, or -1. */
function findEnd(bytes: Uint8Array, view: DataView): number {
  const lowest = Math.max(0, bytes.length - 22 - 0xffff);
  for (let at = bytes.length - 22; at >= lowest; at--) {
    if (view.getUint32(at, true) === SIG_END && at + 22 + view.getUint16(at + 20, true) === bytes.length) return at;
  }
  return -1;
}

/**
 * True when the bytes end with a zip end-of-central-directory record. A file
 * that a write cut short does not, so this tells a partial write from a
 * complete package.
 */
export function isCompleteZip(bytes: Uint8Array): boolean {
  return bytes.length >= 22 && findEnd(bytes, new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength)) >= 0;
}

/**
 * The archive with each named entry's content replaced, or undefined when the
 * archive is not one this function handles (the caller then rebuilds it).
 * Every replaced name must already exist in the archive, once: of two copies the
 * reader shows one, and writing the edit into both would replace the other's own
 * content. A Map, since an entry may be named like an Object.prototype member
 * ("constructor", "__proto__").
 */
export function replaceEntries(bytes: Uint8Array, replacements: ReadonlyMap<string, Uint8Array>): Uint8Array | undefined {
  const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
  if (bytes.length < 22) return undefined;
  const end = findEnd(bytes, view);
  if (end < 0) return undefined;
  const disk = view.getUint16(end + 4, true);
  const cdDisk = view.getUint16(end + 6, true);
  const countHere = view.getUint16(end + 8, true);
  const count = view.getUint16(end + 10, true);
  const cdSize = view.getUint32(end + 12, true);
  const cdOffset = view.getUint32(end + 16, true);
  // Split archives and zip64 (marked by all-ones fields) are left to the fallback.
  if (disk !== 0 || cdDisk !== 0 || countHere !== count || count === 0xffff || cdSize === 0xffffffff || cdOffset === 0xffffffff) {
    return undefined;
  }
  if (cdOffset + cdSize !== end) return undefined;

  const decoder = new TextDecoder();
  const entries: CentralEntry[] = [];
  let at = cdOffset;
  for (let k = 0; k < count; k++) {
    if (at + 46 > end || view.getUint32(at, true) !== SIG_CENTRAL) return undefined;
    const flags = view.getUint16(at + 8, true);
    const nameLength = view.getUint16(at + 28, true);
    const recordLength = 46 + nameLength + view.getUint16(at + 30, true) + view.getUint16(at + 32, true);
    const localOffset = view.getUint32(at + 42, true);
    if (flags & FLAG_ENCRYPTED || at + recordLength > end) return undefined;
    // All-ones sizes or offset mean the real values are in a zip64 extra field.
    if (view.getUint32(at + 20, true) === 0xffffffff || view.getUint32(at + 24, true) === 0xffffffff || localOffset === 0xffffffff) {
      return undefined;
    }
    if (view.getUint16(at + 34, true) !== 0) return undefined; // entry on another disk
    entries.push({ record: at, recordLength, name: decoder.decode(bytes.subarray(at + 46, at + 46 + nameLength)), flags, localOffset });
    at += recordLength;
  }
  if (at !== end) return undefined;
  for (const name of replacements.keys()) {
    let copies = 0;
    for (const e of entries) if (e.name === name) copies++;
    if (copies !== 1) return undefined;
  }

  // Each entry's stored bytes run from its local header to the next local
  // header (or the central directory). That span includes any data descriptor.
  const byOffset = [...entries].sort((a, b) => a.localOffset - b.localOffset);
  const spanEnd = new Map<CentralEntry, number>();
  for (let k = 0; k < byOffset.length; k++) {
    const e = byOffset[k];
    const next = k + 1 < byOffset.length ? byOffset[k + 1].localOffset : cdOffset;
    if (next <= e.localOffset || e.localOffset + 30 > next || view.getUint32(e.localOffset, true) !== SIG_LOCAL) return undefined;
    spanEnd.set(e, next);
  }
  const prefixEnd = byOffset.length > 0 ? byOffset[0].localOffset : cdOffset;

  // New local entries for the replaced names.
  const fresh = new Map<CentralEntry, { header: Uint8Array; data: Uint8Array; crc: number; size: number }>();
  for (const e of entries) {
    const content = replacements.get(e.name);
    if (!content) continue;
    const data = zlib.deflateRawSync(content, { level: 6 });
    const crc = crc32(content);
    const nameBytes = bytes.subarray(e.record + 46, e.record + 46 + view.getUint16(e.record + 28, true));
    const header = new Uint8Array(30 + nameBytes.length);
    const h = new DataView(header.buffer);
    h.setUint32(0, SIG_LOCAL, true);
    h.setUint16(4, 20, true);
    h.setUint16(6, e.flags & FLAG_UTF8, true); // the same flags go into the central record
    h.setUint16(8, 8, true);
    h.setUint16(10, view.getUint16(e.record + 12, true), true); // time
    h.setUint16(12, view.getUint16(e.record + 14, true), true); // date
    h.setUint32(14, crc, true);
    h.setUint32(18, data.length, true);
    h.setUint32(22, content.length, true);
    h.setUint16(26, nameBytes.length, true);
    h.setUint16(28, 0, true);
    header.set(nameBytes, 30);
    fresh.set(e, { header, data, crc, size: content.length });
  }

  // Output size, so everything is written into one buffer.
  let total = prefixEnd + cdSize + (bytes.length - end);
  for (const e of byOffset) {
    const f = fresh.get(e);
    total += f ? f.header.length + f.data.length : spanEnd.get(e)! - e.localOffset;
  }
  if (total > 0xffffffff) return undefined;
  const out = new Uint8Array(total);
  const outView = new DataView(out.buffer);
  out.set(bytes.subarray(0, prefixEnd), 0);
  let pos = prefixEnd;
  const newOffset = new Map<CentralEntry, number>();
  for (const e of byOffset) {
    newOffset.set(e, pos);
    const f = fresh.get(e);
    if (f) {
      out.set(f.header, pos);
      out.set(f.data, pos + f.header.length);
      pos += f.header.length + f.data.length;
    } else {
      const span = bytes.subarray(e.localOffset, spanEnd.get(e)!);
      out.set(span, pos);
      pos += span.length;
    }
  }

  // Central directory in its original order, with offsets (and for replaced entries, sizes) updated.
  const newCdOffset = pos;
  for (const e of entries) {
    out.set(bytes.subarray(e.record, e.record + e.recordLength), pos);
    outView.setUint32(pos + 42, newOffset.get(e)!, true);
    const f = fresh.get(e);
    if (f) {
      outView.setUint16(pos + 6, 20, true);
      outView.setUint16(pos + 8, e.flags & FLAG_UTF8, true);
      outView.setUint16(pos + 10, 8, true);
      outView.setUint32(pos + 16, f.crc, true);
      outView.setUint32(pos + 20, f.data.length, true);
      outView.setUint32(pos + 24, f.size, true);
    }
    pos += e.recordLength;
  }
  out.set(bytes.subarray(end), pos);
  outView.setUint32(pos + 16, newCdOffset, true);
  return out;
}
