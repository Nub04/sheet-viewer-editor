// A small reader and writer for the zip container of an .xlsx/.xlsm. Parts
// are inflated only when asked for, and a rewrite copies every unchanged
// entry's compressed bytes as they are, so a save deflates only the parts it
// changed. Uses Node's zlib (the extension host always has it).
//
// Anything unusual (zip64, encryption, split archives, methods other than
// stored and deflate, inconsistent headers) throws ZipFormatError, and the
// caller falls back to a slower path that does not depend on this reader.
import * as zlib from "zlib";

export class ZipFormatError extends Error {
  constructor(message: string) {
    super(message);
    this.name = "ZipFormatError";
  }
}

interface Entry {
  name: string;
  /** Name bytes exactly as stored. */
  nameBytes: Uint8Array;
  flags: number;
  method: number;
  time: number;
  date: number;
  crc: number;
  compressedSize: number;
  size: number;
  /** Offset of the compressed data (just after the local header). */
  dataOffset: number;
  externalAttrs: number;
  versionMadeBy: number;
}

const SIG_LOCAL = 0x04034b50;
const SIG_CENTRAL = 0x02014b50;
const SIG_END = 0x06054b50;
const SIG_END64_LOCATOR = 0x07064b50;

/** Largest part this reader inflates; a JS string cannot hold more anyway. */
const MAX_PART_BYTES = 1 << 30;

let crcTable: Int32Array | undefined;

/** CRC-32 of the bytes, as zip stores it. */
export function crc32(data: Uint8Array): number {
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
  const table = crcTable;
  let c = -1;
  for (let i = 0; i < data.length; i++) c = table[(c ^ data[i]) & 255] ^ (c >>> 8);
  return ~c >>> 0;
}

function decodeName(bytes: Uint8Array, utf8: boolean): string {
  if (utf8) return new TextDecoder("utf-8").decode(bytes);
  let s = "";
  for (const b of bytes) s += String.fromCharCode(b);
  return s;
}

export class ZipPackage {
  private readonly entries: Entry[] = [];
  private readonly byName = new Map<string, Entry>();

  private constructor(readonly bytes: Uint8Array) {}

  /** Read the central directory. Throws ZipFormatError for anything this reader does not handle. */
  static open(bytes: Uint8Array): ZipPackage {
    const pkg = new ZipPackage(bytes);
    pkg.readDirectory();
    return pkg;
  }

  private readDirectory(): void {
    const buf = this.bytes;
    const view = new DataView(buf.buffer, buf.byteOffset, buf.byteLength);
    // The end record is the last 22 bytes plus a comment of up to 64 KB.
    let end = -1;
    for (let i = buf.length - 22; i >= Math.max(0, buf.length - 22 - 0xffff); i--) {
      if (view.getUint32(i, true) === SIG_END && i + 22 + view.getUint16(i + 20, true) === buf.length) {
        end = i;
        break;
      }
    }
    if (end < 0) throw new ZipFormatError("no end of central directory");
    if (end >= 20 && view.getUint32(end - 20, true) === SIG_END64_LOCATOR) throw new ZipFormatError("zip64");
    const disk = view.getUint16(end + 4, true);
    const cdDisk = view.getUint16(end + 6, true);
    const count = view.getUint16(end + 10, true);
    const cdSize = view.getUint32(end + 12, true);
    const cdOffset = view.getUint32(end + 16, true);
    if (disk !== 0 || cdDisk !== 0 || view.getUint16(end + 8, true) !== count) throw new ZipFormatError("split archive");
    if (count === 0xffff || cdOffset === 0xffffffff || cdSize === 0xffffffff) throw new ZipFormatError("zip64");
    if (cdOffset + cdSize > end) throw new ZipFormatError("central directory out of bounds");

    let p = cdOffset;
    for (let i = 0; i < count; i++) {
      if (p + 46 > end || view.getUint32(p, true) !== SIG_CENTRAL) throw new ZipFormatError("bad central directory");
      const flags = view.getUint16(p + 8, true);
      const method = view.getUint16(p + 10, true);
      const compressedSize = view.getUint32(p + 20, true);
      const size = view.getUint32(p + 24, true);
      const nameLen = view.getUint16(p + 28, true);
      const extraLen = view.getUint16(p + 30, true);
      const commentLen = view.getUint16(p + 32, true);
      const localOffset = view.getUint32(p + 42, true);
      if (flags & 0x41) throw new ZipFormatError("encrypted entry");
      if (method !== 0 && method !== 8) throw new ZipFormatError("unsupported compression method");
      if (compressedSize === 0xffffffff || size === 0xffffffff || localOffset === 0xffffffff) throw new ZipFormatError("zip64");
      const nameBytes = buf.subarray(p + 46, p + 46 + nameLen);
      const name = decodeName(nameBytes, (flags & 0x800) !== 0);
      if (localOffset + 30 > cdOffset || view.getUint32(localOffset, true) !== SIG_LOCAL) {
        throw new ZipFormatError("bad local header");
      }
      const localName = view.getUint16(localOffset + 26, true);
      const localExtra = view.getUint16(localOffset + 28, true);
      const dataOffset = localOffset + 30 + localName + localExtra;
      if (dataOffset + compressedSize > cdOffset) throw new ZipFormatError("entry data out of bounds");
      if (this.byName.has(name)) throw new ZipFormatError("duplicate entry name");
      const entry: Entry = {
        name,
        nameBytes,
        flags,
        method,
        time: view.getUint16(p + 12, true),
        date: view.getUint16(p + 14, true),
        crc: view.getUint32(p + 16, true),
        compressedSize,
        size,
        dataOffset,
        externalAttrs: view.getUint32(p + 38, true),
        versionMadeBy: view.getUint16(p + 4, true),
      };
      this.entries.push(entry);
      this.byName.set(name, entry);
      p += 46 + nameLen + extraLen + commentLen;
    }
  }

  names(): string[] {
    return this.entries.map((e) => e.name);
  }

  has(name: string): boolean {
    return this.byName.has(name);
  }

  /** The inflated bytes of one entry, or undefined when there is no such entry. */
  read(name: string): Uint8Array | undefined {
    const e = this.byName.get(name);
    if (!e) return undefined;
    const raw = this.bytes.subarray(e.dataOffset, e.dataOffset + e.compressedSize);
    if (e.method === 0) {
      if (e.size !== e.compressedSize) throw new ZipFormatError("stored entry size mismatch");
      return raw;
    }
    if (e.size > MAX_PART_BYTES) throw new ZipFormatError("entry is too large");
    let out: Uint8Array;
    try {
      out = zlib.inflateRawSync(raw, { maxOutputLength: e.size + 1 } as zlib.ZlibOptions);
    } catch {
      throw new ZipFormatError("entry does not inflate");
    }
    if (out.length !== e.size) throw new ZipFormatError("entry size mismatch");
    return out;
  }

  /**
   * A new package: entries in `changed` get the new bytes (null removes the
   * entry), every other entry's compressed bytes are copied unchanged, and
   * the entry order is kept. Data descriptors are folded into the headers.
   */
  write(changed: Map<string, Uint8Array | null>, level: number): Uint8Array {
    for (const name of changed.keys()) {
      if (!this.byName.has(name) && changed.get(name) !== null) throw new ZipFormatError("cannot add a new entry");
    }
    const locals: Uint8Array[] = [];
    const centrals: Uint8Array[] = [];
    let offset = 0;
    for (const e of this.entries) {
      const replacement = changed.get(e.name);
      if (replacement === null) continue;
      let data: Uint8Array;
      let method = e.method;
      let crc = e.crc;
      let size = e.size;
      if (replacement) {
        data = zlib.deflateRawSync(replacement, { level });
        method = 8;
        crc = crc32(replacement);
        size = replacement.length;
      } else {
        data = this.bytes.subarray(e.dataOffset, e.dataOffset + e.compressedSize);
      }
      // Keep only the UTF-8 name flag; bit 3 (data descriptor) is folded in and
      // the deflate option bits describe a stream this writer may have replaced.
      const flags = e.flags & 0x800;
      const nameLen = e.nameBytes.length;

      const local = new Uint8Array(30 + nameLen);
      const lv = new DataView(local.buffer);
      lv.setUint32(0, SIG_LOCAL, true);
      lv.setUint16(4, 20, true);
      lv.setUint16(6, flags, true);
      lv.setUint16(8, method, true);
      lv.setUint16(10, e.time, true);
      lv.setUint16(12, e.date, true);
      lv.setUint32(14, crc, true);
      lv.setUint32(18, data.length, true);
      lv.setUint32(22, size, true);
      lv.setUint16(26, nameLen, true);
      local.set(e.nameBytes, 30);

      const central = new Uint8Array(46 + nameLen);
      const cv = new DataView(central.buffer);
      cv.setUint32(0, SIG_CENTRAL, true);
      cv.setUint16(4, e.versionMadeBy, true);
      cv.setUint16(6, 20, true);
      cv.setUint16(8, flags, true);
      cv.setUint16(10, method, true);
      cv.setUint16(12, e.time, true);
      cv.setUint16(14, e.date, true);
      cv.setUint32(16, crc, true);
      cv.setUint32(20, data.length, true);
      cv.setUint32(24, size, true);
      cv.setUint16(28, nameLen, true);
      cv.setUint32(38, e.externalAttrs, true);
      cv.setUint32(42, offset, true);
      central.set(e.nameBytes, 46);

      locals.push(local, data);
      centrals.push(central);
      offset += local.length + data.length;
      if (offset > 0xfffffffe) throw new ZipFormatError("package would need zip64");
    }
    const cdSize = centrals.reduce((n, c) => n + c.length, 0);
    const out = new Uint8Array(offset + cdSize + 22);
    let p = 0;
    for (const chunk of locals) {
      out.set(chunk, p);
      p += chunk.length;
    }
    for (const chunk of centrals) {
      out.set(chunk, p);
      p += chunk.length;
    }
    const ev = new DataView(out.buffer, p, 22);
    ev.setUint32(0, SIG_END, true);
    ev.setUint16(8, centrals.length, true);
    ev.setUint16(10, centrals.length, true);
    ev.setUint32(12, cdSize, true);
    ev.setUint32(16, offset, true);
    return out;
  }
}
