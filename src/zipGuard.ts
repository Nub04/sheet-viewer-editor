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

/** fflate's unzipSync, after checkZipDirectory. */
export function unzipSync(bytes: Uint8Array, opts?: UnzipOptions): Unzipped {
  checkZipDirectory(bytes);
  return fflateUnzipSync(bytes, opts);
}
