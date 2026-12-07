// What a workbook's zip may unpack to, checked before SheetJS reads it (fix round 2 of the
// security review of 2026-12-06). SheetJS reads in a child process with a heap limit (see
// READ_HEAP_MAX_MB), but it unpacks every part into buffers outside the heap, which that limit
// does not cover. So the sizes the zip declares are checked first, and are the sizes SheetJS
// unpacks to.
import { inflateSync } from "fflate";
import { checkZipDirectory, sheetJsReading, zipDirectory, type ZipDirectoryEntry } from "../zipGuard";
import { MAX_WORKBOOK_PART_BYTES, MAX_WORKBOOK_UNPACKED_BYTES, countText } from "./limits";

const MB = 1024 * 1024;

/** Whether SheetJS reads `bytes` as a zip: it does when they start with "PK" and two bytes under 9 (xlsx 0.20.3, readSync). */
export function readsAsZip(bytes: Uint8Array): boolean {
  return bytes.length >= 4 && bytes[0] === 0x50 && bytes[1] === 0x4b && bytes[2] < 9 && bytes[3] < 9;
}

/** Whether the deflated entry holds exactly the size its record declares, inflated no further than one byte past it. */
function holdsDeclaredSize(bytes: Uint8Array, entry: ZipDirectoryEntry): boolean {
  const data = bytes.subarray(entry.dataStart, entry.dataStart + entry.compressedSize);
  try {
    return inflateSync(data, { out: new Uint8Array(entry.originalSize + 1) }).length === entry.originalSize;
  } catch {
    return false;
  }
}

/**
 * Throws, before SheetJS reads the zip `bytes`, when its directory is damaged (see
 * checkZipDirectory), when SheetJS's own zip reader would read it differently from the
 * directory (see sheetJsReading), when one part declares more than MAX_WORKBOOK_PART_BYTES or
 * all of them more than MAX_WORKBOOK_UNPACKED_BYTES, or when a part SheetJS would unpack
 * with no size given holds more than it declares. Only those parts are inflated here, one at a
 * time; the others SheetJS cuts at their declared size.
 */
export function checkWorkbookZip(bytes: Uint8Array): void {
  checkZipDirectory(bytes);
  const entries = zipDirectory(bytes);
  const reading = sheetJsReading(bytes, entries);
  if (!reading) throw new Error("This file is damaged: zip readers would find different parts in it.");
  let total = 0;
  for (const entry of entries) {
    if (entry.originalSize > MAX_WORKBOOK_PART_BYTES) {
      throw new Error(`Sheet Editor cannot open this workbook: one of its parts unpacks to more than ${countText(MAX_WORKBOOK_PART_BYTES / MB)} MB.`);
    }
    total += entry.originalSize;
    if (total > MAX_WORKBOOK_UNPACKED_BYTES) {
      throw new Error(`Sheet Editor cannot open this workbook: its parts unpack to more than ${countText(MAX_WORKBOOK_UNPACKED_BYTES / MB)} MB.`);
    }
  }
  entries.forEach((entry, i) => {
    if (reading.unsized[i] && !holdsDeclaredSize(bytes, entry)) {
      throw new Error("This file is damaged: one of its parts does not hold the size its zip entry declares.");
    }
  });
}
