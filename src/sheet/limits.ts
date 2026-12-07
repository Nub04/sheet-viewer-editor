// Size limits for files opened in the grid. They stop a small crafted file from making
// the extension host build something huge (security review of 2026-12-06, finding 2).

/**
 * Most cells one sheet or .mat variable shows in the grid: the rows times the columns of the
 * box its cells span, which is what the grid holds (a full one measured about 165 MB). Excel's
 * own sheet holds 17 billion, and a 1.4 KB .xlsx can claim all of them. A real sheet can reach
 * this by accident: a stray value in the last row of a sheet 20 columns wide spans 20,971,520,
 * and that sheet opens with its first 1,000,000 rows and cannot be saved. Reading 1,000,000
 * real cells took 3.5 s; a sheet of 20,000,000 real cells was not tried.
 */
export const MAX_SHEET_CELLS = 20_000_000;

/** Most bytes one compressed .mat element may unpack to. */
export const MAX_MAT_ELEMENT_BYTES = 512 * 1024 * 1024;

/**
 * The heap limit, in MB, of the child process that reads a workbook with SheetJS (.xlsx,
 * .xlsm, .xlsb, .xls, .ods, and the package of an .xlsx/.xlsm backup): half of the memory
 * free when the read starts (os.freemem()), but at least READ_HEAP_MIN_MB and at most
 * READ_HEAP_MAX_MB. So a file that needs more than half of what is free is refused, with a
 * message that says so, before it pushes the machine into swap.
 *
 * SheetJS can build far more than a file holds: it copies a shared formula's text, shifted,
 * into every cell the formula covers, so a 1.57 MB .xls reached 635 MB. The read runs in its
 * own process with this limit, and the file is refused when the limit is reached; the
 * extension host keeps running and does not grow. Measured on Node 26, on a machine with
 * 16 GB, with the reader in a worker thread of the same limit: a sheet of 1,000,000 rows of
 * one shared formula opened with 768 MB and not with 512 MB; one of 1,000,000 rows of four
 * columns (two numbers, a shared formula, text) with 1,280 MB and not with 1,024 MB; and one
 * of 880,000 rows of twenty columns of numbers, 17,600,000 cells, the largest whose sheet
 * fits in MAX_WORKBOOK_PART_BYTES, with 2,048 MB and not with 1,536 MB. With 3 GB free the
 * limit is 1,536 MB, so that last sheet is refused there, as needing more memory than is free.
 */
export const READ_HEAP_MAX_MB = 3072;
export const READ_HEAP_MIN_MB = 1024;

/**
 * The most milliseconds that child may take, from its start to the model it sends back. The
 * three sheets above took 14 s, 22 s and 29 s on the same machine. A file that keeps SheetJS
 * busy with little memory (8 KB of shared formulas at cell references far outside the grid
 * held it for 172 s) is refused at this limit instead.
 */
export const READ_TIME_MS = 120_000;

/**
 * Most bytes one part of a workbook's zip may unpack to, by what its zip entry declares,
 * before SheetJS reads it. SheetJS unpacks every part into memory outside the heap, which
 * READ_HEAP_MAX_MB does not cover. A sheet of 880,000 rows of twenty columns of numbers is a
 * 525 MB part.
 */
export const MAX_WORKBOOK_PART_BYTES = 512 * 1024 * 1024;

/** Most bytes all the parts of a workbook's zip together may unpack to, by the same count. */
export const MAX_WORKBOOK_UNPACKED_BYTES = 1024 * 1024 * 1024;

/** "20,000,000": a count as the messages show it. */
export function countText(n: number): string {
  return String(n).replace(/\B(?=(\d{3})+$)/g, ",");
}
