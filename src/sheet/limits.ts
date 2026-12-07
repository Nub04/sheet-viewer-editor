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

/**
 * Most cells all the sheets of one workbook show in the grid together, counted the same way.
 * The sheets are filled in order: a sheet that would take more than the cells left shows its
 * first rows, or nothing when none are left, says so, and makes the workbook read-only, as
 * a sheet over MAX_SHEET_CELLS does. It bounds what one file can make the extension host
 * hold (see READ_REPLY_MB), which before was bounded by the reader's heap alone: a workbook
 * of two sheets of short cells opened with 27,000,000 of them.
 */
export const MAX_WORKBOOK_CELLS = 20_000_000;

/** Most bytes one compressed .mat element may unpack to. */
export const MAX_MAT_ELEMENT_BYTES = 512 * 1024 * 1024;

/**
 * The heap limit, in MB, of the child process that reads a workbook with SheetJS (.xlsx,
 * .xlsm, .xlsb, .xls, .ods, and the package of an .xlsx/.xlsm backup). Its ceiling is a
 * quarter of the machine's memory, at least READ_HEAP_MIN_MB and at most READ_HEAP_MAX_MB.
 * Where the memory available when the read starts can be read, the limit is also no more
 * than half of that, but never under READ_HEAP_MIN_MB: so a file that needs more than half
 * of what is available is refused, with a message that says so, before it pushes the machine
 * into swap. Available memory is read on Windows (os.freemem(), the available physical
 * memory) and on Linux (MemAvailable in /proc/meminfo). It is not read on macOS, where
 * os.freemem() counts only free pages: there the limit is the ceiling, 3,072 MB on a Mac
 * with 16 GB, whatever else runs.
 *
 * SheetJS can build far more than a file holds: it copies a shared formula's text, shifted,
 * into every cell the formula covers, so a 1.57 MB .xls reached 635 MB. The read runs in its
 * own process with this limit, and the file is refused when the limit is reached; the
 * extension host keeps running and does not grow. Measured on Node 26, on a machine with
 * 16 GB, with the reader in a worker thread of the same limit: a sheet of 1,000,000 rows of
 * one shared formula opened with 768 MB and not with 512 MB; one of 1,000,000 rows of four
 * columns (two numbers, a shared formula, text) with 1,280 MB and not with 1,024 MB; and one
 * of 880,000 rows of twenty columns of numbers, 17,600,000 cells, the largest whose sheet
 * fits in MAX_WORKBOOK_PART_BYTES, with 2,048 MB and not with 1,536 MB; in the child process it
 * opened with 2,048 MB and not with 1,900 MB. So that sheet needs a machine with 8,192 MB or
 * more (one sold as 8 GB usually reports a little less) and, on Windows and Linux, 4,096 MB
 * available; with 3 GB available it is refused as needing more memory than is free. With
 * 4 GB the limit is 1,024 MB: the sheet of four columns is refused, the one of one formula
 * opens.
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
 * The most MB the model may take as the child sends it to the extension host, which takes it
 * in at once and then holds it while the file is open. The child's heap limit does not bound
 * the host: a 226 KB file of shared formulas that reads within it holds 430 MB of formula
 * text in its cells. Sent as it was, that was a 1,291 MB reply and a 4,028 MB peak in the
 * host. A model larger than this is refused in the child, before it is sent, and a formula
 * crosses once for its cell, its formula cache and its formula text (see workbook.ts's
 * sentModel). Measured on Node 26: the largest honest sheets send 79 MB (1,000,000 rows of
 * one formula), 109 MB (1,000,000 rows of four columns) and 123 MB (880,000 rows of twenty
 * columns of numbers), so this is 2.1 times the largest. A file built to send just under it
 * (261,000,000 characters) raised the host's peak by 816 to 823 MB while it was taken in,
 * which stopped the host for 430 ms, and the open file held 259 MB of the host's heap.
 *
 * This limit bounds text, not the number of cells, and the host's cost is mostly per cell:
 * short cells cost it about 64 MB of peak and 43 MB of heap per million. The cells are
 * bounded by the child's heap limit: at 3,072 MB, a 33 MB file of 27,000,000 short cells in
 * two sheets opened (the host's peak 1,722 MB higher, 1,168 MB of heap held) and one of
 * 30,000,000 was refused. So a file can raise the host's peak by at most about 1,900 MB and
 * keep at most about 1,300 MB of its heap. Text in short cells counts here too: 20,000,000
 * short cells with 200,000,000 characters of long text was refused at this limit.
 */
export const READ_REPLY_MB = 256;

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
