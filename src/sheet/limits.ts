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
 * a sheet over MAX_SHEET_CELLS does. With READ_REPLY_MB it bounds what a file of short cells
 * and text can make the extension host hold, which before only the reader's heap limit
 * bounded: a workbook of two sheets of short cells opened with 27,000,000 of them. Formula
 * cells cost the host more, and MAX_WORKBOOK_FORMULAS bounds them; empty rows cost more than
 * short cells, and MAX_WORKBOOK_ROWS bounds them.
 */
export const MAX_WORKBOOK_CELLS = 20_000_000;

/**
 * Most rows all the sheets of one workbook show in the grid together, counted in the reader as
 * the cells are, and filled the same way: the sheet that passes it shows its first rows, the
 * sheets after it none, and the workbook is read-only. The cell caps count a row as its width,
 * so before this a file of one cell at the last row of 20 sheets made the host hold 20,000,000
 * empty rows (about 2,560 MB, from the 128 MB measured for each full sheet). It is two of Excel's sheets of 1,048,576 rows; the largest real
 * workbook of the test corpus has 65,536 rows in all, 32 times fewer. Measured figures at the
 * bound are in the readme ("Bounds on what a file can make the extension host hold").
 */
export const MAX_WORKBOOK_ROWS = 2_097_152;

/**
 * Most formula cells, and most characters of formula text, all the sheets of one workbook show
 * together, counted in the reader; each formula cell also counts as FORMULA_CELL_WEIGHT cells
 * against MAX_WORKBOOK_CELLS. The sheet whose formulas pass one of these shows the rows before
 * the row that passes it, each sheet after it shows what is left of the bounds (one without
 * formulas shows as long as cells and rows are left), and the workbook is read-only. A formula cell costs the host far more than a short cell: its
 * text, its cached value and its formula text are kept, so before this only the reader's heap
 * limit bounded them, and 4,000,000 rows of a short shared formula raised the host's peak by
 * 2,590 MB and stopped it for 18 s. The count bounds the host's cost per cell; the text bounds
 * long formulas and the grid's message, which carries each formula twice. 1,000,000 rows of one
 * formula open in full. The largest real workbook of the test corpus has 16,702 formulas.
 */
export const MAX_WORKBOOK_FORMULAS = 1_048_576;
export const MAX_FORMULA_CHARS = 100_000_000;

/**
 * What one formula cell counts against MAX_SHEET_CELLS and MAX_WORKBOOK_CELLS: its place in the
 * grid and this many more less one. In memory a formula cell costs the host about as much as
 * twelve short cells (its text, its cached value and its formula text), so formulas and short
 * cells together cost no more memory than the worst file of short cells. Not time: through the
 * host's whole open path 1,048,576 rows of a number and a formula (13,600,000 cells by this
 * count) stopped it for 7.6 s, 17,600,000 short cells for 2.3 s. 1,000,000 rows of a number and
 * a formula count 13,000,000 cells and open in full.
 */
export const FORMULA_CELL_WEIGHT = 12;

/**
 * Most defined names a workbook opens with. Past it the first ones are kept and the workbook is
 * read-only, since a save would drop the rest. The largest real workbook of the test corpus
 * has 5,529.
 */
export const MAX_DEFINED_NAMES = 100_000;

/**
 * Most sheets a workbook the reader sends back may have; one with more is refused as an answer
 * that could not be read. Excel limits the sheets of a workbook only by the memory it has, and
 * SheetJS sets no limit, so this is a number no real workbook reaches. It bounds what the host
 * walks before it takes an answer in: each sheet costs a few checks, and the cell caps above do
 * not count a sheet with no cells. 65,535 empty sheets are taken in well under a second.
 */
export const MAX_WORKBOOK_SHEETS = 65_535;

/**
 * The longest part name, sheet name of the package layout, or layout message the host takes
 * from the reader. A workbook whose layout holds a longer one (it can be written so; Excel
 * itself keeps sheet names to 31 characters) opens without its layout, so a save that changes
 * it rebuilds it from its cells and says so.
 */
export const MAX_PART_NAME = 4096;

/** Most bytes one compressed .mat element may unpack to. */
export const MAX_MAT_ELEMENT_BYTES = 512 * 1024 * 1024;

/**
 * Most bytes all the compressed elements of one .mat file may unpack to together. Without it a
 * file of many elements, each under MAX_MAT_ELEMENT_BYTES, unpacked all of them, so the time
 * grew with the file's length; past it the rest of the file's compressed elements are not read,
 * and are kept as they are.
 */
export const MAX_MAT_FILE_INFLATE_BYTES = 1024 * 1024 * 1024;

/**
 * Most variables read from one .mat file: each is a sheet, and a workbook holds at most
 * MAX_WORKBOOK_SHEETS. A file of tiny variables could otherwise hold millions, each made a sheet.
 * With more, the first MAX_MAT_VARIABLES - 1 are read and a last sheet says how many are not; those
 * are kept as they are, and saved back unchanged.
 */
export const MAX_MAT_VARIABLES = 65_535;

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
 * extension host keeps running, and holds only what it is sent of a file that opens (see
 * READ_REPLY_MB). Measured on Node 26, on a machine with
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
 * columns of numbers), so this is 2.1 times the largest. Measured with the answer in parts
 * (see readProcess.ts), through the editor on Node 26: a model just under it (26,000 cells of
 * distinct 10,000-character texts, a 260,451,774-byte answer) raised the host's peak by 641 to
 * 676 MB while it was taken in, which stopped the host for 382 to 431 ms, and the open file held
 * 255 MB.
 *
 * This limit bounds text, not the number of cells, and the host's cost is mostly per cell.
 * MAX_WORKBOOK_CELLS bounds the cells. Measured with the heap limit at 3,072 MB, as the
 * host's peak growth, what the open file kept (heap and external, its own bytes included)
 * and the longest the host stopped: 20,000,000 short cells (a 23 MB file) 1,196 MB, 888 MB
 * and 1.6 s; 19,900,000 short cells and 100,000 texts of 1,190 characters, just under this
 * limit, 1,466 MB, 1,012 MB and 1.7 s (with 1,230 characters, refused here). Formula cells cost
 * more; MAX_WORKBOOK_FORMULAS and MAX_FORMULA_CHARS bound them. Before those, only the heap
 * limit did: 4,000,000 rows of a short shared formula (an 18 MB file) 2,590 MB, 1,366 MB and
 * 18 s; at MAX_WORKBOOK_FORMULAS, 1,048,576 rows of it 821 MB, 396 MB and 7.6 s through the
 * host's whole open path (taking in the answer, then building, counting and serializing the
 * grid's message). Date cells cost the most for each cell (their values are sent too):
 * 6,000,000 of them, under this limit, 1,914 MB, 830 MB and 3.3 s on that path.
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

/**
 * Most characters of JSON the grid's message (the model sent to the sheet's webview) may take.
 * VS Code turns each message to a webview into one JSON string in the extension host. A model
 * whose cells share one long text is small in the host and its message is not: the test
 * helpers' shared .xls of 50,000 cells of a 7,739-character formula comes to about 781,000,000
 * characters, more than one string can hold (536,870,888); in VS Code the host rose from 207 to
 * 745 MB and the post failed. The message is counted before it is built (see postSize.ts).
 * Measured at a tenth or a twentieth of their size and scaled: 1,000,000 rows of four columns
 * take about 116,000,000 characters, 1,000,000 rows of one formula about 99,000,000, and
 * 20,000,000 short cells about 120,000,000.
 *
 * Why this number: VS Code turns the message into JSON, then posts JSON.stringify([handle,
 * that text]), with a 36-character id for the handle: 43 characters around the text, in which
 * each quote and backslash of the text takes two. So the message's JSON may take at most half
 * of V8's string limit of 536,870,888 characters, less 43. The bound is 1,024 characters
 * under 256 MB: twice it, plus 43, is 536,868,907, 1,981 under that limit. (At 256 MB it was
 * 536,870,955, past it; a message of nothing but quotes and backslashes would reach that, and
 * a reviewer's largest real grid message at that bound came to 536,870,872, 16 under the
 * limit.) The messages still say 256 MB.
 */
export const MAX_POST_CHARS = 256 * 1024 * 1024 - 1024;

/**
 * The writer of .ods, .xls and .xlsb files, in a child process (see writeProcess.ts). The most
 * memory the whole child may use, in MB: it ends itself past this (see workbookWriter.ts).
 */
export const WRITE_MEMORY_MB = 800;
/** The heap limit of the thread in the child that writes, in MB. */
export const WRITE_HEAP_MB = 512;
/**
 * The estimate of the child's memory (see writeEstimateMb), in MB: what it needs before any
 * cell, for each cell with a value, and for each empty cell of each sheet's range (rows times
 * columns, less the cells with a value). A save whose estimate passes WRITE_MEMORY_MB is refused
 * before a child starts. Measured: with rows of four columns (three numbers and a formula), the
 * child's peak was about 120 + 0.0035 MB a cell for .ods, 94 + 0.0093 for .xls and 76 + 0.0116
 * for .xlsb. An empty cell of the range added about 0.0006 MB for .ods (its writer writes every
 * one), nothing measurable for .xls (400,000 and 990,000 empty cells), and about 0.0001 MB for
 * .xlsb. These are a little below, so a save is refused early only when it is clearly over.
 */
export const WRITE_BASE_MB = 60;
export const WRITE_MB_PER_CELL: Readonly<
  Record<"ods" | "xls" | "xlsb", number>
> = { ods: 0.003, xls: 0.009, xlsb: 0.011 };
export const WRITE_MB_PER_EMPTY_CELL: Readonly<
  Record<"ods" | "xls" | "xlsb", number>
> = { ods: 0.0005, xls: 0, xlsb: 0.00008 };
/** The child's time limit: this, and WRITE_TIME_PER_CELL_MS for each cell (the slowest measured was 0.018 ms a cell). */
export const WRITE_TIME_BASE_MS = 30_000;
export const WRITE_TIME_PER_CELL_MS = 0.5;
/** The most MB of a file the child may send back. */
export const WRITE_REPLY_MB = 512;
