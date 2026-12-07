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
 * Most characters of formula text a workbook's shared formulas may expand to. SheetJS
 * copies a shared formula's master text, shifted, into every cell the formula covers while
 * it reads the workbook, so one long master shared to many cells costs its length each time:
 * a 226 KB file reached a 644 MB peak. Each dependent counts the length of its master plus 9
 * characters for each cell reference in it, the most a shift can add (A1 to AVLG2097152).
 * The text of a master counts as stored, entities included. Measured just under the limit,
 * each in a new process: a master of 8,000 characters of text shared to 7,978 cells opened in
 * 0.35 s with a peak 189 MB above the start, and one more cell is refused; a master of 2,667
 * references shared to 1,999 cells in the last rows (the costliest kind per character
 * counted) opened in 2.9 s with a peak 415 MB above the start. A sheet of 1,000,000 rows with
 * one shared formula of 30 characters counts about 48,000,000 and is not refused: it opened
 * in 15.5 s with a peak of 1,181 MB, nearly all of it the million cells, and counting took
 * 0.4 s of that. For 1,000,000 cells with no shared formulas, counting took 0.12 s of a 1.4 s
 * open.
 */
export const MAX_SHARED_FORMULA_CHARS = 64_000_000;

/** Most bytes one part of a workbook's zip may unpack to before Sheet Editor reads it. */
export const MAX_WORKBOOK_PART_BYTES = 512 * 1024 * 1024;

/** "20,000,000": a count as the messages show it. */
export function countText(n: number): string {
  return String(n).replace(/\B(?=(\d{3})+$)/g, ",");
}
