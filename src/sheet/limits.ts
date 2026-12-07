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

/** "20,000,000": a count as the messages show it. */
export function countText(n: number): string {
  return String(n).replace(/\B(?=(\d{3})+$)/g, ",");
}
