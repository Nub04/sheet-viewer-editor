// Size limits for files opened in the grid. Each is far above what a real file
// reaches, and stops a small crafted file from making the extension host build
// something huge (security review of 2026-12-06, finding 2).

/**
 * Most cells (rows times columns) one sheet or .mat variable shows in the grid. Excel's own
 * sheet holds 17 billion, and a 1.4 KB .xlsx can claim all of them; a sheet with real data
 * in this many cells is already too big for SheetJS to read in the extension host.
 */
export const MAX_SHEET_CELLS = 20_000_000;

/** Most bytes one compressed .mat element may unpack to. */
export const MAX_MAT_ELEMENT_BYTES = 512 * 1024 * 1024;

/** "20,000,000": a count as the messages show it. */
export function countText(n: number): string {
  return String(n).replace(/\B(?=(\d{3})+$)/g, ",");
}
