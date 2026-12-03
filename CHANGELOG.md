# Changelog

## 0.4.2

- **Edit text in Word files.** The Word preview has an **Edit text** button that lists every paragraph in a box. Change the text and choose **Save to file**; styles, tables and images are untouched.

## 0.4.1

- Fix previews (Word and the rest) failing with "Can't find end of central directory" when VS Code hands the webview the file bytes as a plain object instead of a typed array.

## 0.4.0

- **Formulas.** Cells that start with `=` are calculated like Excel: arithmetic
  (`+ - * / ^ & %`), comparisons, cell and range references (`A1`, `$B$2`,
  `A1:C5`, `A:A`), references to other sheets (`Sheet2!A1`, `'My Sheet'!A1`),
  and about 100 functions (SUM, AVERAGE, IF, IFERROR, AND/OR, COUNTIF(S),
  SUMIF(S), VLOOKUP, HLOOKUP, INDEX, MATCH, ROUND, TEXT, LEFT/RIGHT/MID,
  CONCAT, DATE and more). Cells show the result; a **formula bar** above the
  grid shows and edits the formula of the selected cell. Results update as soon
  as any cell they depend on changes. Errors show as `#DIV/0!`, `#NAME?`, etc.
- Existing formulas in `.xlsx`, `.xlsm`, `.xlsb`, `.xls` and `.ods` files are
  loaded as formulas, not frozen values. Saving `.xlsx`, `.xlsm` and `.ods`
  writes the formula together with its result. `.xls` and `.xlsb` save values
  only. A formula the extension does not know keeps the result Excel stored
  until you edit it.
- CSV, TSV and `.mat` are unchanged: a field that starts with `=` stays text.
  Saving a workbook as CSV writes the calculated values.
- Sheets that did not start at A1 keep their position, so references stay right.
- Word previews also open `.docm` and `.dotm`.
- Not yet: references do not adjust when you insert or delete rows or columns,
  and fill-down, array formulas and named ranges are not supported.

## 0.3.0

- Read-only previews for Word (`.docx`, `.dotx`), PowerPoint (`.pptx`, `.pptm`),
  EPUB, TIFF, HEIC/HEIF, PSD, ICNS, fonts (`.ttf`, `.otf`, `.woff`, `.woff2`),
  XMind, and archives (`.zip`, `.jar`, `.vsix`, `.apk`, `.tar`, `.tar.gz`,
  `.tgz`, `.7z`, `.rar`), with extraction for archives.
- `.ods` opens and saves in the grid.
- The grid draws only the visible cells, so large files scroll smoothly. It also
  has range selection, copy and paste as tab-separated text, `Ctrl+Arrow` /
  `Home` / `End` / `PageUp` / `PageDown`, and a match counter for Find. The
  scroll position now survives switching editor tabs, along with the sheet and
  selection.
- CSV and TSV fields are kept as exact text. Before, opening and saving a CSV
  turned `00123` into `123`, dates into serial numbers, long IDs into
  `1.23457E+19`, and `café` into `cafÃ©`.
- Compressed `.mat` files (MATLAB's default `-v7` format) show every variable.
  Before, only the first one appeared.
- Edited `.mat` variables keep their class (`int32`, `uint8`, `single`, logical
  and the rest) instead of being written back as `double`, and 64-bit integers
  stay exact.
- SheetJS loads only when a spreadsheet opens, so the extension starts with a
  26 KB bundle instead of 561 KB. The extension host no longer bundles `pako`;
  Node's own zlib handles `.mat` decompression.

## 0.2.0

- Integration with the official MATLAB extension (`MathWorks.language-matlab`):
  a **▶ Load in MATLAB** toolbar button and a *Load into MATLAB workspace* command
  push the open `.mat` file into a live MATLAB Command Window via `load(...)`.
- Prompts to install the MATLAB extension if it is missing; falls back to copying
  the `load(...)` command to the clipboard if the MATLAB terminal isn't found.

## 0.1.0

- Initial release.
- Editable spreadsheet grid custom editor for `.xlsx`, `.xlsm`, `.xlsb`, `.xls`,
  `.csv`, `.tsv`, and MATLAB `.mat` files.
- Cell editing, keyboard navigation, add/remove rows & columns, find, sheet tabs,
  undo/redo, and save-back to the original format.
