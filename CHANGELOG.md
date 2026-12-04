# Changelog

## 0.5.3

- The publisher is now `Nub04`, matching the GitHub account, instead of `Nub-04`. This changes the extension id to `Nub04.sheet-viewer-editor`, so VS Code treats it as a new extension: install this version, then uninstall the old copy listed under `Nub-04`. Settings are kept, since they are stored under the extension's setting names, not under the id.

## 0.5.2

- Find marks matches that are already on screen as soon as you type. Before, the first match was selected but the highlights only appeared after scrolling. Found while testing on Windows.

## 0.5.1

- Faster and smaller, measured on 50,000-row files: CSV opens in about a quarter of the time and keeps half the memory, saving an edited `.mat` variable is about 6 times faster with a peak of 143 MB instead of 536 MB, an open `.mat` keeps 25% less memory, and an `.xlsx` with shared strings keeps 27% less. Find with many matches is about 4 times faster and holds a third of the memory. The Word save checksum uses Node's built-in CRC-32. The README's Performance section has the figures and the changes that were tried and reverted.

## 0.5.0

- **PowerPoint slides come from PowerPoint.** On Windows, and in a WSL window on a Windows machine, the preview asks the installed PowerPoint to export each slide as an image, so slides look the same as in PowerPoint. The 1.1 MB JavaScript slide renderer is gone; the PowerPoint view is now a 12 KB script. Without PowerPoint the preview shows each slide's text.
- **Edit in PowerPoint** opens the deck in PowerPoint, and the preview reloads when you save it there. **Re-render** exports the slides again.
- Animated GIFs play in place on the slide you are looking at. Only that slide's GIFs are loaded, and only GIFs up to 5 MB and 1920 px, at most three per slide. Slides with video or audio get a mark on the slide and its thumbnail that opens the deck in PowerPoint. No media is ever copied out of the deck.
- Slide images are kept for the session only and are deleted when VS Code closes; a folder left by a crashed window is removed at the next start. Thumbnails use small images, so a 60-slide deck uses about 110 MB in the preview instead of about 560 MB.
- The export never closes or changes your own PowerPoint or the presentations you have open. Password-protected decks are not sent to PowerPoint.
- **Excel saves keep the workbook.** Saving an `.xlsx` or `.xlsm` in place now rewrites only the cells you changed. Styles, charts, comments, tables, names, and macros stay in the file. When a save has to rebuild the workbook from its values (`.xls`, `.xlsb`, `.ods`, Save As to another type, or a row inserted in the middle of a sheet), the extension asks first.
- A one-cell save of a 50,000-row workbook takes about 0.26 s instead of about 1.8 s, and opening it takes about 1.5 s instead of 3 s.
- Typed formulas that use newer Excel functions such as XLOOKUP, FILTER, and IFS open in Excel without `#NAME?`. A formula Excel could not open is saved as text, with a warning.
- **Word Edit text keeps formatting.** Only the characters you change are rewritten, so bold, italic, links, and pictures stay where they were. An edit that would move a picture or footnote mark is refused with a message. The last save can be undone, and a save that fails puts the previous file back. The Edit text button is in the toolbar instead of floating over the page.
- Archives: extracting a 10,000-entry zip takes under a second instead of about 18 seconds, and filtering a large archive no longer freezes the view.
- The grid's frozen headers are opaque, so cells no longer show through them, the grid sits below the toolbar at any toolbar height, and text typed in the formula bar is kept when it loses focus.
- Previews no longer pile up key handlers, styles, and fonts each time they reload (EPUB, images, PSD, fonts), and a HEIC decoder that failed once no longer stays broken.
- The extension is now licensed under Apache-2.0.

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
