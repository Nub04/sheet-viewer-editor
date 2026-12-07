# Changelog

## 0.5.6

- **Open in Data Wrangler.** With Microsoft's Data Wrangler installed, `.csv`, `.tsv`, `.xls` and `.xlsx` sheets have an **Open in Data Wrangler** button in the title bar. With unsaved edits it asks first: save them, or open the saved version and keep the edits here. The `sheetEditor.dataWrangler.showButton` setting hides the button; the command stays in the Command Palette.
- **Sheets follow their file on disk.** When another program rewrites an open file (Data Wrangler, Excel, a script), a sheet with no unsaved edits reloads. A sheet with unsaved edits asks once per change whether to load the version on disk or keep the edits. The sheet's own saves are not reloaded, an edit made while the new version is being read is kept (and the question asked), a save made while it is being read stops that reload (the file then holds the save), and a workbook caught mid-write is read again a second later, then reported if it still cannot be read (each new version gets its own second try). A new version that is too large or too complex to read here is reported once and not read again; when it was refused because little memory was free, the message says to close and reopen the file once more memory is free. Each sheet has one reload at a time: a change that comes while its read still waits behind another file replaces that read, and a read that has started finishes. After every reload, however it ends, the sheet looks at the disk again, so it ends on the version on disk, or asks once about that version when it has unsaved edits. At most one read waits for each sheet, holding one version of the file. Cancelling the read after **Load from Disk** keeps the edits and shows no error.
- **A file that is not read says why in the editor.** A file refused at a limit, one that cannot be read, or one whose read was cancelled opened VS Code's page "The editor could not be opened due to an unexpected error", with the reason only in VS Code's log. It now opens as an editor that shows the reason in place of the grid, once, with **Read Again**; a cancelled read says it was cancelled. Nothing in that editor can be edited or saved, and the file is not read again until you press the button.
- **Saving asks before replacing a version it never saw.** If another program changed the file since the sheet last read or wrote it (and you did not choose to keep your edits over that version), saving asks first. Changes are recognized by the file's bytes, not its modification time, so a quick same-size rewrite is not missed. If you decline, later saves of that version (auto-save) stop without asking again, and a message offers **Replace on Disk**. A sheet restored after VS Code restarts remembers which version on disk its edits were based on, so a change made while VS Code was closed asks too.

### Security

Fixes from a security review of files that come from someone else. Each item says what such a file could do before and what happens now.

- **What the grid is sent is bounded.** The grid gets the whole sheet in one message, which VS Code turns into one piece of text. A 1.5 MB `.xls` whose 50,000 cells share one 7,739-character formula is small in the extension host, but its message would be about 781,000,000 characters: in VS Code the host rose from 207 to 745 MB for a second, the post failed, and the editor stayed an empty grid with no message. Measured here at 6,000 cells, the host's peak rose by 188 MB while it built the message. Now the message is counted before it is built, at most 256 MB of text, for every file the sheet editor opens: such a file is refused with a message (the same file: 9 MB), one that edits make larger says so in place of the grid, and a post that fails is said there too. The previews of archives, Word and PowerPoint files are held to the same bound. Workbooks of 1,000,000 rows (about 116 MB) and of 20,000,000 short cells (about 120 MB) open as before; these sizes are measured on copies of a tenth or a twentieth and scaled. By the same scaling two of the files measured for the reader's limits come to more and are now refused: 4,000,000 rows of a 30-character shared formula (about 398 MB) and 27,000 cells of a 9,006-character one (about 487 MB).

- **PowerPoint decks that link to outside files.** A deck can name a picture, video, sound or linked object outside itself, on a network share or a web address, and PowerPoint may fetch it while it draws the slides. The preview gave every deck to PowerPoint, so opening such a deck in VS Code could tell that server the file was opened and, for a network share, could send it your Windows sign-in. This was found by reading the code; it was not tried against a real PowerPoint. Now a deck with any outside link other than a hyperlink is shown as its slide text, with the notice "This presentation links to outside files, so it is shown as text only." It is never given to PowerPoint. A deck whose parts cannot be read the way PowerPoint reads them is not given to it either. That includes a deck whose zip could be read in more than one way, since PowerPoint might then read parts this check did not see: the zip must have one central directory that common zip readers all find, every byte before it must belong to one of its entries, in order, and each entry's own header must match its directory record (method, flags, checksum and sizes). At most 16 bytes of zeros or white space may follow it. An encrypted part, or a part whose data does not match its CRC-32 checksum, counts as unreadable too. Of 100 decks from the Apache POI project's test files, 84 would go to PowerPoint, 4 are kept from it for their outside links, and 12 for their zip: 10 made by a fuzzer, 1 cut short, and 1 with a part that fails its checksum. These decks were checked with Node only; none was opened in PowerPoint. A part name with `.`, `..` or empty path segments counts as unreadable. Some links sit outside the relationship files, so a deck with ActiveX controls, an Office add-in or a linked object on a slide, layout or master is shown as text too, with the same notice; a deck with an embedded object still opens. Hyperlinks are still allowed, since PowerPoint follows them only on a click; a hyperlink used for anything else counts as an outside link.
- **Macros in a deck.** The preview asks PowerPoint to keep macros off. Before, if PowerPoint did not report its macro setting or did not take the new one, the deck was opened anyway, with PowerPoint's own setting. Now the deck is opened only once PowerPoint reports macros off; otherwise the slide text is shown.
- **Files that made the extension run out of memory or stop responding.**
  - A small `.xlsx` could claim a used range of the whole sheet, about 17 billion cells, and the grid tried to build all of them until the extension host ran out of memory. Now a sheet shows at most 20,000,000 cells. A sheet that states a larger range than it fills opens at the size of its cells. A sheet whose cells span more opens with only its first rows and says so. Its workbook is then read-only in the editor, so no edit is made that could not be saved, and it is never saved, so the rows not shown are never dropped.
  - A 226 KB `.xlsx` whose shared formulas the `xlsx` library copied into each cell that shares them, about 450 million characters, reached a 644 MB peak in the extension host while it opened, and an 8 KB one kept the extension host busy for 172 seconds. `.xls` and `.xlsb` files can do the same. The `xlsx` library now reads every `.xlsx`, `.xlsm`, `.xlsb`, `.xls` and `.ods` file in a separate process, one file at a time, and never in the extension host. That process may take 120 seconds. Its memory limit is a quarter of the machine's memory (in a container with a lower memory limit, a quarter of that limit), at least 1,024 MB and at most 3,072 MB; on Windows and Linux it is also at most half of the memory available when the read starts. What it sends back to the editor may come to at most 256 MB. A file that needs more time or memory is refused with a message that names it and says the file is unchanged; when the memory limit was lowered because little memory was available, the message says so. A file the library expands within these limits still opens: the limits bound such a file, they do not refuse it as such. Measured on one machine with 16 GB: the 226 KB file is now refused in about 2 seconds, at the 256 MB limit, after the separate process used about 1,090 MB, which the system gets back when that process ends; the extension host grew by 1 MB. A file that opens is then held by the extension host, which stops while it takes the result in. Measured on the same machine with the 3,072 MB limit: a 23 MB file of 20,000,000 short cells, the most a workbook shows, raised the extension host's peak by 1,196 MB, kept 888 MB while it was open (its own 23 MB included) and stopped the extension host for 1.6 seconds. With long texts that bring it just under the 256 MB limit, 1,466 MB, 1,012 MB and 1.7 seconds. Formula cells cost more, and the separate process's memory limit, not the number of cells, bounds them: an 18 MB file of 4,000,000 rows of a short shared formula raised the peak by 2,590 MB, kept 1,366 MB and stopped the extension host for 18 seconds, and one of 4,500,000 rows was refused at the memory limit. A file of 243,000,000 characters of long text (27,000 cells of a 9,006-character formula) measured 633 MB, 241 MB and 0.24 seconds. A workbook is also refused, before the library reads it, when one of its parts unpacks to more than 512 MB, when its parts together unpack to more than 1,024 MB, when a part does not hold the size its zip entry declares, and when the library's own zip reader would find other parts in it than this check does.
  - Workbooks are read one at a time, so a large one can hold up the next. A read that has run or waited for 2 seconds shows a notification with the file's name, the file it waits for if it waits, and **Cancel**. Cancel stops that read, or takes it out of the queue, and VS Code shows the open as cancelled, with no error message.
  - All the sheets of a workbook together show at most 20,000,000 cells, counted as for one sheet. The sheets are filled in order: a sheet past that shows its first rows, or nothing, and says so above the grid, and the workbook is read-only, as for a single sheet over the limit. One message names the sheets that were cut.
  - Reading in a separate process has a cost. Measured on an earlier build of 0.5.6, before the result was sent back in parts, and to be measured again: opening a workbook took about 0.12 seconds longer, the time to start that process. Sheets of 1,000,000 rows opened 42 to 49 percent slower, and the extension host stopped for 3 to 4 seconds while it took in such a sheet; before, it stopped for the whole read, 12 to 20 seconds. At their peak the two processes together used more memory than the extension host alone did (for a sheet of 1,000,000 rows of four columns, 2,915 MB at the same moment against 2,322 MB), while the extension host itself peaked 40 to 55 percent lower and kept less once the file was closed.
  - A zip file of under 100 bytes could claim billions of entries, and reading its directory took minutes or ran out of memory. Every zip read (workbooks, Word, PowerPoint, EPUB, XMind and archives) now checks that claim against the size of the file first, and refuses such a file as damaged.
  - A zip file of about 32 KB could list one entry of 32 MB eight times in its directory, and each read unpacked it once per listing: 262 MB measured. A zip's directory could also declare any size for a part, and room was made for that size before the part was unpacked: a zip of under 1 MB raised a process's peak by 524 MB. The EPUB preview, and (found by reading the code) the read of an `.ods` whose bytes do not start as a zip, had no other limit. Now every zip read refuses a part that unpacks to more than 512 MB, or parts that together unpack to more than 1,024 MB (each listing counted), before it makes room. A directory record that repeats an earlier one (the same name and the same data, as some JAR tools write) is skipped, so such files read as before; records of other names that point at one entry's data are each counted against the 1,024 MB. A `.zip` that is only listed is not affected. Extract skips a file that unpacks to more than 512 MB, writes the rest, and its message names the files it skipped. The 1,024 MB applies to each read of up to 64 MB of files, so an archive of any total size still extracts in full.
  - The reader's answer is checked before the extension host takes it in. A crafted answer could also hold lists of billions of empty places that took the host 1 to 2 minutes to walk; now every list, map and object in the answer is counted in one walk before anything else walks it, each time it is reached, and the answer is refused when they hold more places in all than the answer has bytes (the walk took 19 ms for an answer of 2,000,000 cells). Fields the reader never sends are dropped, and an answer with more than 65,535 sheets is refused. Once an answer is whole, nothing more the reader sends is taken in.
  - A `.tar.gz`, or a compressed element in a `.mat` file, of under 1 MB could unpack to gigabytes, all held in memory at once. Unpacking now stops at 512 MB.
  - A large `.mat` variable was built into the grid one cell at a time. One of more than 20,000,000 cells is now shown read-only and kept unchanged on save.
  - A shared formula made of a long run of apostrophes took time that grew with the square of its length: about 9 seconds for 200,000 characters. Formula text is now read in time that grows with its length, and a shared formula longer than Excel's 8,192 characters is not read again for each cell that shares it.
- **PSD preview library.** `ag-psd` is updated from 31.0.3 to 34.2.4. By its changelog, its releases since fix crashes, hangs and memory limits that malformed files could get past (RLE and zip image data, descriptors, text data), and change what the preview shows for some files: 16-bit and 32-bit images with RLE compression are decoded, composites with extra or spot channels are read, transparency marked by the Mtrn, Mt16 or Mt32 blocks is applied, CMYK files and files of more than 16 channels are read, and a layer whose image data is damaged is read without its image instead of stopping the whole file. For the test files, written field by field, the composite and every layer read the same pixels as before, as canvases (as the preview reads them) and as image data. The preview's script grows from 299 KB to 377 KB.
- **HEIC preview library.** `libheif-js` is updated from 1.23.5 to 1.23.7, which holds libheif 1.23.7. libheif 1.23.6 and 1.23.7 are security releases: their notes list fixes for memory and CPU exhaustion, out-of-bounds reads and a use-after-free in crafted files. The example HEIC from libheif's repository decodes to the same pixels with both.
- **Extract and symbolic links.** Extracting an archive into a folder that already held a symbolic link, at the place of one of the archive's folders or files, wrote through the link to wherever it pointed, outside the folder you chose. Such entries are now skipped, and the message says how many.

## 0.5.5

- The extension's details page links to its GitHub repository and issue tracker.

## 0.5.4

Fixes for saves that changed data without saying so.

- **CSV and TSV files keep their bytes.** Before, a file that was not UTF-8 (Windows-1252, for example) was read with each accented letter as � and saved that way, so the letters were lost. Now the file is read in its own encoding and saved in it, and rows you did not edit are written back exactly as they were, with their quotes and line endings. A UTF-8 file with a few bytes that are not UTF-8 keeps those bytes. If an edit needs a character the file's encoding cannot hold, the save asks before it writes the file as UTF-8, and a Save As copy in UTF-8 no longer changes the original's encoding.
- A file that mixes UTF-8 characters with Windows-1252 bytes says so when it opens, if a UTF-8 character comes near its start (the open stops looking once the file is plainly Windows-1252). Before, saving an edit that needed UTF-8 converted the whole file, so a UTF-8 "é" elsewhere became "Ã©". Now only the edited cells change, wherever the UTF-8 characters are. A save after which the file would read differently when opened again (another encoding, or two stray bytes joined into one letter) now asks first and names the cells.
- The question about how a CSV reads back, the question about bytes that are not text, and the notes about what a save does to cells (formulas, errors, numbers, TRUE/FALSE) name the cells they are about, and an answer covers those cells only: a later save that changes other cells asks or tells again and names them.
- A last row holding one empty field, a CSV saved as TSV, and a first cell starting with U+FEFF are no longer lost or changed on save. Before, that character was written where it read back as a byte order mark and was dropped.
- A hot-exit backup of a CSV keeps its encoding and any cell with a broken character, so restoring it no longer loses the edit.
- **Workbooks keep their cell types when they are rebuilt** (a row inserted in the middle, `.xls`, `.xlsb` and `.ods` saves, Save As to another type). Before, text that looked like a number ("007") became a number, dates became text or moved by a day depending on the time zone, and error values were dropped. Now each cell you did not edit keeps its type, dates read as the same day everywhere, and saving an `.xls`, `.xlsb` or `.ods` in place asks first and says what the rebuild keeps and drops.
- Formulas read error values and dates as Excel does, so `ISNA`, `IFERROR` and date arithmetic over them give Excel's results. Before, the formulas saw the error's text, so `IFERROR` gave that text and `ISNA` gave FALSE. A formula cell keeps its date format, and times show the fractions of a second their format shows.
- An `.ods` save no longer drops formulas whose result is an error, such as `=1/0` or a lookup that finds nothing. Before, the cell was left out of the file; now the formula is kept with the error as its text, and the save says which cells, and that error tests such as `ISERROR` read text there when the file is opened again.
- A rebuilt `.xlsx` keeps carriage returns inside cells, and a CR LF inside an `.xlsx` cell now reads as CR LF, so a later rebuild (a row inserted, Save As) keeps it. Before, it read as LF and the next rebuild dropped the CR. A CR written as `_X000D_`, in capitals, reads as a CR too. If a cell's CR cannot be read at all, a save that would write that cell again asks first.
- Text with an XML entity in it, such as `X&amp;x` or `0000&#95;`, reads back as written from an `.xlsx` this extension rebuilt. Before, each reopen read one level of it away (`X&x`), and each later save kept the loss. A formula's text such as `="_x0041_"` is saved so it reads back as written, not as `="A"`, and a formula that holds half of a surrogate pair (Excel's `_xD83D_`) no longer turns into U+FFFD on a rebuild.
- An `.ods` cannot hold a carriage return or another control character in a cell: saving one as `.ods` asks first and names the cells. A carriage return an earlier version wrote into an `.ods` shows as `_x000d_`, as other programs show it. Text that looks like Excel's escapes, such as `_x0041_`, `_X0041_` or `_x005F_x0041_`, reads back as written from an `.ods` (in a cell or a formula's string) and from an `.xlsx`, `.xlsb` or `.xls` this extension saved; before, it could read as "A". In an `.ods`, a U+FEFF or no-break space at either end of a cell is no longer dropped; since every `.ods` save is a rebuild, the next save used to make that loss permanent.
- An `.ods` keeps the fractions of a second of formats like `[ss].0`. A date format with conditions, such as `[<1]h:mm;m/d/yyyy`, shows each value by the date or time section that applies (06:00 for 0.25, 2023-03-15 for 45000) instead of as a date and a time. A section of text, such as `"early"` in `[>=45000]yyyy-mm-dd;"early"`, is not shown: such a value shows as a date, in the grid, a `.csv` and an `.ods` alike, where Excel shows the text.
- Save As `.xlsx`, `.ods`, `.xls` or `.xlsb` from a CSV asks before a byte that is not text is written as a broken character. Saving CSV text into a workbook names the cells whose text becomes a number or TRUE/FALSE that reads back differently, such as "007" saved as 7.
- Save As `.csv` from a workbook with several sheets wrote the first sheet and did not say the others were left out. It now writes the sheet on screen, after asking. It names the cells whose text starts with `=`, `+`, `-` or `@`, including formula results, which other spreadsheet programs may run as formulas. True/false cells show and save as TRUE and FALSE, as formula results already did and as Excel writes them; before, a `.csv` held them as true and false, so the save names those cells.
- `True`, `tRuE` and other spellings of TRUE or FALSE typed into a workbook are saved as true/false, the value formulas already read them as; before, they were saved as text. Formulas read a workbook's text cells that say `TRUE` or `007` as text, as Excel does: `ISTEXT` gives TRUE, and the text "TRUE" does not equal the value TRUE. Before, `.xls` and `.xlsb` saves stored the wrong results.
- What these checks cost, measured on large files: opening and saving a 50 MB CSV takes as long as before, within about 50 ms. Opening an `.xlsx` with shared strings takes as long as before, one this extension rebuilt up to about 10% longer when its cells hold a "&", and opening an `.ods` up to about 5% longer when one of its cells has a no-break space or text like `_x0041_`.
- **`.mat` saves keep what you did not edit.** Before, unedited elements could change on save, the bytes after the last element and a variable's flag bits (such as global) were dropped, and a number typed past the end of a shorter row was lost. Now unedited elements are copied bit for bit, integers are read from their digits, and text a variable's class cannot hold is refused with a message instead of being changed.
- **Word, Excel and archive files with unusual part names.** A zip entry named like `__proto__` or `constructor`, or two parts with the same name, could be read wrongly or lost when a `.docx` or `.xlsx` was saved. Now such entries are read as themselves, and a save that could lose one is refused with a message or done as a full rebuild that says so.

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
