# Sheet Viewer & Editor

Source code, releases and issues: [github.com/Nub04/sheet-viewer-editor](https://github.com/Nub04/sheet-viewer-editor)

A VS Code extension that lets you open **Excel**, **ODS**, **CSV/TSV**, and **MATLAB `.mat`**
files in a simple spreadsheet grid and edit them right inside the editor, with no need
to leave VS Code or open Excel/MATLAB. It also previews Word, PowerPoint, EPUB, image,
font, XMind, and archive files that VS Code cannot open on its own.

## Features

- **Open in a grid**: double-click any supported file and it opens as an
  editable spreadsheet with column letters (A, B, C…), row numbers, and sheet tabs.
- **Full editing, saved back to disk**: click a cell and type, press `Enter`/`Tab`
  to move, `Delete` to clear. Save with `Ctrl+S` / `Cmd+S` and the file is written
  back in its original format.
- **Formulas**: type `=SUM(A1:A5)`, `=IF(B2>10,"big","small")`, `=VLOOKUP(...)` and
  more in any cell of an Excel or ODS file. The grid shows the result, the formula
  bar shows the formula, and the file is saved with the formula intact. A
  formula the grid cannot work out shows the result the file stores (see
  "Formula results" below).
- **Undo / redo**: standard `Ctrl+Z` / `Ctrl+Y` work through VS Code.
- **Add / remove rows and columns** from the toolbar.
- **Find**: type in the search box to highlight matching cells. `Enter` and
  `Shift+Enter` step through every match in the sheet.
- **Multiple sheets**: Excel workbooks and multi-variable `.mat` files show one
  tab per sheet / variable.
- **Range selection, copy and paste**: drag or `Shift`-click to select a block,
  then copy or paste it as tab-separated text, so blocks move to and from Excel
  and MATLAB. A paste or a cleared range is one undo step.
- **Large files**: only the visible rows and columns are drawn, so a 100,000-row
  CSV scrolls as fast as a small one. `Ctrl+Arrow`, `Ctrl+Home`, `Ctrl+End`,
  `PageUp`, and `PageDown` move through it.
- **Themed**: follows your VS Code color theme (light or dark).

## Previews

These files open in a read-only preview. Each preview loads only its own code,
so opening a font does not load the PowerPoint renderer.

- **Word** (`.docx`, `.dotx`): pages with headers, footers, tables, images, and
  footnotes, plus zoom and fit to width. **Edit text** lists every paragraph in a
  box; only the characters you change are rewritten, so bold, italic, links, and
  the rest of the formatting stay as they were, and the last save can be undone.
- **PowerPoint** (`.pptx`, `.pptm`): the slides are drawn by the PowerPoint
  already installed on the machine, so they look the same as in PowerPoint. There
  is a slide list, speaker notes, arrow key navigation, and an **Edit in
  PowerPoint** button; the preview reloads when you save the deck there. Animated
  GIFs play on the slide you are looking at, and slides with video or audio get a
  mark that opens them in PowerPoint. Without PowerPoint (Linux, macOS), the
  preview shows the text of each slide. On Windows, and in WSL, opening a deck
  hands a copy of it to the installed PowerPoint at once, to draw its slides:
  PowerPoint opens the copy read-only, with no window, and with macros turned
  off (the deck is not opened unless PowerPoint reports them off). It opens it
  through automation, not in Protected View, and the copy, written afresh to
  the Windows temp folder, carries no mark of where the file came from. So
  Protected View, which sandboxes files downloaded from the internet, does not
  apply even to a deck you downloaded.
- **EPUB** (`.epub`): a reader with a table of contents, working links between
  chapters, text size, and light, sepia, and dark pages. Scripts inside a book
  never run.
- **Images** (`.tif`, `.tiff`, `.heic`, `.heif`, `.psd`, `.icns`): zoom, fit,
  and background options. Multi-page TIFFs, every size in an icon, and each PSD
  layer get their own page.
- **Fonts** (`.ttf`, `.otf`, `.woff`, `.woff2`): a specimen at several sizes,
  your own sample text, every character the font covers, and its name table.
- **XMind** (`.xmind`): XMind 2020+ and XMind 8 maps as a mind map or an outline,
  with folding, notes, labels, and one tab per sheet.
- **Archives** (`.zip`, `.jar`, `.vsix`, `.apk`, `.tar`, `.tar.gz`, `.tgz`,
  `.7z`, `.rar`): a file tree with sizes and dates, a filter, text and image
  previews, double-click to open a file in a tab, and extraction of everything or
  just the selection. Entries whose path would land outside the chosen folder are
  skipped. `.7z` and `.rar` need 7-Zip or bsdtar installed where VS Code runs
  (on Fedora: `sudo dnf install 7zip`).

SVG, PNG, JPEG, GIF, WebP, and the other image types VS Code previews itself are
left to VS Code. `.class` files are left to the Red Hat Java extension, which
already decompiles them, and PDFs are left to LaTeX Workshop or whichever PDF
viewer you use.

## Security note: the `xlsx` dependency

Spreadsheet parsing uses SheetJS, pinned to **0.20.3 from the SheetJS CDN**
rather than the npm registry. This is deliberate and must stay that way: the
registry copy of `xlsx` is abandoned at 0.18.5, which carries two high-severity
advisories, [GHSA-4r6h-8v6p-xvw6](https://github.com/advisories/GHSA-4r6h-8v6p-xvw6)
(prototype pollution from a crafted workbook) and
[GHSA-5pgg-2g8v-p4x9](https://github.com/advisories/GHSA-5pgg-2g8v-p4x9)
(ReDoS). SheetJS publishes fixed releases only from its own CDN, so
`npm install xlsx` would silently reinstall the vulnerable version and
`npm audit` would call it "no fix available".

The dependency is therefore a URL, not a version range:

```json
"xlsx": "https://cdn.sheetjs.com/xlsx-0.20.3/xlsx-0.20.3.tgz"
```

To move to a newer release, change that URL (see
<https://cdn.sheetjs.com/>) and re-run `npm install`, never `npm install xlsx`.
`npm audit --omit=dev` should report zero vulnerabilities; if it starts naming
`xlsx` again, the registry version has crept back in.

`withPrototypeGuard` in `src/sheet/workbook.ts` is kept as defence in depth even
though the known pollution bug is fixed. Every parse is bracketed by a snapshot
of `Object.prototype`; anything a file adds is deleted again and the file is
refused. Parsing is synchronous, so nothing else in the extension host can
observe a polluted prototype in between. It costs one
`Object.getOwnPropertyNames` call per file opened.

SheetJS is built into its own file, `dist/workbook.js`, and is loaded the first
time a spreadsheet opens, so the previews never load it. The preview libraries
are pinned to exact versions in `package.json`. Every preview runs under a
Content Security Policy that only allows the extension's own script, sends no
form and takes no `<base>`, and links inside documents open in the browser only
when they are `http` or `https`: a Word document's other links do nothing, and
VS Code does not see the click.

## Works alongside the official MATLAB extension

This extension is designed to sit next to the official
**[MATLAB extension for VS Code](https://marketplace.visualstudio.com/items?itemName=MathWorks.language-matlab)**
(`MathWorks.language-matlab`), not replace it:

- The MathWorks extension handles `.m` code files (language features, running
  scripts, debugging). It registers **no** editor for `.mat` data files, so there
  is no conflict; this extension fills that gap with an editable grid.
- When you have a `.mat` open in the grid, a **▶ Load in MATLAB** button appears in
  the toolbar (and a right-click *Load into MATLAB workspace* command on `.mat`
  files). It opens the MATLAB Command Window via the official extension and runs
  `load('yourfile.mat')`, so your edited variables land straight in a live MATLAB
  session. If the MATLAB extension isn't installed, it offers to install it; if the
  MATLAB terminal can't be found, the `load(...)` command is copied to your
  clipboard as a fallback.

A typical loop: edit values in the grid → `Ctrl+S` → **▶ Load in MATLAB** to pull
the updated `.mat` into your workspace.

## Works alongside Data Wrangler

Microsoft's **[Data Wrangler](https://marketplace.visualstudio.com/items?itemName=ms-toolsai.datawrangler)**
(`ms-toolsai.datawrangler`) cleans and reshapes data with pandas. It needs Python with
pandas and runs a Python kernel, so it is the heavier tool. This extension stays the
default editor for spreadsheets and hands a file over when you want Data Wrangler:

- On a `.csv`, `.tsv`, `.xls` or `.xlsx` sheet, an **Open in Data Wrangler** button
  appears in the editor's title bar while Data Wrangler is installed. Data Wrangler
  reads the file on disk, so with unsaved edits you choose: save them first, or open
  the saved version and keep your edits here.
- Turn the button off with the `sheetEditor.dataWrangler.showButton` setting. The
  *Sheet Editor: Open in Data Wrangler* command stays in the Command Palette.
- When another program changes an open file on disk (Data Wrangler, Excel, a
  script), the sheet reloads. If you have unsaved edits, it asks whether to load the
  version on disk or keep your edits. Saving also asks before it replaces a version
  on disk that the sheet never saw. A new version too large or too complex to read
  here is reported once and not read again.
- To open `.csv` files in Data Wrangler by default instead, right-click one →
  **Open With…** → **Configure default editor for '*.csv'…** → Data Wrangler.

## Supported formats

| Type | Extensions | Read | Edit + Save |
|------|-----------|:----:|:-----------:|
| Excel | `.xlsx` `.xlsm` `.xlsb` `.xls` | ✅ | ✅ |
| OpenDocument | `.ods` | ✅ | ✅ |
| Delimited text | `.csv` `.tsv` | ✅ | ✅ |
| MATLAB (Level-5, v6 and v7) | `.mat` | ✅ | ✅ (numeric / char / logical 2-D) |
| Word | `.docx` `.dotx` | ✅ | Text only |
| PowerPoint | `.pptx` `.pptm` | ✅ | |
| EPUB | `.epub` | ✅ | |
| Images | `.tif` `.tiff` `.heic` `.heif` `.psd` `.icns` | ✅ | |
| Fonts | `.ttf` `.otf` `.woff` `.woff2` | ✅ | |
| XMind | `.xmind` | ✅ | |
| Archives | `.zip` `.jar` `.vsix` `.apk` `.tar` `.tar.gz` `.tgz` `.7z` `.rar` | ✅ | Extract |

## How to use

1. Install the `.vsix` (see below).
2. In the Explorer, **double-click** a supported file, or right-click → **Open in Sheet Editor**.
3. Edit cells, then **`Ctrl+S`** to save.

If an older `workbench.editorAssociations` entry points one of these types at
an extension you no longer have (for example `"*.epub": "cweijan.epubViewer"`),
change it to `sheetEditor.preview` or delete it.

## Installing the .vsix

In VS Code: open the Extensions view → `…` menu → **Install from VSIX…** → pick the file.

Or from a terminal:

```bash
code --install-extension sheet-viewer-editor-0.5.6.vsix
```

## Notes & limitations

- **Excel and ODS:** the grid edits *cell values*. Saving an `.xlsx` or `.xlsm` in
  place rewrites only the cells you changed, so styles, charts, comments, tables,
  names, and macros stay in the file. `.xls`, `.xlsb`, and `.ods` files, Save As
  to another type, and a few edits the patcher cannot do safely (for example a row
  inserted in the middle of a sheet) rebuild the workbook from its values, which
  drops formatting, and in `.xls` and `.xlsb` saves formulas as their values; the
  extension asks once per file before such a save and says what is lost.
  A rebuild keeps each cell you did not edit as it was: text such as `007` stays
  text, and dates stay dates with their date format (in `.ods`, the nearest
  one it can hold: no locale tag, and a plain date or time where it has no
  equivalent). A cell you type
  numeric-looking text into is stored as a number. Dates show as `2023-03-15`,
  `2023-03-15 18:00` or `18:00`, by their format, on the same day in every time
  zone. Save As `.csv` or `.tsv` writes the sheet on screen, and asks first when
  the workbook has others. Text that starts with `=`, `+`, `-` or `@` is
  written as it is, and the extension says so after the save: Excel and other
  spreadsheet programs that open the file may run such text as a formula.
- **Formula results:** the grid works out formulas itself, with the functions
  it has. It cannot work out a formula that uses a defined name or a table
  reference (`=Rate*A1`, `=SUM(Table1[Amount])`), one with a function it does
  not have, or one it cannot read. Nor can it work out `ROW()` or `COLUMN()`
  with no reference, or `ROW` and `COLUMN` of anything but a reference (such
  as `ROW(INDIRECT("A5"))`), or an array formula: a range of more than one
  cell where one value belongs, such as `=SUMPRODUCT((B1:B3>1)*1)` or
  `=B1:B3*2`. Such a cell shows the result the file
  stores, in italics, with the tooltip "Stored result from the file; not
  recalculated here". It keeps that result when the cells it reads change,
  until you edit its formula. A function that catches errors, such as
  `IFERROR`, `IFNA`, `ISERROR` or `ISNUMBER`, does not turn such a formula into
  its own answer: `=IFERROR(Rate*A1,0)` shows what the file stores, not 0. A
  formula that reads such a cell works from its stored result, and takes a
  stored text spelled like an error, such as "#N/A", as that error. A name
  spelled like a cell, such as `TAX2023` in an old `.xls`, is taken as a name,
  not as that cell. A formula with no stored result that the grid cannot work
  out (one you typed or changed, for example) shows `#NAME?`. Saves write the
  stored result too: a rebuilt workbook, an `.xls` or `.xlsb` saved as values,
  and Save As `.csv`, `.tsv` or `.ods`. A rebuilt `.xlsx` or `.xlsm` asks Excel
  to work out every formula again when it opens the file, as one saved in place
  already did. Such a stored result may be out of date once a cell it reads
  has changed. When a save writes one like that, it says so once, with how
  many and the first cell. The check follows chains of formulas of any length
  and looks at each range once; past 20,000,000 steps it stops, and the note
  gives the number of results it did not check, without naming them. A save
  in place of an `.xlsx` or `.xlsm` checks the formulas it leaves as they
  were too. It works none of them out for that when the formula reads no
  formula cell and the grid can work out its text, as such a formula never
  shows a stored result; the others that read a changed cell are worked out
  within 4,000,000 cell reads and half a second in all, and the note counts
  those it did not get to. Saving to `.xls`, `.xlsb`, `.csv` or `.tsv` says so
  for every stored result it writes, since those files keep no formula that
  could be worked out again.
  A save that writes a value for every formula (a rebuild, Save As another
  workbook type, Save As `.csv` or `.tsv`) works out the formulas you typed
  or edited first, within 20,000,000 cell reads, then the others in sheet and
  row order within 20,000,000 more. Past that, each is written with the
  result the file stored (or, with none, as its formula with an empty text
  result where the format keeps formulas, else empty), and the save says how
  many. A save in place of an `.xlsx` or `.xlsm` works out the formulas you
  typed within the same budget. The budget counts reads, not time, so the
  same file and edits always save the same bytes. A formula cell with no
  value, as some other tools write one, opens as its formula.
  Criteria in `COUNTIF`, `SUMIF`, `AVERAGEIF`, `COUNTIFS` and `SUMIFS` match
  as Excel does: a number matches numbers and text that reads as one, TRUE
  and FALSE match only TRUE and FALSE, text and wildcards match only text,
  and `<>` matches every value of another type. The grid holds an empty cell
  and a cell of empty text alike, so a criterion read from an empty cell, and
  `"="`, `"<>"` or `"*"` over a range that holds an empty cell, show the
  stored result; a formula you type has none, so such a formula shows
  `#NAME?`. A criterion that compares (`">"&B1`) against a number or a
  text is answered from one sort of the range, so a rank column of 50,000
  rows is worked out in about a second.
  A formula's text result longer than 32,767 characters is `#VALUE!`, as in
  Excel (a long text read from the file is shown as it is). A formula nested
  more than 128 levels deep in brackets, functions and signs is one the grid
  cannot work out. A long chain of formulas, such as a running balance down
  1,000,000 rows, is worked out in full, from whichever end is shown first.
- **Formulas too large to work out here:** before working out a formula, the
  grid adds up the cells its ranges cover, each range cut to the sheet's used
  area. A formula that covers more than 20,000,000 cells this way is not
  worked out. It shows the result the file stores, with the tooltip "Stored
  result from the file; too large to work out here", or `#NAME?` when the
  file stores none. The largest formula in the 797 spreadsheets of the Apache
  POI test data covers 53,186 cells.
  Formulas that read each other in a circle through ranges share a budget of
  10,000,000 cell reads each time the grid works the workbook out. Once it is
  spent, a formula in such a circle whose range reads more shows its stored
  result in the same way. A formula is in a circle, as Excel counts one, when
  it reads, directly or through a range or a chain of cells, a cell that reads
  it back (Excel reports it as a circular reference). A formula in no circle
  is always worked out, whatever the budget. The Apache POI test data uses at
  most 7 such reads in a workbook.
- **CSV / TSV:** every field is kept as the exact text in the file, so leading
  zeros, long IDs, `1.50`, and dates are never converted. A file saved without
  edits is byte-for-byte the same, including its BOM, line endings, and quoting.
- **MATLAB `.mat`:** editable for real 2-D numeric, logical, and char arrays.
  Each variable keeps its class on save (an `int32` stays `int32`), and variables
  you did not edit are written back byte-for-byte. A cell takes only what its
  class holds as typed: `1.5`, `-2e3`, `Inf`, `-Inf` and `NaN` in a `double`, whole
  numbers in range in an integer class, 0 and 1 (or `true` and `false`) in a
  logical. Anything else, such as `1,5` with a decimal comma, a fraction in an
  `int8` or `300` in a `uint8`, is refused with a message instead of being
  rounded, clamped or saved as 0. An empty cell is saved as 0. A char array
  shows one text cell per row, exactly as stored, trailing spaces included; a
  longer row widens the array and pads the other rows with spaces, and columns
  cannot be added to it. Cells, structs, complex, sparse, and N-D arrays
  are shown read-only but are preserved untouched when you save. `.mat` files saved
  from MATLAB with `-v7.3` (HDF5) are not supported; re-save with `-v7` in MATLAB
  to use them here.
- **Previews** are read-only, apart from Word's Edit text, and load files up to
  512 MB. The PowerPoint slide images are kept in the extension's storage while
  VS Code runs and deleted when it closes. Slide transitions, click animations,
  and video playback need **Edit in PowerPoint**. Password-protected decks are
  not sent to PowerPoint. ICNS entries stored as JPEG 2000 are skipped, and WOFF2
  fonts show their rendering but not their character list.
- **PowerPoint and outside files:** PowerPoint may fetch a picture, video, sound
  or linked object that a deck names outside itself, on a network share or a web
  address, while it draws the slides. So a deck with any outside link other than
  a hyperlink is not sent to PowerPoint, and neither is a deck whose parts cannot
  be read the way PowerPoint reads them. Both show their slide text, the first
  with the notice "This presentation links to outside files, so it is shown as
  text only." This includes decks with charts linked to a workbook and linked
  online video, decks with ActiveX controls or an Office add-in, and decks with
  an object linked (not embedded) on a slide, layout or master; a deck with an
  embedded object still opens. A deck whose zip could be read in more than one
  way, for example with two central directories, with data before or between its
  entries, or with more than 16 bytes after it, counts as unreadable, and so do
  an encrypted part, a part whose data does not match its checksum, and a part
  name with `.`, `..` or empty path segments. Hyperlinks are allowed, since PowerPoint follows them only on a
  click. A deck is opened in PowerPoint only after PowerPoint reports that macros
  are off; otherwise its slide text is shown.
- **Size limits:** these stop a small file from making the extension hold
  gigabytes or stop responding.
  - A sheet shows at most 20,000,000 cells, counted as the rows times the columns
    of the box its cells span. A sheet that states a larger used range than it
    fills opens at the size of its cells. A sheet whose cells span more opens with
    only its first rows and says so above the grid. Its workbook is then
    read-only: no cell can be changed, and it is never saved, so the rows not
    shown stay in the file. A stray value far down a wide sheet can do this: one
    in the last row of a sheet 20 columns wide does. In a workbook with a sheet
    cut this way (here or by the bounds below), every formula shows the result
    the file stores, marked as under "Formula results" above, and none is worked
    out here, since it could read only the cells shown; a formula with no stored
    result shows `#NAME?`. This shows whatever the file stores, placeholders
    included: a file whose maker stores 0 for every formula shows 0 in each,
    marked, and a file that stores no results shows `#NAME?` in every formula
    cell.
  - All the sheets of a workbook together show at most 20,000,000 cells, counted
    the same way. The sheets are filled in order, and a sheet past that shows its
    first rows or nothing, says so above the grid, and makes the workbook
    read-only, as above.
  - All the sheets of a workbook together show at most 2,097,152 rows, the rows
    of two full Excel sheets, filled the same way. The cell limits count an
    empty row as wide as the sheet, so before this a small file with one cell
    in the last row of 20 sheets made the extension host hold 20,000,000 empty
    rows.
  - All the sheets of a workbook together show at most 1,048,576 formulas and
    100,000,000 characters of formula text, and each formula cell counts as 12
    cells against the 20,000,000 cells above (in memory, a formula cell costs
    the extension host about as much as twelve short cells; in time it costs
    more: 1,048,576 rows of a formula, 13,600,000 cells by this count,
    stopped the host for 7.6 seconds, and 17,600,000 short cells for 2.3).
    The sheet whose
    formulas pass one of these shows the rows before the row that passes it
    and says so above the grid, each sheet after it shows what is left of the
    bounds (one without formulas shows as long as cells and rows are left),
    and the workbook is read-only, as above. A sheet of 1,000,000 rows of a
    number and one formula opens in full.
  - A workbook opens with at most 100,000 defined names. One with more keeps
    the first 100,000, says so, and is read-only, since a save would drop the
    rest.
  - Unsaved changes VS Code backed up (when it closed with them, for example)
    are restored onto a new read of the file. If that read cuts a sheet and
    the backup holds rows or columns it does not show, or rows or columns that
    were inserted, moved or deleted, so that they are not the first rows and
    columns the notice above the grid speaks of, the backup is not restored:
    the editor says why, the open fails, and VS Code keeps the backup. This
    happens only when the changes were made under other limits than this
    version's (an earlier version); the version they were made with can open
    them.
  - The process that reads a workbook counts these, and the size of the
    grid's message (below), before it sends anything back, so the extension
    host never takes in more of what they count. What they cost the host at
    the bound is
    measured under "Bounds on what a file can make the extension host hold"
    below.
  - A `.mat` variable of more than 20,000,000 cells is shown read-only, and a
    compressed `.mat` element that unpacks past 512 MB is listed as unreadable.
    All the variables of a `.mat` file together show at most 20,000,000 cells
    and 2,097,152 rows, as all the sheets of a workbook do; a variable past
    them is shown read-only and saved as it was. The compressed elements of a
    file together unpack to at most 1,024 MB; the ones past that are listed as
    unreadable. A variable whose name is longer than 63 bytes, or that has
    more than 32 sizes, is listed as unreadable too.
    Both are kept unchanged when you save.
  - A shared formula longer than Excel's 8,192 characters is not expanded for
    the cells that share it; they show the formula text the `xlsx` library reads.
  - The `xlsx` library reads `.xlsx`, `.xlsm`, `.xlsb`, `.xls` and `.ods` files
    in a separate process, one file at a time, never in the extension host.
    That process bounds the read's memory and time and keeps a crash out of the
    editor. It runs with the same rights as VS Code and is not a sandbox.
    A read that has run or waited for 2 seconds shows a notification with the
    file's name, the file it waits for if it waits, and **Cancel**, which stops
    that read or takes it out of the queue. A file that is not read when it is
    opened (refused at a limit below, not readable, or its read cancelled)
    opens as an editor that says why in place of the grid, with **Read Again**.
    Nothing in it can be edited or saved, and nothing reads the file again
    until you press that button. A sheet restored from a backup whose read is
    cancelled ends as a cancelled open. A reload that is cancelled leaves the
    sheet as it was and says so in the status bar.
    That process may take 120 seconds. Its memory limit is a quarter of the
    machine's memory (or of a container's lower memory limit), between 1,024 MB
    and 3,072 MB. On Windows and Linux it is
    also at most half of the memory available when the read starts (on Windows
    the available physical memory, on Linux `MemAvailable`). On macOS available
    memory is not read, so the limit is the quarter: 3,072 MB on a Mac with
    16 GB. What the process sends back may come to at most 256 MB. A file that
    needs more is refused with a message, and the file is unchanged. A sheet of
    880,000 rows of 20 columns of numbers opened with a memory limit of 2,048 MB
    and not with 1,900 MB. So it needs a machine that reports at least 8,192 MB
    of memory (one sold as 8 GB usually reports a little less) and, on Windows
    and Linux, 4,096 MB available. With 3 GB available it is refused, with a
    message that says it needs more memory than is free right now. On a machine
    with 4 GB the limit is 1,024 MB: a sheet of 1,000,000 rows of four columns
    is refused there, and one of 1,000,000 rows of one formula still opens.
  - A save that writes an `.ods`, `.xls` or `.xlsb` file (one saved in place
    and rebuilt, or Save As one of them) builds the workbook in the extension
    host as before, and the `xlsx` library writes the file in a separate
    process, one save at a time. `.xlsx`, `.xlsm`, `.csv` and `.tsv` are
    written in the extension host as before. The bytes are the same as the
    extension host wrote. That process may use 800 MB of memory, counted for
    the whole process, and its writing thread a heap of 512 MB. Its time limit is
    30 seconds and 0.5 ms for each cell (rows times columns of each sheet). A
    save past either limit, or one whose process stops or answers with
    something that is not such a file, fails with this message: "Sheet Editor
    could not write this file: .xls needs more memory than this save may use
    at this size (the reason). The file was not changed. Save as .xlsx or .csv
    instead." The file is not touched, the sheet keeps its unsaved edits, and
    its backup works as before. A save whose estimate passes 800 MB is
    refused before the process starts. The estimate is 60 MB, and for each
    cell with a value 0.003 MB for `.ods`, 0.009 MB for `.xls` and 0.011 MB
    for `.xlsb`, and for each empty cell of a sheet's range (rows times
    columns) 0.0005 MB for `.ods`, nothing for `.xls` and 0.00008 MB for
    `.xlsb`. Each figure is a little below what was measured, so only a save
    that is clearly over is refused there; the 800 MB limit of the process
    stops the others. With every cell filled that is about 61,600 rows of
    four columns for `.ods`, 20,500 for `.xls` and 16,800 for `.xlsb`. An
    `.ods` is also refused at about 1,480,000 empty cells in its ranges.
    Closing the sheet, a second save of it,
    and the extension stopping end the process. It gets no environment but
    what Node needs, and an empty folder of its own in the system's temporary
    folder, removed when it ends. If VS Code itself is ended during a save, the
    folder stays; the first `.ods`, `.xls` or `.xlsb` save of a later session
    removes it if it is then over an hour old, still empty, and the VS Code
    that made it has ended.
    Measured on one machine, rows of three numbers and a formula, peak memory
    once the sheet was open:

    | Save As | Extension host, before | Extension host, now | Writer process |
    | --- | --- | --- | --- |
    | `.ods`, 10,000 rows | 321 MB | 207 MB | 285 MB |
    | `.ods`, 20,000 rows | 484 MB | 300 MB | 406 MB |
    | `.ods`, 30,000 rows | 622 MB | 371 MB | 543 MB |
    | `.xls`, 10,000 rows | 812 MB | 202 MB | 445 MB |
    | `.xls`, 20,000 rows | not run | 295 MB | refused at 800 MB |
    | `.xlsb`, 10,000 rows | not run | 210 MB | 551 MB |
    | `.xlsb`, 15,000 rows | not run | 243 MB | 771 MB |

    Before the save the extension host held 200 MB at 10,000 rows, 270 MB at
    20,000 and 340 MB at 30,000. "Not run": the run before it pointed past
    900 MB. Starting the process and sending the workbook made the save of
    `.ods` take 0.2 to 0.4 seconds longer (0.33 to 0.54 seconds at 10,000
    rows, 1.08 to 1.46 at 30,000); the save of `.xls` at 10,000 rows took
    0.57 seconds, against 0.77 before.
  - The `xlsx` library can make far more of a file than the file holds: it
    copies a shared formula into every cell that shares it, and a small,
    well-compressed file can hold millions of cells. Such a file is not refused
    as such. If it fits in the limits above it opens, and if not it is refused.
    The extension host keeps running while the file is read, and stops only
    while it takes in the result. Measured on one machine with 16 GB and the
    3,072 MB limit:
    - A 23 MB file of 20,000,000 short cells, the most a workbook shows, raised
      the extension host's peak by 1,196 MB, the open file kept 888 MB (its own
      23 MB included), and the host stopped for 1.6 seconds to take it in.
      With long texts that bring it just under the 256 MB limit: 1,466 MB,
      1,012 MB and 1.7 seconds.
    - Formula cells cost more. Before 0.5.6 only the reader's memory limit
      bounded them: an 18 MB file of 4,000,000 rows of a short shared formula
      raised the peak by 2,590 MB, kept 1,366 MB and stopped the host for 18
      seconds. Now the formula limits above bound them: such a file opens
      with its first 1,048,576 rows, read-only. At that limit a file of one
      shared formula raised the peak by 821 MB, kept 396 MB and stopped the
      host for 7.6 seconds, through the whole open path (see "Bounds on what
      a file can make the extension host hold").
    - Formulas mixed with short cells: each formula counts as 12 cells
      against the 20,000,000. At that bound, 666,666 rows of one shared
      formula and 18 numbers raised the peak by 1,357 MB, kept 685 MB and
      stopped the host for 5.6 seconds (the peak leaves out the reader's
      answer, about 120 MB here, and "kept" the file's own 51 MB; see the
      table below). The reader itself peaked at
      2,989 MB on this file, close to its 3,072 MB limit, so it may be
      refused by that limit instead.
    - A file of 243,000,000 characters of long text (27,000 cells of a
      9,006-character formula) raised the peak by 633 MB and kept 241 MB, and
      later was refused after it was read, by the bound on what the grid is
      sent. Now it opens with its first 11,100 rows, read-only, cut by the
      limit on formula text: 154 MB, 99 MB and 0.2 seconds, measured for the
      host's unpack alone, not the whole open path the bullets around this one
      give.
    - Sheets of 1,000,000 rows of one formula, of 1,000,000 rows of four
      columns and of 880,000 rows of 20 columns of numbers raised the peak by
      956 MB, 427 MB and 1,096 MB, and stopped the host for 7.4, 0.8 and 2.3
      seconds, through the whole open path.
    - Date cells cost the most for each cell, because the grid is also sent
      each date's serial number. 6,000,000 date cells (a 22 MB file) raised
      the peak by 1,914 MB, kept 830 MB and stopped the host for 3.3 seconds;
      8,000,000 are refused at the reply limit. The peak leaves out the
      reader's answer, 245 MB here, and "kept" the file's own 22 MB (see the
      table below).
  - Before the library reads a workbook, the workbook is refused when a part
    unpacks to more than 512 MB, when its parts together unpack to more than
    1,024 MB, when a part does not hold the size its zip entry declares, and
    when its zip could be read in more than one way.
  - A `.tar.gz` that unpacks past 512 MB is not previewed.
  - A zip-based file (workbooks, Word, PowerPoint, EPUB, XMind, `.zip`) whose
    directory claims more entries than the file can hold is refused as damaged.
  - Every read of a zip-based file is held to the sizes its zip declares: one
    part may unpack to at most 512 MB, and all the parts one read unpacks to at
    most 1,024 MB together. A directory record that repeats the last one read
    under its name (the same data) is skipped, so the read gives what the
    `fflate` library alone gives; records of other names that point at one
    part's data are each counted. Previews of PowerPoint slide text keep their
    own lower limits. A `.zip` that is only listed is not affected. Extract
    skips a file of a `.zip`, `.7z` or `.rar` that needs more than 512 MB to
    read, writes the rest, and its message names what it skipped (each name cut
    to 80 characters, with control and direction characters shown as "?", as
    are the zero-width space and the tag characters some emoji flags use). A
    `.7z` or `.rar` file found larger than 512 MB as it is read, though listed
    smaller, is skipped the same way. Open refuses a file of an archive listed
    larger than 512 MB, and stops reading one of a `.7z` or `.rar` found larger
    as it is read. The list of a `.7z` or `.rar` may take at most 128 MB of
    7-Zip's or bsdtar's output, about 750,000 entries with short names.
    Extract reads a `.zip` in batches of up to 64 MB of files (a file larger
    than that is a batch of its own), and the 1,024 MB applies to each batch,
    not to the whole archive, so an archive of any total size extracts in
    full.
  - A workbook with more than 65,535 sheets is refused.
  - The grid is sent the whole file in one message, which VS Code turns into
    one piece of text. That text may take at most 256 MB (counted in
    characters, before the message is built). A file of any type the sheet
    editor opens (a CSV too) that is past it is refused with a message, and
    one that edits make larger says so in place of the grid. Measured on
    copies of a tenth or a twentieth of the size and scaled: 1,000,000 rows of
    four columns come to about 116 MB, 1,000,000 rows of one formula to about
    99 MB, and 20,000,000 short cells to about 120 MB. Files whose cells share
    one long formula come to far more than they hold. By the same scaling,
    two of the files measured above came to more and were refused: 4,000,000
    rows of a 30-character shared formula (about 398 MB) and 27,000 cells of a
    9,006-character one (about 487 MB). The formula limits now cut both
    before that, so they open in part, read-only. The process that reads a
    workbook counts the part of the message it can see (cells, formulas and
    sheet names) and refuses a workbook past the bound there, so the
    extension host does not take it in: 9,000 cells of one 32,000-character
    text, a 42 KB file, are refused that way. Counting takes about as
    long as building the text would. Measured on 100,000 rows and scaled to
    1,000,000, not run at that size: 0.4 to 0.7 seconds. A cell edit is sent
    to the grid as a small change, so the grid stays shown and editable while
    cell edits take it past the bound. It is hidden, with the reason, at the
    next send of the whole sheet (a row or column inserted or deleted, the tab
    shown again, a reload); it then takes no edits, and comes back when an undo
    or redo makes it fit. A backup VS Code takes while a grid is hidden as too
    large cannot be restored here: it is refused as too large to show, and the
    file on disk is unchanged. The process that reads the workbook counts the
    message as the extension host would build it, so it can refuse a backup
    the host itself would just have taken. The previews of other files (archives, Word,
    PowerPoint) are held to the same bound, with their bytes counted as VS Code
    sends them.
- **Extract** skips any file that would be written through a symbolic link
  already in the chosen folder, and the message says how many were skipped.

## Performance

Bitwise operators alone do not speed up much in JavaScript. The gains come from packing whole numbers into one value and from compact arrays, so every change in the 0.5.1 pass was benchmarked before and after, and any change without a measurable gain was reverted. The search looked at the code that runs once per cell, per byte, or per sample. The figures below come from generated 50,000-row files on one WSL2 machine, best of several runs.

| What | 0.5.0 | 0.5.1 |
|------|------:|------:|
| Parse a 50,000 x 10 CSV | 45.6 ms | 11.2 ms |
| Memory kept by that CSV (JS heap) | 42.7 MB | 20.4 MB |
| Process memory with that CSV open | 166 MB | 94 MB |
| Save an edited 1000 x 500 `.mat` variable | 176 ms | 29 ms |
| Peak process memory during that save | 536 MB | 143 MB |
| Memory kept by an open `.mat` (JS heap) | 38.7 MB | 29.1 MB |
| Memory kept by a 50,000-row `.xlsx` with shared strings | 46.6 MB | 33.8 MB |
| Find with 167,463 matches | 95.9 ms | 21.3 ms |
| Memory kept by those matches | 20.4 MB | 6.3 MB |
| Checksum a 20 MB Word package on save | 31 ms | 1.5 ms |

Search matches are stored as one number per cell, `row * width + col`. It is plain arithmetic, not a bit shift, because an Excel address needs 34 bits and JavaScript bit operators work on 32. A test checks a key above 2^32.

A 50,000-row `.xlsx` still peaks near 290 MB of process memory while SheetJS reads it. Since 0.5.6 that is the reader's own process: the extension host peaked near 162 MB, and about 28 MB stayed in its heap while the file was open (35 MB with memory outside the heap; median of 3 opens of the final 0.5.6 code, see below). These changes were tried and reverted because they made no measurable difference: numeric keys for the formula cache, one shared key string, the SheetJS `cellText` and `cellHTML` options, pre-sized `.mat` rows, and reading the workbook layout before the cells.

### Reading workbooks in a separate process (0.5.6)

From 0.5.6 the `xlsx` library reads workbooks in a process of its own (see Size limits). Median of 3 opens through the tests' stand-in for VS Code, each in a new process, on one WSL2 machine with 16 GB and Node 26: "in the host" is the code from before that change, "own process" the final 0.5.6 code. The peaks are of each process; "together" is the largest sum of the two measured at the same moment. "Host stop" is the longest the extension host's timers were held during the open.

| File | Open, in the host | Open, own process | Peak, in the host | Peak now: host / reader / together | Host stop now | Host after close, before / now |
|------|------:|------:|------:|------:|------:|------:|
| Small `.xlsx` | 18 ms | 182 ms | 79 MB | 77 / 75 / 151 MB | 35 ms | 79 / 77 MB |
| 50,000 rows | 1,054 ms | 1,311 ms | 293 MB | 162 / 292 / 394 MB | 107 ms | 263 / 142 MB |
| 1,000,000 rows, one formula column | 14.3 s | 23.4 s | 1,255 MB | 1,075 / 1,881 / 1,971 MB | 5.5 s | 950 / 624 MB |
| 1,000,000 rows, four columns | 23.4 s | 34.6 s | 2,320 MB | 1,354 / 2,677 / 2,864 MB | 6.5 s | 1,628 / 818 MB |

Most of the extra time on the large sheets is the copy of the opened sheet from the reader to the extension host, which the host takes in at once: for these two sheets it stopped for 4.9 to 6.6 seconds over the runs. Before, it stopped for the whole read. A model just under the 256 MB reply limit (26,000 cells of distinct 10,000-character texts, a 260,451,774-byte answer) raised the host's peak by 641 to 676 MB, stopped it for 382 to 431 ms, and the open file held 255 MB.

### Bounds on what a file can make the extension host hold (0.5.6)

Each bound is counted in the process that reads the workbook, so a file past it costs the host what a file at it costs. Measured on one WSL2 machine with Node 26: the real reader on a generated file, then the host's whole open path in a new process. That path is checking and unpacking the reader's answer, building the grid's message and counting its characters (as the open does), and building it again and turning it into JSON (as the post to the grid does). "Peak" is how far that process's peak rose, "kept" what the open model held in heap and outside it after garbage collection, "stop" the time of those steps together, for which the host's thread is held. Two things are left out. The measuring script reads the reader's answer and the file before it takes its starting point, so each peak is low by the answer's size: about 27 MB for the empty rows, 71 MB at the formula bound, 116 to 123 MB for the formulas with numbers, and 245 MB for 6,000,000 dates. And "kept" leaves out the file's own bytes, which the open model also holds: up to 51 MB (under 1 MB for the empty-row and names files). The largest real values come from the 835 files of the Apache POI project's spreadsheet test data (790 open).

| Shape | Bound | At the bound: peak / kept / stop | Just under | Just past | Largest real value | Bound / real |
|------|------:|------:|------:|------:|------:|------:|
| Empty rows (one cell at the last row of each sheet) | 2,097,152 rows | 432 MB / 256 MB / 1.1 s | 2,000,000 rows: 443 / 244 MB / 0.9 s | 3 sheets: third not shown, 437 / 256 MB / 1.2 s | 65,536 rows | 32 |
| One short shared formula a row | 1,048,576 formulas | 821 MB / 396 MB / 7.6 s | 1,000,000 rows open in full: 956 / 381 MB / 7.4 s | 1,100,000 rows: cut at 1,048,576, 989 / 324 MB / 6.2 s | 16,702 formulas | 63 |
| A cross-sheet and an array formula a row | 1,048,576 formulas | 524,288 rows (the cut file below) | 500,000 rows: 919 / 320 MB / 5.4 s | 540,000 rows: cut at 524,288, 899 / 292 MB / 5.7 s | 16,702 formulas | 63 |
| Long unique formulas (about 215 characters) | 100,000,000 characters | 464,995 rows (the cut file below) | 400,000 rows: 852 / 241 MB / 2.6 s | 480,000 rows: cut at 464,995, 886 / 242 MB / 2.8 s | 1,962,586 characters | 51 |
| A shared formula and 18 numbers a row (a formula counts as 12 cells) | 20,000,000 cells | 666,666 rows: 1,357 MB / 685 MB / 5.6 s | 600,000 rows: 1,240 / 621 MB / 5.3 s | 700,000 rows: not measured, the reader passed the 3 GB the measurement allows | | |
| Defined names | 100,000 names | 37 MB / 18 MB / 58 ms | 99,000: 37 / 17 MB / 63 ms | 100,001: first 100,000 kept, read-only, 38 / 18 MB / 61 ms | 5,529 names | 18 |
| Grid message (one 32,000-character text in many cells) | 268,434,432 characters | | 8,300 cells open: 541 / 1 MB / 0.6 s | 8,400 cells: refused in the reader, nothing sent | | |

1,000,000 rows of a shared formula and 8 numbers, also at the cell bound, cost 1,394 MB / 646 MB / 6.9 s. In the formula rows most of the stop is taking in the reader's answer: on the 1,048,576-formula file, V8's deserialize took about 2.2 s, the check of the answer's shape about 0.8 s and building the model about 1.5 s, against 0.8 s to count the grid's message and 1.1 s to build it again and turn it into JSON.

None of the 835 files is cut by these bounds, and each opens with the same sheets, cells, names and read-only state as before them (compared by a hash of each).

Shapes that needed no new bound, with their cost now (the same as before): a dimension of the whole sheet with two cells (the 20,000,000-cell cap) 324 to 329 MB peak, 305 MB kept, 1.1 s; 5,000 sheets 14 MB, 4 MB, 19 ms (65,535 sheets is the cap); 100,000 merged ranges, which are not sent, nothing; one long shared text in many cells, sent once, about 1 MB until the grid message bound. Before 0.5.6's bounds, the empty-row shape cost the host 128 MB kept for each full sheet, up to 20 sheets by the cell cap (about 2,560 MB, not run at that size; 4 sheets measured 1,015 MB peak and 512 MB kept), and formula cells were bounded only by the reader's memory (4,000,000 rows: 2,590 MB peak, 1,366 MB kept, 18 s). The worst short-cell case measured for 0.5.5, 20,000,000 cells with long texts just under the reply limit, raised the peak by 1,466 MB and kept 1,012 MB in the host's unpack alone; through the whole path, 880,000 rows of 20 numbers (17,600,000 cells) raised it by 1,096 MB and kept 762 MB. Each formula case at its bound keeps less than either and peaks below 1,466 MB. Date cells cost more, because the grid is also sent each date's value: 2,000,000 date cells 839 MB / 277 MB / 1.0 s, 6,000,000 1,914 MB / 830 MB / 3.3 s, and 8,000,000 are refused at the reply limit.

### Memory over a working day (0.5.6)

`npm run soak` (`scripts/soak.js`, not in the package) replays a day in rounds against the tests' stand-in for VS Code: each round opens, edits, saves and closes a `.csv`, a generated 3,000-row `.xlsx`, a `.mat`, a `.docx` (in its text editor) and a `.pptx` (its slide text), reloads an `.xlsx` changed on disk, and runs the grid's Find. After each round it forces garbage collection and records the JS heap, external memory, timers and handles, child processes, file watchers and their listeners, reads waiting, documents not collected, the lazily loaded modules and the extension's entries in Node's module cache. It prints the trend of each over the second half of the run and exits with 1 when one grows past its threshold: for the heap, 0.008 MB a round in runs of 80 rounds or more and 0.02 in shorter ones, whose trends are noisier, so a shorter run can miss a leak of about 0.02 MB a round. Measured on one WSL2 machine with Node 26, median of 5 runs of 200 rounds:

| | Before the idle release | With it |
|------|------:|------:|
| JS heap after activation | 5.0 MB | 5.1 MB |
| JS heap after the first round | 10.9 MB | 11.0 MB |
| JS heap after 200 rounds | 12.9 MB | 13.1 MB |
| JS heap after 200 rounds, each followed by an idle gap | 12.9 MB | 10.9 MB |
| JS heap after 200 rounds, notifications left up | | 13.3 MB |
| External memory after the idle gap | 3.9 MB | 3.3 MB |
| Opening the `.csv` (median of the rounds) | 2.0 ms | 1.4 ms, or 9.4 ms after a release |

The column before the idle release was measured with the first version of the soak, which made a provider for each file; the column with it, on the final code with the soak described here, which runs the development build. No measure grew round after round: the heap's trend was 0.0027 MB a round, 0.0022 with idle gaps and 0.0038 with notifications left up, against the threshold of 0.008, and every count stayed flat (no reader process, watcher, listener or document left behind). With notifications left up, the soak found each "Undo save" offer of a closed Word preview holding that preview, about 13 KB a save of the soak's small `.docx`: the heap reached 15.8 MB after 200 rounds instead of 13.1 MB. Its trend, 0.016 MB a round, was under the threshold of 0.02 the soak then used for every run, so the soak said "flat" and the leak showed only in the heap figure; that is why runs of 80 rounds or more now use 0.008: on the code before the fix a run of 200 rounds now gives 0.0157 and exits with 1. The offer now holds only the file's name and a handle the preview empties when it closes. With `--plant-leak` the self-check (40 rounds) found the planted heap, watcher and listener growing. In five further runs of 50 rounds with idle gaps, the heap at the end was 11.77 to 12.46 MB before the idle release and 10.49 to 10.50 MB with it, so its gain is larger than the spread between runs.

The code loaded on first use (SheetJS in `workbook.js`, the Word editor and the PowerPoint controller) is now given back 5 to 10 minutes after the last file that needs it is closed, and loaded again by the next one: about 6 to 18 ms for `workbook.js` (see below). It is kept while any sheet document lives (unsaved, saving, backing up or reloading), while a file is read, while a Word preview is open or a save of it runs, and while a deck preview is open. The PowerPoint controller is also kept once PowerPoint has exported a deck in the session, because its slide images are reused when a deck opens again. After a release its functions are collected, but about 2.5 MB of heap (2.3 to 2.7 MB) stays until V8 runs a collection that reduces memory; writing a heap snapshot runs one, so a snapshot shows none of it. Loading `workbook.js` again takes about 6 ms while that copy is there, about 18 ms once it is gone, and about 33 ms in a new process. These are for the build the package ships (`npm run build`, minified), median of 5 runs; the development build the tests and the soak use is larger and slower to load (about 8, 21 and 35 ms, and 3.1 MB).

What the soak cannot see: the webviews, VS Code's own processes, the reader's child process (only counted), and the Windows-only paths (PowerShell and PowerPoint). Those are measured in real VS Code on Windows. Notifications are answered at once, or with `--pending-replies` left up for the whole run, but never answered late; a late answer after a release is covered by the tests. One provider of each kind runs the whole day, as in VS Code, but what VS Code's own objects hold of them (tabs, the extension's context) is not modelled. With `--plant-leak` the self-check plants 100 KB of heap and one file watcher with a listener a round, and requires all three to be found growing.

## Building from source

```bash
npm install
npm run build       # bundles the extension into dist/
npm run package     # produces the .vsix (needs @vscode/vsce)
```

The tests build their sample files in code and need only Node:

```bash
npm test     # builds, then runs every test/*.test.js with node --test
```

The live PowerPoint test is skipped unless `SVE_POWERPOINT=1` and `SVE_PPTX_DECK`
are set.

## License

Apache-2.0, see `LICENSE` and `NOTICE`. Bundled libraries keep their own
licenses; see `ThirdPartyNotices.txt`.
