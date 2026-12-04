// Custom editor for spreadsheets (.xlsx .xlsm .xlsb .xls .ods .csv .tsv .mat).
// The model lives in the extension host; the webview grid sends edits, which
// become VS Code undo/redo steps.
import * as vscode from "vscode";
import * as path from "path";
import type * as WorkbookModule from "./workbook";
import type { CellNote, Model } from "./workbook";
import { loadInMatlab, setActiveMat } from "../matlab";
import { isIndex, isObject, nonce } from "../util";

// SheetJS is ~500 KB, so it lives in dist/workbook.js and loads on first use.
let workbookModule: typeof WorkbookModule | undefined;
function workbook(): typeof WorkbookModule {
  return (workbookModule ??= require(path.join(__dirname, "workbook.js")));
}

/** Cells one undo or redo step changed, so the webview can patch its copy instead of reloading. */
export interface CellsDiff {
  sheet: number;
  updates: [number, number, string][];
}

interface Edit {
  label: string;
  /** Returns the changed cells when they are few; otherwise the whole model is sent again. */
  redo(): CellsDiff | void;
  undo(): CellsDiff | void;
}

/** Most cells one paste may carry, to bound the work a webview can trigger. */
const MAX_PASTE_CELLS = 1_000_000;

export class SheetDocument implements vscode.CustomDocument {
  private readonly _onDidChange = new vscode.EventEmitter<vscode.CustomDocumentEditEvent<SheetDocument>>();
  readonly onDidChangeCustomDocument = this._onDidChange.event;
  private readonly _onModelChanged = new vscode.EventEmitter<CellsDiff | undefined>();
  /**
   * Fires when the model changed outside the webview (undo, redo, revert, paste, structure).
   * Carries the changed cells when only a few changed; undefined means "send everything".
   */
  readonly onModelChanged = this._onModelChanged.event;

  /** For each question or note and file: the cell keys (see CellNote) already asked or told about. */
  private readonly seenCells = new Map<string, Set<string>>();
  /**
   * Losses the user agreed to, so each is asked about once per document:
   * "rewrite" (this file rebuilt from its cell values, after a row or column
   * move or an edit the original package cannot take) and "convert:<type>"
   * (Save As another workbook type).
   */
  private readonly accepted = new Set<string>();
  /** The sheet on screen, as the webview last reported it: Save As .csv writes this one. */
  activeSheet = 0;

  private constructor(
    readonly uri: vscode.Uri,
    public model: Model,
  ) {}

  static async create(uri: vscode.Uri, backupId: string | undefined): Promise<SheetDocument> {
    const source = backupId ? vscode.Uri.parse(backupId) : uri;
    let bytes: Uint8Array;
    try {
      bytes = await vscode.workspace.fs.readFile(source);
    } catch (err) {
      if (!backupId) throw err;
      bytes = await vscode.workspace.fs.readFile(uri);
    }
    return new SheetDocument(uri, workbook().parseModel(bytes, workbook().fileTypeOf(uri.path)));
  }

  applyEdit(edit: Edit): void {
    edit.redo();
    this._onDidChange.fire({
      document: this,
      label: edit.label,
      undo: () => {
        this._onModelChanged.fire(edit.undo() || undefined);
      },
      redo: () => {
        this._onModelChanged.fire(edit.redo() || undefined);
      },
    });
  }

  notifyModelChanged(): void {
    this._onModelChanged.fire(undefined);
  }

  /** Show `diff` in the webview without an edit: puts back cells it changed before an edit was refused. */
  showCells(diff: CellsDiff): void {
    this._onModelChanged.fire(diff);
  }

  /** True when saving this document in place patches its original .xlsx/.xlsm package. */
  get keepsPackage(): boolean {
    return !!this.model.xlsx && this.model.xlsx.fileType === this.model.fileType;
  }

  /**
   * Ask once per document before something makes a save rebuild the workbook
   * from its cell values. Resolves true when the user agreed (now or before).
   */
  async confirmRewrite(kind: string, message: string, action: string): Promise<boolean> {
    if (this.accepted.has(kind)) return true;
    const choice = await vscode.window.showWarningMessage(message, { modal: true }, action);
    if (choice !== action) return false;
    this.accepted.add(kind);
    return true;
  }

  async save(): Promise<void> {
    await this.saveAs(this.uri);
  }

  async saveAs(target: vscode.Uri): Promise<void> {
    const wb = workbook();
    const type = wb.fileTypeOf(target.path);
    const model = wb.FILE_TYPES.has(type) ? wb.retarget(this.model, type, this.activeSheet) : this.model;
    const result = wb.serializeModel(model);
    // A save that loses formatting asks first; nothing is written if the user says no.
    const kind = model.convertedFrom ? `convert:${model.fileType}` : "rewrite";
    if (result.warning && !(await this.confirmRewrite(kind, `${result.warning} Save anyway?`, "Save anyway"))) {
      throw new Error("Save cancelled: the workbook was left unchanged.");
    }
    // The answer holds for the file it was given for: a Save As copy in UTF-8 does not make this file UTF-8.
    const inPlace = target.toString() === this.uri.toString();
    const encodingKind = inPlace ? "encoding" : `encoding:${target.toString()}`;
    // Asked for each file and sheet: another sheet written to the same file is another loss.
    const sheetKind = `sheet:${target.toString()}:${model.oneOf?.index}`;
    if (result.sheetWarning && !(await this.confirmRewrite(sheetKind, `${result.sheetWarning} Save anyway?`, "Save anyway"))) {
      throw new Error("Save cancelled: the file was left unchanged.");
    }
    const notes = result.cellNotes ?? {};
    if (notes.char && !(await this.confirmCells(`chars:${target.toString()}`, notes.char))) {
      throw new Error("Save cancelled: the file was left unchanged.");
    }
    if (result.encodingWarning && !(await this.confirmRewrite(encodingKind, `${result.encodingWarning} Save as UTF-8?`, "Save as UTF-8"))) {
      throw new Error("Save cancelled: the file was left unchanged.");
    }
    // Asked again for any cell the answer did not cover: an answer for one change is not one for another.
    if (notes.reread && !(await this.confirmCells(`reread:${target.toString()}`, notes.reread))) {
      throw new Error("Save cancelled: the file was left unchanged.");
    }
    await vscode.workspace.fs.writeFile(target, result.bytes);
    // The file is now in that encoding, so later saves write it the same way.
    if (inPlace && result.encoding && this.model.delimited) this.model.delimited.format.encoding = result.encoding;
    // Each note names the cells it has not named before for this file.
    for (const name of ["formula", "text", "value", "type", "formulaText", "bool"] as const) {
      const note = notes[name];
      if (note) this.noteCells(`${name}:${target.toString()}`, note);
    }
  }

  /** The keys of `note` not asked or told about before under `kind`. */
  private unseen(kind: string, note: CellNote): string[] {
    const seen = this.seenCells.get(kind);
    return seen ? note.keys.filter((k) => !seen.has(k)) : note.keys;
  }

  private remember(kind: string, keys: string[]): void {
    let seen = this.seenCells.get(kind);
    if (!seen) this.seenCells.set(kind, (seen = new Set()));
    for (const k of keys) seen.add(k);
  }

  /** Ask about the cells of `note` not asked about before; true when there were none or the user agreed. */
  private async confirmCells(kind: string, note: CellNote): Promise<boolean> {
    const keys = this.unseen(kind, note);
    if (keys.length === 0) return true;
    const choice = await vscode.window.showWarningMessage(`${note.text(keys)} Save anyway?`, { modal: true }, "Save anyway");
    if (choice !== "Save anyway") return false;
    this.remember(kind, keys);
    return true;
  }

  /** Tell about the cells of `note` not told about before. Not awaited: the save does not wait for the message. */
  private noteCells(kind: string, note: CellNote): void {
    const keys = this.unseen(kind, note);
    if (keys.length === 0) return;
    this.remember(kind, keys);
    void vscode.window.showWarningMessage(note.text(keys));
  }

  async revert(): Promise<void> {
    const bytes = await vscode.workspace.fs.readFile(this.uri);
    this.model = workbook().parseModel(bytes, workbook().fileTypeOf(this.uri.path));
    this._onModelChanged.fire(undefined);
  }

  async backup(destination: vscode.Uri): Promise<vscode.CustomDocumentBackup> {
    // An .xlsx/.xlsm backup holds the original package and the cell text, so restoring it is exact
    // and later saves still keep the formatting. Other formats back up as a normal save.
    await vscode.workspace.fs.writeFile(destination, workbook().backupBytes(this.model));
    return {
      id: destination.toString(),
      delete: async () => {
        try {
          await vscode.workspace.fs.delete(destination);
        } catch {
          /* already gone */
        }
      },
    };
  }

  dispose(): void {
    this._onDidChange.dispose();
    this._onModelChanged.dispose();
  }
}

type StructuralOp = "addRow" | "addCol" | "delRow" | "delCol";

export class SheetEditorProvider implements vscode.CustomEditorProvider<SheetDocument> {
  static readonly viewType = "sheetEditor.grid";

  private readonly _onDidChangeCustomDocument = new vscode.EventEmitter<
    vscode.CustomDocumentEditEvent<SheetDocument>
  >();
  readonly onDidChangeCustomDocument = this._onDidChangeCustomDocument.event;

  constructor(private readonly context: vscode.ExtensionContext) {}

  async openCustomDocument(uri: vscode.Uri, ctx: vscode.CustomDocumentOpenContext): Promise<SheetDocument> {
    const doc = await SheetDocument.create(uri, ctx.backupId);
    doc.onDidChangeCustomDocument((e) => this._onDidChangeCustomDocument.fire(e));
    const stray = workbook().strayByteCount(doc.model);
    if (stray > 0) {
      // Not awaited: the editor should open while the message is up.
      void vscode.window.showWarningMessage(
        `"${path.basename(uri.path)}" is UTF-8 except for ${stray === 1 ? "1 byte that is" : `${stray} bytes that are`} not valid UTF-8. ` +
          "The grid shows each as \ufffd, and saving as CSV or TSV writes them back unchanged.",
      );
    } else if (workbook().mixedEncoding(doc.model)) {
      void vscode.window.showWarningMessage(
        `"${path.basename(uri.path)}" is not clearly in one encoding: it holds bytes that are not UTF-8 and also characters that are. ` +
          "It is shown as Windows-1252, so its UTF-8 characters may show as two or three letters, such as \"Ã©\" for \"é\". " +
          "Saving as CSV or TSV writes the text you did not edit back as the same bytes.",
      );
    }
    return doc;
  }

  async resolveCustomEditor(doc: SheetDocument, panel: vscode.WebviewPanel): Promise<void> {
    const media = vscode.Uri.joinPath(this.context.extensionUri, "dist", "webview");
    panel.webview.options = { enableScripts: true, localResourceRoots: [media] };
    panel.webview.html = this.html(panel.webview, media);

    const sendModel = () =>
      panel.webview.postMessage({
        type: "init",
        fileType: doc.model.fileType,
        fileName: doc.uri.path.split("/").pop(),
        date1904: doc.model.date1904,
        sheets: doc.model.sheets.map((s) => ({
          name: s.name,
          cells: s.cells,
          editable: s.editable,
          note: s.note,
          fc: s.fc,
          kv: workbook().keptValues(s)?.kv,
          kf: workbook().keptFormulaKinds(s) ?? undefined,
        })),
      });

    const modelSub = doc.onModelChanged((diff) => {
      if (diff) panel.webview.postMessage({ type: "cells", sheet: diff.sheet, updates: diff.updates });
      else sendModel();
    });
    const messageSub = panel.webview.onDidReceiveMessage((msg) => {
      if (!isObject(msg) || typeof msg.type !== "string") return;
      switch (msg.type) {
        case "ready":
          sendModel();
          break;
        case "editCell":
          if (isIndex(msg.sheet) && isIndex(msg.row) && isIndex(msg.col) && typeof msg.value === "string") {
            this.editCell(doc, msg.sheet, msg.row, msg.col, msg.value);
          }
          break;
        case "paste":
          if (isIndex(msg.sheet) && isIndex(msg.row) && isIndex(msg.col) && Array.isArray(msg.values)) {
            this.paste(doc, msg.sheet, msg.row, msg.col, msg.values);
          }
          break;
        case "structural":
          if (isIndex(msg.sheet) && typeof msg.op === "string") {
            void this.structural(doc, msg.sheet, msg.op, isIndex(msg.index) ? msg.index : undefined);
          }
          break;
        case "activeSheet":
          if (isIndex(msg.sheet)) doc.activeSheet = msg.sheet;
          break;
        case "openInMatlab":
          loadInMatlab(doc.uri);
          break;
      }
    });

    // Keep the "Load into MATLAB" command pointed at the active .mat editor.
    const updateMatContext = () => {
      const isMat = doc.model.fileType === "mat";
      if (panel.active) setActiveMat(isMat ? doc.uri : undefined);
      vscode.commands.executeCommand("setContext", "sheetEditor.activeIsMat", isMat && panel.active);
    };
    updateMatContext();
    const viewStateSub = panel.onDidChangeViewState(updateMatContext);

    panel.onDidDispose(() => {
      messageSub.dispose();
      modelSub.dispose();
      viewStateSub.dispose();
      vscode.commands.executeCommand("setContext", "sheetEditor.activeIsMat", false);
    });
  }

  private editCell(doc: SheetDocument, si: number, row: number, col: number, value: string): void {
    const sheet = doc.model.sheets[si];
    if (!sheet || !sheet.editable) return;
    const before = sheet.cells[row]?.[col] ?? "";
    if (before === value) return;
    // A .mat cell takes only what its class can hold as typed; the grid shows the old value again.
    const problem = workbook().matCellProblem(doc.model, si, row, col, value);
    if (problem) {
      void vscode.window.showWarningMessage(problem);
      if (row < sheet.cells.length && col < sheet.cells[row].length) doc.showCells({ sheet: si, updates: [[row, col, before]] });
      else doc.notifyModelChanged();
      return;
    }
    // Workbooks stay rectangular; CSV rows keep their own length.
    const rectangular = doc.model.fileType !== "csv" && doc.model.fileType !== "tsv";
    // The step finds its sheet when it runs: after File: Revert, doc.model is a new model.
    // Rows and columns it adds are part of the step, so undo removes them and redo adds them again.
    let grown: { rows: number; rowLength: number } | null = null;
    doc.applyEdit({
      label: "Edit cell",
      redo: () => {
        const cells = doc.model.sheets[si]?.cells;
        if (!cells) return undefined;
        grown = { rows: cells.length, rowLength: cells[row]?.length ?? 0 };
        const width = cells[0]?.length || 1;
        while (cells.length <= row) cells.push(rectangular ? new Array(width).fill("") : []);
        while (cells[row].length <= col) cells[row].push("");
        cells[row][col] = value;
        return { sheet: si, updates: [[row, col, value]] };
      },
      undo: () => {
        const cells = doc.model.sheets[si]?.cells;
        if (!cells || !cells[row] || col >= cells[row].length) return undefined;
        cells[row][col] = before;
        const was = grown;
        grown = null;
        const addedRows = !!was && cells.length > was.rows;
        const addedCols = !!was && row < was.rows && cells[row].length > was.rowLength;
        if (!addedRows && !addedCols) return { sheet: si, updates: [[row, col, before]] };
        // Take back the rows and columns the edit added; the webview gets the whole model again.
        if (addedCols) cells[row].length = was!.rowLength;
        if (addedRows) cells.length = was!.rows;
        return undefined;
      },
    });
  }

  private paste(doc: SheetDocument, si: number, row: number, col: number, values: unknown[]): void {
    const sheet = doc.model.sheets[si];
    if (!sheet || !sheet.editable) return;
    const block: string[][] = [];
    let count = 0;
    for (const r of values) {
      if (!Array.isArray(r)) return;
      const line: string[] = [];
      for (const v of r) {
        if (typeof v !== "string") return;
        line.push(v);
      }
      count += line.length;
      if (count > MAX_PASTE_CELLS) return;
      block.push(line);
    }
    if (block.length === 0) return;
    const problem = workbook().matPasteProblem(doc.model, si, row, col, block);
    if (problem) {
      void vscode.window.showWarningMessage(problem);
      doc.notifyModelChanged();
      return;
    }

    // A .mat variable keeps its size: paste is clipped to it.
    // The undo step keeps only the overwritten block, not copies of the sheet.
    const step = workbook().pasteStep(sheet.cells, row, col, block, doc.model.fileType === "mat");
    // The step finds its sheet when it runs: after File: Revert, doc.model is a new model.
    doc.applyEdit({
      label: "Paste",
      redo: () => {
        const cells = doc.model.sheets[si]?.cells;
        if (cells) step.redo(cells);
      },
      undo: () => {
        const cells = doc.model.sheets[si]?.cells;
        if (cells) step.undo(cells);
      },
    });
    doc.notifyModelChanged();
  }

  private async structural(doc: SheetDocument, si: number, op: string, index: number | undefined): Promise<void> {
    const sheet = doc.model.sheets[si];
    if (!sheet || !sheet.editable) return;
    if (op !== "addRow" && op !== "addCol" && op !== "delRow" && op !== "delCol") return;
    if ((op === "delRow" || op === "delCol") && index === undefined) return;
    const problem = workbook().matOpProblem(doc.model, si, op);
    if (problem) {
      void vscode.window.showWarningMessage(problem);
      return;
    }
    const probe = workbook().structuralStep(sheet.cells, op as StructuralOp, index);
    if (!probe) return;
    // The original package cannot follow cells that move, so ask before the op, not after the save.
    if (probe.movesCells && doc.keepsPackage) {
      const what = op === "addRow" ? "Inserting a row" : op === "addCol" ? "Inserting a column" : op === "delRow" ? "Deleting a row" : "Deleting a column";
      const message =
        `${what} here moves cells that the original workbook cannot follow, so saving will rebuild ` +
        `"${path.basename(doc.uri.path)}" from its cell values. ${workbook().rewriteNote(doc.model.fileType)} Continue?`;
      if (!(await doc.confirmRewrite("rewrite", message, "Continue"))) return;
    }
    // The sheet may have changed while the question was open; plan the step on what is there now.
    if (doc.model.sheets[si] !== sheet) return;
    const step = workbook().structuralStep(sheet.cells, op as StructuralOp, index);
    if (!step) return;
    // Formulas on every sheet that point at cells that moved are adjusted with them.
    const refs = workbook().referenceStep(doc.model, si, step);
    doc.applyEdit({
      label: op,
      redo: () => {
        const now = doc.model.sheets[si];
        if (!now) return;
        step.redo(now.cells);
        refs.redo(doc.model);
        // Cells that moved are logged, so the next save rewrites this sheet instead of patching it.
        workbook().noteMove(now, step, true);
      },
      undo: () => {
        const now = doc.model.sheets[si];
        if (!now) return;
        refs.undo(doc.model);
        step.undo(now.cells);
        workbook().noteMove(now, step, false);
      },
    });
    doc.notifyModelChanged();
  }

  saveCustomDocument(doc: SheetDocument): Thenable<void> {
    return doc.save();
  }
  saveCustomDocumentAs(doc: SheetDocument, target: vscode.Uri): Thenable<void> {
    return doc.saveAs(target);
  }
  revertCustomDocument(doc: SheetDocument): Thenable<void> {
    return doc.revert();
  }
  backupCustomDocument(doc: SheetDocument, ctx: vscode.CustomDocumentBackupContext): Thenable<vscode.CustomDocumentBackup> {
    return doc.backup(ctx.destination);
  }

  private html(webview: vscode.Webview, media: vscode.Uri): string {
    const uri = (f: string) => webview.asWebviewUri(vscode.Uri.joinPath(media, f));
    const n = nonce();
    return `<!DOCTYPE html>
<html lang="en">
<head>
  <meta charset="UTF-8" />
  <meta name="viewport" content="width=device-width, initial-scale=1.0" />
  <meta http-equiv="Content-Security-Policy" content="default-src 'none'; style-src ${webview.cspSource} 'unsafe-inline'; script-src 'nonce-${n}';" />
  <link href="${uri("grid.css")}" rel="stylesheet" />
  <title>Sheet Editor</title>
</head>
<body>
  <div id="toolbar">
    <span id="filename"></span>
    <span id="spacer"></span>
    <button id="addRow" title="Add row below selection">+ Row</button>
    <button id="addCol" title="Add column right of selection">+ Col</button>
    <button id="delRow" title="Delete selected row">− Row</button>
    <button id="delCol" title="Delete selected column">− Col</button>
    <button id="matlabBtn" class="matlab" title="Load this .mat into a live MATLAB workspace (uses the official MATLAB extension)" style="display:none">▶ Load in MATLAB</button>
    <input id="search" type="text" placeholder="Find…" />
    <span id="matches"></span>
    <span id="status"></span>
  </div>
  <div id="fbar"><span id="fname"></span><span id="fxl">fx</span><input id="fx" type="text" spellcheck="false" placeholder="Value or formula, e.g. =SUM(A1:A5)" /></div>
  <div id="grid-wrap"><div id="grid"></div></div>
  <div id="tabs"></div>
  <script nonce="${n}" src="${uri("formula.js")}"></script>
  <script nonce="${n}" src="${uri("grid.js")}"></script>
</body>
</html>`;
  }
}
