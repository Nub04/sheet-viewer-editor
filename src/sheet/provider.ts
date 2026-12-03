// Custom editor for spreadsheets (.xlsx .xlsm .xlsb .xls .ods .csv .tsv .mat).
// The model lives in the extension host; the webview grid sends edits, which
// become VS Code undo/redo steps.
import * as vscode from "vscode";
import * as path from "path";
import type * as WorkbookModule from "./workbook";
import type { Model } from "./workbook";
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

  /** Each kind of warning is shown at most once per document, so one cannot hide the other. */
  private readonly shownWarnings = new Set<string>();
  /**
   * Losses the user agreed to, so each is asked about once per document:
   * "rewrite" (this file rebuilt from its cell values, after a row or column
   * move or an edit the original package cannot take) and "convert:<type>"
   * (Save As another workbook type).
   */
  private readonly accepted = new Set<string>();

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
    const model = wb.FILE_TYPES.has(type) ? wb.retarget(this.model, type) : this.model;
    const result = wb.serializeModel(model);
    // A save that loses formatting asks first; nothing is written if the user says no.
    const kind = model.convertedFrom ? `convert:${model.fileType}` : "rewrite";
    if (result.warning && !(await this.confirmRewrite(kind, `${result.warning} Save anyway?`, "Save anyway"))) {
      throw new Error("Save cancelled: the workbook was left unchanged.");
    }
    await vscode.workspace.fs.writeFile(target, result.bytes);
    if (result.formulaWarning) this.warnOnce("formula", result.formulaWarning);
    if (result.textWarning) this.warnOnce("text", result.textWarning);
  }

  private warnOnce(kind: string, message: string): void {
    if (this.shownWarnings.has(kind)) return;
    this.shownWarnings.add(kind);
    // Not awaited: the save should not wait for the user to dismiss the message.
    void vscode.window.showWarningMessage(message);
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
        sheets: doc.model.sheets.map((s) => ({
          name: s.name,
          cells: s.cells,
          editable: s.editable,
          note: s.note,
          fc: s.fc,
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
    // Workbooks stay rectangular; CSV rows keep their own length.
    const rectangular = doc.model.fileType !== "csv" && doc.model.fileType !== "tsv";
    const width = sheet.cells[0]?.length || 1;
    while (sheet.cells.length <= row) sheet.cells.push(rectangular ? new Array(width).fill("") : []);
    while (sheet.cells[row].length <= col) sheet.cells[row].push("");
    const before = sheet.cells[row][col];
    if (before === value) return;
    doc.applyEdit({
      label: "Edit cell",
      redo: () => {
        sheet.cells[row][col] = value;
        return { sheet: si, updates: [[row, col, value]] };
      },
      undo: () => {
        sheet.cells[row][col] = before;
        return { sheet: si, updates: [[row, col, before]] };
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

    // A .mat variable keeps its size: paste is clipped to it.
    // The undo step keeps only the overwritten block, not copies of the sheet.
    const step = workbook().pasteStep(sheet.cells, row, col, block, doc.model.fileType === "mat");
    doc.applyEdit({
      label: "Paste",
      redo: () => step.redo(sheet.cells),
      undo: () => step.undo(sheet.cells),
    });
    doc.notifyModelChanged();
  }

  private async structural(doc: SheetDocument, si: number, op: string, index: number | undefined): Promise<void> {
    const sheet = doc.model.sheets[si];
    if (!sheet || !sheet.editable) return;
    if (op !== "addRow" && op !== "addCol" && op !== "delRow" && op !== "delCol") return;
    if ((op === "delRow" || op === "delCol") && index === undefined) return;
    const probe = workbook().structuralStep(sheet.cells, op as StructuralOp, index);
    if (!probe) return;
    // The original package cannot follow cells that move, so ask before the op, not after the save.
    if (probe.movesCells && doc.keepsPackage) {
      const what = op === "addRow" ? "Inserting a row" : op === "addCol" ? "Inserting a column" : op === "delRow" ? "Deleting a row" : "Deleting a column";
      const message =
        `${what} here moves cells that the original workbook cannot follow. Saving will then rebuild ` +
        `"${path.basename(doc.uri.path)}" from its cell values and drop its formatting, tables, charts, ` +
        "pivot tables, comments and macros. Continue?";
      if (!(await doc.confirmRewrite("rewrite", message, "Continue"))) return;
    }
    // The sheet may have changed while the question was open; plan the step on what is there now.
    if (doc.model.sheets[si] !== sheet) return;
    const step = workbook().structuralStep(sheet.cells, op as StructuralOp, index);
    if (!step) return;
    // Cells that moved are counted, so the next save rewrites this sheet instead of patching it.
    const shift = step.movesCells ? 1 : 0;
    doc.applyEdit({
      label: op,
      redo: () => {
        step.redo(sheet.cells);
        sheet.shifts = (sheet.shifts ?? 0) + shift;
      },
      undo: () => {
        step.undo(sheet.cells);
        sheet.shifts = (sheet.shifts ?? 0) - shift;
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
