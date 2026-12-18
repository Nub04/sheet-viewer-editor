// Custom editor for spreadsheets (.xlsx .xlsm .xlsb .xls .ods .csv .tsv .mat).
// The model lives in the extension host; the webview grid sends edits, which
// become VS Code undo/redo steps.
import * as vscode from "vscode";
import * as path from "path";
import type * as WorkbookModule from "./workbook";
import type { CellNote, Model } from "./workbook";
import { loadInMatlab, setActiveMat } from "../matlab";
import { isIndex, isObject, nonce } from "../util";
import { hashOf, watchFile } from "./diskWatch";
import { MAX_POST_CHARS, countText } from "./limits";
import { jsonChars } from "../postSize";
import { shownError, shownName, shownText, statusText } from "../shown";
import { IdleRelease, idleTimersForTesting, unloadFile } from "../idleRelease";

// SheetJS is ~500 KB, so it lives in dist/workbook.js and loads on first use. It is given back
// when idle (see idleRelease.ts): only while no sheet document lives, no open is reading and no
// read runs or waits. A document lives from its read until VS Code disposes it, so it covers its
// edits, saves, backups and reloads.
let workbookModule: typeof WorkbookModule | undefined;
let liveDocuments = 0;
/** Opens still reading, and saves, reverts and backups still running. */
let workbookHolds = 0;
const workbookRelease = new IdleRelease({
  loaded: () => workbookModule !== undefined,
  busy: () => {
    if (liveDocuments > 0 || workbookHolds > 0) return true;
    const reads = workbookModule?.readState();
    return reads !== undefined && (reads.running || reads.waiting > 0);
  },
  release: () => {
    workbookModule = undefined;
    unloadFile(path.join(__dirname, "workbook.js"), true);
  },
});
/** Keeps workbook.js loaded until `work` settles. */
function holdingWorkbook<T>(work: () => Thenable<T>): Promise<T> {
  workbookHolds++;
  return Promise.resolve()
    .then(work)
    .finally(() => {
      workbookHolds--;
      workbookRelease.touch();
    });
}
function workbook(): typeof WorkbookModule {
  workbookRelease.touch();
  return (workbookModule ??= require(path.join(__dirname, "workbook.js")));
}

/** Ends every workbook read still running or waiting, and kills its child process (see readProcess.ts): the extension is stopping. */
export function stopWorkbookReads(): void {
  workbookModule?.stopAllReads();
  workbookModule?.stopAllWrites();
}

/** The extension is stopping: no more release checks for workbook.js. */
export function stopSheetIdleRelease(): void {
  workbookRelease.stop();
}

/** Tests and the soak: the release of workbook.js, whether it is loaded, and the documents that keep it. */
export const sheetIdleForTesting = {
  release: workbookRelease,
  loaded: (): boolean => workbookModule !== undefined,
  liveDocuments: (): number => liveDocuments,
  holds: (): number => workbookHolds,
  timers: idleTimersForTesting,
};

/** How long a read runs or waits before a notification names its file and offers to cancel it. */
export const READ_PROGRESS_MS = 2000;

/** True for the error a read ends with when it was cancelled or its document closed (see readProcess.ts's ReadCancelled). */
function isCancelled(err: unknown): boolean {
  return err instanceof Error && err.name === "AbortError";
}

/** A read cancelled with Cancel in its notification, not by VS Code or a close. */
class CancelledInNotification extends Error {
  constructor() {
    super("Reading the file was cancelled.");
    this.name = "AbortError";
  }
}

/** Most characters of JSON one message to the grid may take (MAX_POST_CHARS; tests set less). */
let postLimit = MAX_POST_CHARS;
/** For tests: the bound on what the grid is sent, or the real one when `chars` is left out. */
export function setPostLimit(chars = MAX_POST_CHARS): void {
  postLimit = chars;
}

/** "256": `chars` as the MB the messages give, whole from 10 MB (the bound, 1 KB under 256 MB, is said as 256). */
export function mbOf(chars: number): string {
  const mb = chars / (1024 * 1024);
  return Number.isInteger(mb) || mb >= 10 ? countText(Math.round(mb)) : String(Number(mb.toPrecision(2)));
}

/** Why a grid is not sent, in the messages: the bound it would pass. */
const gridTooLarge = () => `its grid would take more than ${mbOf(postLimit)} MB of text to send to the editor`;

/** The message that sends `model` to the grid. Built from references: the texts are not copied. */
function gridMessage(model: Model, uri: vscode.Uri) {
  return {
    type: "init",
    fileType: model.fileType,
    fileName: uri.path.split("/").pop(),
    date1904: model.date1904,
    readOnly: workbook().readOnlyReason(model),
    // Defined names spelled like a cell, for the grid's formula engine (see refNamesOf).
    refNames: workbook().refNamesOf(model),
    sheets: model.sheets.map((s) => ({
      name: s.name,
      cells: s.cells,
      editable: s.editable,
      note: s.note,
      truncated: s.truncated,
      fc: s.fc,
      kv: workbook().keptValues(s)?.kv,
      kf: workbook().keptFormulaKinds(s) ?? undefined,
    })),
  };
}

/** Throws ReadRefused when `model`'s grid message would pass the bound: it could not be shown. */
function checkShowable(model: Model, uri: vscode.Uri): void {
  if (jsonChars(gridMessage(model, uri), postLimit) <= postLimit) return;
  throw new (workbook().ReadRefused)(
    `Sheet Editor cannot open "${shownName(uri.path)}": it is too large to show here (${gridTooLarge()}). The file is unchanged.`,
    "grid",
  );
}

/** Why a file was not read, as the editor shows it in place of the grid. */
function notRead(uri: vscode.Uri, err: unknown): { message: string; cancelled: boolean } {
  const name = path.basename(uri.path);
  if (err instanceof CancelledInNotification) return { message: `Reading "${name}" was cancelled. The file is unchanged.`, cancelled: true };
  const message = err instanceof Error ? err.message : String(err);
  // The limits' messages name the file and say it is unchanged; another error is the library's.
  return { message: message.startsWith("Sheet Editor ") ? message : `Sheet Editor could not read "${name}": ${message}`, cancelled: false };
}

/**
 * The model of `bytes`, the file `uri` (see workbook.ts's parseModel). Workbooks are read one at
 * a time in a child process, and one can take up to its time limit: a read that has run or
 * waited READ_PROGRESS_MS shows a notification with the file's name, what it waits for if it
 * waits, and Cancel, which ends this read (or takes it out of the queue) and no other. Rejects
 * with ReadCancelled when cancelled there or when `signal` aborts.
 */
async function readWithProgress(uri: vscode.Uri, bytes: Uint8Array, signal: AbortSignal, reload?: ReloadRead): Promise<Model> {
  // Cleaned (see shown.ts): the reader's refusals, the reading notification and the queue's
  // "Waiting for" all carry it, and some are shown as notifications.
  const name = shownName(uri.path);
  const own = new AbortController();
  const abort = () => own.abort();
  if (signal.aborted || reload?.replaced.signal.aborted) own.abort();
  signal.addEventListener("abort", abort, { once: true });
  reload?.replaced.signal.addEventListener("abort", abort, { once: true });
  let state = "Reading the file.";
  let report: ((message: string) => void) | undefined;
  const reading = workbook().parseModel(bytes, workbook().fileTypeOf(uri.path), {
    signal: own.signal,
    name,
    slot: reload?.slot,
    onState: (s) => {
      if (s === "reading" && reload) reload.started = true;
      state = s === "reading" ? "Reading the file." : `Waiting for ${s.behind === undefined ? "another file" : `"${s.behind}"`} to be read first.`;
      report?.(state);
    },
  });
  let ended = false;
  let byUser = false;
  const timer = setTimeout(() => {
    if (ended) return;
    void vscode.window.withProgress({ location: vscode.ProgressLocation.Notification, title: `Sheet Editor: "${name}"`, cancellable: true }, (progress, token) => {
      report = (message) => progress.report({ message });
      report(state);
      // Removed when the read ends, so the button does not keep the read and its error.
      const cancel = token.onCancellationRequested(() => {
        byUser = true;
        abort();
      });
      return reading.then(
        () => cancel.dispose(),
        () => cancel.dispose(),
      );
    });
  }, READ_PROGRESS_MS);
  try {
    return await reading;
  } catch (err) {
    throw byUser && isCancelled(err) ? new CancelledInNotification() : err;
  } finally {
    ended = true;
    clearTimeout(timer);
    signal.removeEventListener("abort", abort);
    reload?.replaced.signal.removeEventListener("abort", abort);
  }
}

/** A reload's read: aborted through `replaced` when a newer change comes before it starts. */
interface ReloadRead {
  replaced: AbortController;
  started: boolean;
  /** The document's place in the read queue (see ReadOptions.slot): a replaced read leaves it to the next. */
  slot: { place?: number };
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

/** Where a backup keeps the hash of the version on disk its edits are based on. */
function baseOf(backup: vscode.Uri): vscode.Uri {
  return vscode.Uri.parse(backup.toString() + ".base");
}

/** Data Wrangler's extension id and its editor for .csv .tsv .xls .xlsx. */
export const DATA_WRANGLER = "ms-toolsai.datawrangler";
const DATA_WRANGLER_EDITOR = "jupyter-data-wrangler";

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

  /**
   * Unsaved state, kept the way VS Code keeps it: each edit gets an id, undo and redo move along
   * them, and the document is clean when the current id is the one it was saved or reverted at.
   * A document restored from a backup starts unsaved (-1 matches no id).
   */
  private readonly editIds: number[] = [];
  private editPos = 0;
  private nextEditId = 1;
  private savedEditId = 0;
  /** Its unsaved edits include the ones restored from a backup of the last session, until it is saved or loaded again. */
  restoredEdits = false;
  /**
   * Counts every edit, undo, redo and save. A reload compares it, not the edit id, which an
   * undo brings back: a save and an undo while a file is read leave the edit id as it was.
   */
  private changes = 0;
  /**
   * Bumped when the model is replaced with different content from disk. Undo and redo steps from
   * an older generation still move along VS Code's stack but leave the cells alone: they were made
   * on content that is gone. (File: Revert of an unchanged file keeps the generation, so its steps
   * still apply.)
   */
  private generation = 0;
  /** Hash of the file's bytes as this document last read or wrote them. */
  diskHash: string | undefined;
  /** A version on disk the user chose to keep their edits over: saving over it does not ask. */
  keptHash: string | undefined;
  /** The version on disk already asked about, so one change asks once. */
  askedHash: string | undefined;
  /**
   * Set while the file is not read: refused at a limit, unreadable, or its read cancelled in
   * its notification. The editor shows `message` in place of the grid, with a button that reads
   * the file again; nothing reads it again by itself (a change on disk does not), nothing can
   * be edited, and a save writes nothing.
   */
  unread: { message: string; cancelled: boolean } | undefined;
  /** True while "Read again" reads the file. */
  readingAgain = false;
  /** The change stamp at which the model was last found small enough to send to the grid (see checkShowable), so it is not counted again for the same model. */
  checked: number | undefined;
  /** The reload of this document (see diskChanged): whether it runs, and whether it must look at the disk again. */
  readonly reload: { running: boolean; again: boolean; read?: ReloadRead; failed?: string; slot: { place?: number } } = { running: false, again: false, slot: {} };
  /** A version on disk the user declined to save over: later saves of it stop without asking again (auto-save). */
  private declinedHash: string | undefined;

  private constructor(
    readonly uri: vscode.Uri,
    public model: Model,
  ) {
    liveDocuments++;
  }

  /** Aborts the reads of this document (see readProcess.ts) when it is closed. */
  private readonly reads = new AbortController();
  /** The write of this document's save running in a child (see writeProcess.ts): a second save, or closing, ends it. */
  private writing: AbortController | undefined;
  private closed = false;

  static async create(uri: vscode.Uri, backupId: string | undefined, token?: vscode.CancellationToken): Promise<SheetDocument> {
    const source = backupId ? vscode.Uri.parse(backupId) : uri;
    let bytes: Uint8Array;
    // Restored from a backup: VS Code shows it as unsaved, so it is.
    let restored = !!backupId;
    try {
      bytes = await vscode.workspace.fs.readFile(source);
    } catch (err) {
      if (!backupId) {
        // A file that is there but cannot be read (locked, no permission) says so in the
        // editor, as one that is refused does; a missing file is VS Code's to report.
        const code = (err as { code?: string })?.code;
        if (code === "FileNotFound" || code === "ENOENT") throw err;
        return SheetDocument.unreadDocument(uri, notRead(uri, err), undefined);
      }
      bytes = await vscode.workspace.fs.readFile(uri);
      restored = false;
    }
    // Read in a child process; ended if VS Code cancels the open (the editor closed while it was
    // read), which VS Code is told and does not show as an error. A file that is refused at a
    // limit, that cannot be read, or whose read is cancelled in its notification opens as a
    // document that says so in place of the grid (see unread): VS Code shows its own error page
    // for an open that fails, with the reason only in its log.
    const opening = new AbortController();
    const cancelled = token?.onCancellationRequested(() => opening.abort());
    let model: Model | undefined;
    let unread: SheetDocument["unread"];
    try {
      model = await readWithProgress(uri, bytes, opening.signal);
      checkShowable(model, uri);
    } catch (err) {
      if (token?.isCancellationRequested || (isCancelled(err) && !(err instanceof CancelledInNotification))) throw new vscode.CancellationError();
      // A backup that is not read fails the open, as before: VS Code then keeps the backup,
      // where an editor of nothing that is closed or saved could let it go.
      // Cancelled in its notification: a cancelled open, as for any other cancel.
      if (restored) {
        if (err instanceof CancelledInNotification) throw new vscode.CancellationError();
        // VS Code shows only its own error page for a failed open: the reason is said here too.
        if ((err as Error)?.name === "BackupRefused") void vscode.window.showErrorMessage(`"${shownName(uri.path)}": ${(err as Error).message}`);
        throw err;
      }
      model = undefined;
      unread = notRead(uri, err);
    } finally {
      cancelled?.dispose();
    }
    if (!model || unread) return SheetDocument.unreadDocument(uri, unread!, hashOf(bytes));
    // A backup in an older form is a save of the edited workbook: its cells are not the file's as opened.
    if (restored && !workbook().isBackupForm(bytes)) model.openedLost = true;
    const doc = new SheetDocument(uri, model);
    doc.checked = doc.changes;
    if (restored) {
      doc.savedEditId = -1;
      doc.restoredEdits = true;
      // The version on disk the backup was based on, so a change made while VS Code was closed
      // still asks before it is saved over. Older backups have none: the file as it is now.
      try {
        doc.diskHash = new TextDecoder().decode(await vscode.workspace.fs.readFile(baseOf(source))).trim() || undefined;
      } catch {
        try {
          doc.diskHash = hashOf(await vscode.workspace.fs.readFile(uri));
        } catch {
          /* the file is gone: a save writes it again */
        }
      }
    } else {
      doc.diskHash = hashOf(bytes);
    }
    return doc;
  }

  /** A document for a file that was not read (see unread): no cells, and the reason. */
  private static unreadDocument(uri: vscode.Uri, unread: NonNullable<SheetDocument["unread"]>, diskHash: string | undefined): SheetDocument {
    const doc = new SheetDocument(uri, { fileType: workbook().fileTypeOf(uri.path), sheets: [{ name: "", cells: [[""]], editable: false }] });
    doc.unread = unread;
    doc.diskHash = diskHash;
    return doc;
  }

  /** Where this document is on its undo stack. */
  currentEditId(): number {
    return this.editPos > 0 ? this.editIds[this.editPos - 1] : 0;
  }

  /** Changes with every edit, undo, redo and save; compare before and after an await to see whether any came. */
  changeStamp(): number {
    return this.changes;
  }

  /** True when the document has edits that are not on disk. */
  get isDirty(): boolean {
    return this.currentEditId() !== this.savedEditId;
  }

  /** True once the document is closed. */
  get isClosed(): boolean {
    return this.closed;
  }

  /**
   * Replace the model with `bytes` read from disk, as of change `stamp` (see changeStamp).
   * Returns false and changes nothing when an edit, undo, redo or save came after `stamp`, or
   * the version on disk this document last read or wrote changed, while the file was read or
   * parsed: the model would lose an edit, or show a version older than the one on disk. With
   * `force` the model is replaced anyway, as of the edit it is at then (File: Revert and Load
   * from Disk drop the edits). Rejects, changing nothing, when the bytes do not parse or the
   * document is closed first.
   */
  async loadFromDisk(bytes: Uint8Array, stamp: number, force = false, reload?: ReloadRead): Promise<boolean> {
    if (!force && this.changes !== stamp) return false;
    const base = this.diskHash;
    const model = await readWithProgress(this.uri, bytes, this.reads.signal, reload);
    checkShowable(model, this.uri);
    const now = this.currentEditId();
    if (!force && (this.changes !== stamp || this.diskHash !== base)) return false;
    const hash = hashOf(bytes);
    if (hash !== this.diskHash) this.generation++;
    this.model = model;
    this.unread = undefined;
    this.diskHash = hash;
    this.keptHash = undefined;
    this.savedEditId = now;
    this.restoredEdits = false;
    this.checked = this.changes;
    this._onModelChanged.fire(undefined);
    return true;
  }

  applyEdit(edit: Edit): void {
    edit.redo();
    this.changes++;
    // From the first new edit, the unsaved edits are no longer only the restored ones.
    this.restoredEdits = false;
    // A new edit drops the steps that were undone, as VS Code's undo stack does.
    this.editIds.length = this.editPos;
    this.editIds.push(this.nextEditId++);
    this.editPos++;
    const generation = this.generation;
    this._onDidChange.fire({
      document: this,
      label: edit.label,
      undo: () => {
        this.editPos = Math.max(0, this.editPos - 1);
        this.changes++;
        if (generation !== this.generation) return;
        this._onModelChanged.fire(edit.undo() || undefined);
      },
      redo: () => {
        this.editPos = Math.min(this.editIds.length, this.editPos + 1);
        this.changes++;
        if (generation !== this.generation) return;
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
    // The message can hold sheet names and the reader's words about the package: shown cleaned.
    const choice = await vscode.window.showWarningMessage(shownText(message, Infinity), { modal: true }, action);
    if (choice !== action) return false;
    this.accepted.add(kind);
    return true;
  }

  async save(): Promise<void> {
    // Not read: there is nothing to write, and the file stays as it is.
    if (this.unread) return;
    await this.saveAs(this.uri);
  }

  async saveAs(target: vscode.Uri): Promise<void> {
    if (this.unread) throw new Error(`"${shownName(this.uri.path)}" was not read, so there is nothing to save.`);
    const wb = workbook();
    const type = wb.fileTypeOf(target.path);
    const model = wb.FILE_TYPES.has(type) ? wb.retarget(this.model, type, this.activeSheet) : this.model;
    // What this save writes is the model as of now; an edit made while a question is open is not in it.
    const writtenAt = this.currentEditId();
    // An .ods, .xls or .xlsb rebuild is written in a child process, once the questions below are answered.
    const result = wb.serializeModel(model, { writer: "child" });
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
    // Another program may have rewritten the file since this document read or wrote it (a change
    // the watcher missed or the user dismissed): ask before replacing that version.
    if (inPlace && !(await this.confirmOverwrite())) {
      throw new Error("Save cancelled: the file on disk was left unchanged.");
    }
    let bytes = result.bytes;
    if (result.pending) {
      this.writing?.abort();
      const writing = (this.writing = new AbortController());
      if (this.closed) writing.abort();
      try {
        bytes = await wb.writeInChild(result.pending, { signal: writing.signal });
      } finally {
        if (this.writing === writing) this.writing = undefined;
      }
    }
    await vscode.workspace.fs.writeFile(target, bytes);
    // Its own write is not a change on disk to reload.
    if (inPlace) {
      this.changes++;
      this.savedEditId = writtenAt;
      this.restoredEdits = false;
      this.diskHash = hashOf(bytes);
      this.keptHash = undefined;
    }
    // The file is now in that encoding, so later saves write it the same way.
    if (inPlace && result.encoding && this.model.delimited) this.model.delimited.format.encoding = result.encoding;
    // Each note names the cells it has not named before for this file.
    for (const name of ["formula", "text", "value", "type", "formulaText", "bool", "stale"] as const) {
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
    // Its cells are named with their sheets' names: shown cleaned (see shown.ts).
    const choice = await vscode.window.showWarningMessage(`${shownText(note.text(keys), Infinity)} Save anyway?`, { modal: true }, "Save anyway");
    if (choice !== "Save anyway") return false;
    this.remember(kind, keys);
    return true;
  }

  /** Tell about the cells of `note` not told about before. Not awaited: the save does not wait for the message. */
  private noteCells(kind: string, note: CellNote): void {
    const keys = this.unseen(kind, note);
    if (keys.length === 0) return;
    this.remember(kind, keys);
    void vscode.window.showWarningMessage(shownText(note.text(keys), Infinity));
  }

  /** True when the file on disk is the version this document last read or wrote, or the user agrees to replace it. */
  private async confirmOverwrite(): Promise<boolean> {
    let onDisk: string;
    try {
      onDisk = hashOf(await vscode.workspace.fs.readFile(this.uri));
    } catch {
      return true; // gone or unreadable: writing it is what a save does
    }
    if (onDisk === this.diskHash || onDisk === this.keptHash) return true;
    const name = shownName(this.uri.path);
    // Declined once already: auto-save would ask every few seconds, so stop quietly. The message
    // from that first answer offers the way out.
    if (onDisk === this.declinedHash) {
      throw new Error(`"${name}" was changed on disk by another program, so it was not saved. Choose Replace on Disk in the message about it, or use File: Revert to load that version.`);
    }
    const choice = await vscode.window.showWarningMessage(
      `"${name}" was changed on disk by another program since it was opened or last saved here. ` +
        "Save anyway and replace that version?",
      { modal: true },
      "Save Anyway",
    );
    if (choice === "Save Anyway") return true;
    this.declinedHash = onDisk;
    void vscode.window
      .showWarningMessage(
        `"${name}" was not saved: another program changed it on disk. Your edits are still here. ` +
          "Replace on Disk makes the next save write over that version; File: Revert loads it instead.",
        "Replace on Disk",
      )
      .then((pick) => {
        if (pick !== "Replace on Disk") return;
        this.keptHash = onDisk;
        vscode.window.setStatusBarMessage(statusText(`The next save of "${name}" replaces the version on disk.`), 6000);
      });
    return false;
  }

  /** File: Revert. VS Code drops whatever edits it holds, so the file replaces the model unconditionally. */
  async revert(): Promise<void> {
    const before = this.currentEditId();
    const bytes = await vscode.workspace.fs.readFile(this.uri);
    try {
      await this.loadFromDisk(bytes, this.changes, true);
    } catch (err) {
      throw isCancelled(err) ? new vscode.CancellationError() : err;
    }
    // An edit typed while the file was read is gone from the model but still on VS Code's
    // stack: keep the sheet unsaved rather than call it clean.
    if (this.currentEditId() !== before) this.savedEditId = -1;
  }

  async backup(destination: vscode.Uri): Promise<vscode.CustomDocumentBackup> {
    // Never dirty, so VS Code does not ask; a backup of nothing read must not restore as an edit.
    if (this.unread) throw new Error(`"${shownName(this.uri.path)}" was not read, so there is nothing to back up.`);
    // An .xlsx/.xlsm/.ods/.xls/.xlsb backup holds the file as opened and the cell text, so restoring
    // it is exact, later saves still keep the formatting, and taking it works out no formula. A
    // .csv/.tsv backs up as its text, others as a normal save.
    await vscode.workspace.fs.writeFile(destination, workbook().backupBytes(this.model));
    // Next to it, the version on disk the edits are based on (see create).
    const base = baseOf(destination);
    await vscode.workspace.fs.writeFile(base, new TextEncoder().encode(this.diskHash ?? ""));
    return {
      id: destination.toString(),
      delete: async () => {
        for (const u of [destination, base]) {
          try {
            await vscode.workspace.fs.delete(u);
          } catch {
            /* already gone */
          }
        }
      },
    };
  }

  dispose(): void {
    if (!this.closed) {
      liveDocuments--;
      workbookRelease.touch();
    }
    this.closed = true;
    this.reads.abort();
    this.writing?.abort();
    this._onDidChange.dispose();
    this._onModelChanged.dispose();
  }
}

type StructuralOp = "addRow" | "addCol" | "delRow" | "delCol";

/** The webview messages that change nothing in the workbook: all a read-only one takes. */
const VIEW_MESSAGES = new Set(["ready", "activeSheet", "openInMatlab"]);

export class SheetEditorProvider implements vscode.CustomEditorProvider<SheetDocument> {
  /** Open sheets and their panels (one panel per document), by URI. */
  private readonly open = new Map<string, { doc: SheetDocument; panel: vscode.WebviewPanel }>();
  static readonly viewType = "sheetEditor.grid";

  private readonly _onDidChangeCustomDocument = new vscode.EventEmitter<
    vscode.CustomDocumentEditEvent<SheetDocument>
  >();
  readonly onDidChangeCustomDocument = this._onDidChangeCustomDocument.event;

  constructor(private readonly context: vscode.ExtensionContext) {}

  async openCustomDocument(uri: vscode.Uri, ctx: vscode.CustomDocumentOpenContext, token?: vscode.CancellationToken): Promise<SheetDocument> {
    const doc = await holdingWorkbook(() => SheetDocument.create(uri, ctx.backupId, token));
    doc.onDidChangeCustomDocument((e) => this._onDidChangeCustomDocument.fire(e));
    // A sheet larger than the grid holds: said once here, and above the grid while it is on screen.
    // Several (the sheets after the grid is full): one message names them.
    const cut = doc.model.sheets.filter((s) => s.truncated);
    // The file's and the sheets' names are shown cleaned (see shown.ts).
    const fileName = shownName(uri.path);
    if (cut.length === 1) void vscode.window.showWarningMessage(`"${fileName}", sheet "${shownText(cut[0].name, 80)}": ${cut[0].truncated}`);
    else if (cut.length > 1) {
      const names = cut.slice(0, 5).map((s) => `"${shownText(s.name, 80)}"`);
      const list = cut.length > 5 ? `${names.join(", ")} and ${cut.length - 5} more` : `${names.slice(0, -1).join(", ")} and ${names[names.length - 1]}`;
      void vscode.window.showWarningMessage(
        `"${fileName}": ${cut.length} sheets are too large to edit here and are shown in part or not at all: ${list}. ` +
          "The workbook is read-only, so what is not shown stays in the file. Each sheet says above the grid what it shows.",
      );
    }
    // More defined names than the editor keeps (see Model.namesCut): said once here, and above the grid.
    if (doc.model.namesCut !== undefined) {
      const why = `it has ${countText(doc.model.namesCut)} defined names, more than the ${countText(doc.model.names?.length ?? 0)} the editor keeps`;
      void vscode.window.showWarningMessage(`"${fileName}": ${cut.length === 0 ? `This workbook is read-only: ${why}, and a save would drop the rest.` : `${why[0].toUpperCase()}${why.slice(1)}, so a save would drop the rest as well.`}`);
    }
    const stray = workbook().strayByteCount(doc.model);
    if (stray > 0) {
      // Not awaited: the editor should open while the message is up.
      void vscode.window.showWarningMessage(
        `"${fileName}" is UTF-8 except for ${stray === 1 ? "1 byte that is" : `${stray} bytes that are`} not valid UTF-8. ` +
          "The grid shows each as \ufffd, and saving as CSV or TSV writes them back unchanged.",
      );
    } else if (workbook().mixedEncoding(doc.model)) {
      void vscode.window.showWarningMessage(
        `"${fileName}" is not clearly in one encoding: it holds bytes that are not UTF-8 and also characters that are. ` +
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

    // As notifications show it (see shown.ts).
    const name = shownName(doc.uri.path);
    /**
     * Whether the grid is hidden: its model was not sent (too large, or its post failed), so
     * what the webview holds is not the model. While it is, no edit from the webview is taken
     * (it would land on the cells of the grid the webview still has), and each change of the
     * model (an undo or redo, a reload) sends the whole model, counted, so the grid comes back
     * as soon as it fits.
     */
    let hidden = false;
    // Every post goes through here. VS Code's postMessage is async: a message it cannot turn
    // into JSON rejects (a webview that is gone resolves false). A synchronous throw is caught
    // too. One that fails is said in the editor area, and as a notification only when that
    // fails too. Never an empty grid with no word.
    const failed = (err: unknown) => {
      hidden = true;
      const message = `"${name}" could not be shown: ${shownError(err)}. Close it and open it again.`;
      const warn = () => void vscode.window.showWarningMessage(message);
      try {
        void Promise.resolve(panel.webview.postMessage({ type: "unshown", message, readAgain: false })).then(undefined, warn);
      } catch {
        warn();
      }
    };
    const post = (msg: object) => {
      try {
        void Promise.resolve(panel.webview.postMessage(msg)).then(undefined, failed);
      } catch (err) {
        failed(err);
      }
    };
    // What the grid is sent is counted first (see MAX_POST_CHARS): a model past the bound is
    // not built into a message. At open and reload it is refused (see checkShowable); one that
    // edits made larger says so.
    const tooLarge = (msg: object) => {
      // A message that cannot be counted cannot be sent either: said as a post that failed.
      let chars: number;
      try {
        chars = jsonChars(msg, postLimit);
      } catch (err) {
        failed(err);
        return true;
      }
      if (chars <= postLimit) return false;
      hidden = true;
      post({
        type: "unshown",
        message: `"${name}" is too large to show here (${gridTooLarge()}). Undo the last edits to show it again. Saving writes the file as it is now, which may then not open here.`,
        readAgain: false,
      });
      return true;
    };
    const sendModel = () => {
      if (doc.unread) {
        post({ type: "unshown", message: doc.unread.message, readAgain: true });
        return;
      }
      const msg = gridMessage(doc.model, doc.uri);
      // Counted once for each state of the model: the open and each reload counted it already.
      const at = doc.changeStamp();
      if (doc.checked === at || !tooLarge(msg)) {
        doc.checked = at;
        hidden = false;
        post(msg);
      }
    };

    const modelSub = doc.onModelChanged((diff) => {
      // Hidden: the webview has no grid to patch; the whole model, if it fits now.
      if (!diff || hidden) return sendModel();
      const msg = { type: "cells", sheet: diff.sheet, updates: diff.updates };
      if (!tooLarge(msg)) post(msg);
    });
    const messageSub = panel.webview.onDidReceiveMessage((msg) => {
      if (!isObject(msg) || typeof msg.type !== "string") return;
      // Not read: only the webview's ready, and its button that reads the file again.
      if (doc.unread && msg.type !== "ready" && msg.type !== "readAgain") return;
      // Hidden: the webview's grid is not the model, so its edits are not taken (see hidden).
      if (hidden && (msg.type === "editCell" || msg.type === "paste" || msg.type === "structural")) return;
      // A read-only workbook (see readOnlyReason) takes only the messages that change nothing.
      if (workbook().readOnlyReason(doc.model) !== undefined && !VIEW_MESSAGES.has(msg.type)) return;
      switch (msg.type) {
        case "ready":
          sendModel();
          break;
        case "readAgain":
          if (doc.unread) void this.readAgain(doc, panel);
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

    // Another program (Data Wrangler, Excel, a script) may rewrite the file while it is open here.
    this.open.set(doc.uri.toString(), { doc, panel });
    const diskSub = watchFile(doc.uri, () => this.diskChanged(doc, panel));
    // The file was read before it was watched: a change in between came with no event. One
    // look, which stops at once when the disk holds what was read.
    if (!doc.unread) this.diskChanged(doc, panel);

    panel.onDidDispose(() => {
      // Only this panel's entry: another panel may have opened the same file since.
      if (this.open.get(doc.uri.toString())?.panel === panel) this.open.delete(doc.uri.toString());
      diskSub.dispose();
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
      void vscode.window.showWarningMessage(shownText(problem, Infinity));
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
      void vscode.window.showWarningMessage(shownText(problem, Infinity));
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
      void vscode.window.showWarningMessage(shownText(problem, Infinity));
      return;
    }
    const probe = workbook().structuralStep(sheet.cells, op as StructuralOp, index);
    if (!probe) return;
    // The original package cannot follow cells that move, so ask before the op, not after the save.
    if (probe.movesCells && doc.keepsPackage) {
      const what = op === "addRow" ? "Inserting a row" : op === "addCol" ? "Inserting a column" : op === "delRow" ? "Deleting a row" : "Deleting a column";
      const message =
        `${what} here moves cells that the original workbook cannot follow, so saving will rebuild ` +
        `"${shownName(doc.uri.path)}" from its cell values. ${workbook().rewriteNote(doc.model.fileType)} Continue?`;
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

  /**
   * The file changed on disk. With no unsaved edits the sheet reloads; with unsaved edits (or an
   * edit that arrives while the file is read) the user chooses, once per version on disk. A
   * version that cannot be read (mid-write or locked) is read again once a second later, then
   * the user is told; each new version gets its own second try.
   *
   * Each document has one reload at a time. An event while it runs only asks it to look at the
   * disk again when it ends, and replaces its read if that read still waits behind another
   * file's (the read is dropped with the file it holds; the look reads the disk afresh). A read
   * that has started is left to finish: a program that writes the file more often than it can be
   * read would otherwise keep the sheet from showing any version. Every way a look ends (the
   * version loaded, not loaded, refused or unreadable) is followed by another look while one
   * was asked for, and a look that loads always asks for one, so the reload ends with the sheet
   * showing what is on disk, the user asked about it, or told why it was not loaded.
   *
   * The bound: per document, at most one read runs or waits for a reload, and it holds one
   * version of the file. A look reads the file and stops at once when the disk holds what the
   * sheet shows, was asked about or kept over; so the version just loaded is not parsed again,
   * and after the last write the sheet parses at most once more than the read that was running
   * (none when that read was the last version).
   */
  diskChanged(doc: SheetDocument, panel: vscode.WebviewPanel): void {
    const reload = doc.reload;
    reload.again = true;
    if (reload.read && !reload.read.started) reload.read.replaced.abort();
    if (reload.running) return;
    reload.running = true;
    void (async () => {
      try {
        while (reload.again && !doc.isClosed) {
          reload.again = false;
          await this.look(doc, panel);
        }
      } finally {
        reload.running = false;
      }
    })();
  }

  /** One look at the disk for diskChanged. */
  private async look(doc: SheetDocument, panel: vscode.WebviewPanel): Promise<void> {
    // Not read: only its "Read again" reads it (see SheetDocument.unread).
    if (doc.unread) return;
    // As notifications show it (see shown.ts); the reload's messages, the question and the status bar take it from here.
    const name = shownName(doc.uri.path);
    const reload = doc.reload;
    const at = doc.changeStamp();
    let bytes: Uint8Array;
    try {
      bytes = await vscode.workspace.fs.readFile(doc.uri);
    } catch (err) {
      const code = (err as { code?: string })?.code;
      if (code === "FileNotFound" || code === "ENOENT") return; // moved or deleted
      if (!reload.again) this.unreadable(doc, panel, name, "");
      return;
    }
    // Readable again: a later failure to read it gets its own second try.
    if (reload.failed === "") reload.failed = undefined;
    // A newer change came while the file was read: look again rather than read what may be older.
    if (reload.again) return;
    const hash = hashOf(bytes);
    // This document's own save, a version already kept over, or one already asked about (or
    // cancelled or refused).
    if (hash === doc.diskHash || hash === doc.keptHash || hash === doc.askedHash) return;
    if (doc.isDirty) {
      this.ask(doc, panel, name, hash);
      return;
    }
    const read: ReloadRead = { replaced: new AbortController(), started: false, slot: reload.slot };
    reload.read = read;
    try {
      // Loaded or not, look at the disk again, as of now: it may hold a version newer than the
      // one loaded (written while it was read, its event merged or lost), or, when not loaded
      // because an edit came, the user is asked against what is on disk, not what was read.
      // When the sheet saved meanwhile, the look finds its own save and stops.
      const loaded = await doc.loadFromDisk(bytes, at, false, read);
      reload.failed = undefined;
      reload.again = true;
      if (loaded) vscode.window.setStatusBarMessage(statusText(`Reloaded "${name}": it changed on disk.`), 4000);
    } catch (err) {
      // Replaced: the newer change asked for another look.
      if (doc.isClosed || read.replaced.signal.aborted) return;
      if (isCancelled(err)) {
        // Cancelled in its notification: that version is not read again for another event,
        // and a save asks before it replaces it.
        doc.askedHash = hash;
        vscode.window.setStatusBarMessage(statusText(`"${name}" changed on disk; reading it was cancelled, so the sheet shows the earlier version.`), 6000);
        return;
      }
      if (err instanceof workbook().ReadRefused) {
        // Too large or complex to read here: reading it again would end the same way. Short of
        // free memory it may not, but it is still not read again for another event, which
        // would refuse it again while memory stays short: the message says how to retry.
        doc.askedHash = hash;
        const retryHow = err.temporary ? " To read it once more memory is free, close the file and open it again." : "";
        // Its reason, without the words of a refused open ("cannot open ...", "The file is unchanged.").
        const why = shownText(err.message.replace(/^Sheet Editor cannot open (?:"[^"]*"|this file|this workbook): /, "").replace(/ The file is unchanged\.$/, ""), Infinity);
        void vscode.window.showWarningMessage(
          `"${name}" changed on disk, and Sheet Editor did not load the new version: ${why} The sheet shows the earlier version; saving asks before it replaces the file.${retryHow}`,
        );
        return;
      }
      this.unreadable(doc, panel, name, hash);
    } finally {
      if (reload.read === read) reload.read = undefined;
    }
  }

  /** Asks once about version `hash` on disk, while the sheet has unsaved edits. Not awaited by the reload, which an open question would stop. */
  private ask(doc: SheetDocument, panel: vscode.WebviewPanel, name: string, hash: string): void {
    doc.askedHash = hash;
    void (async () => {
      // At open, for a sheet restored from a backup: its edits are those of the last session.
      const restored = doc.restoredEdits;
      // Asked once in those words: after it the edits are this session's too (see applyEdit).
      doc.restoredEdits = false;
      const question = restored
        ? `"${name}" was changed on disk by another program since your last session. The unsaved edits here are the ones restored from that session. ` +
          "Load the version on disk (the restored edits are then dropped for good), or keep your edits (saving writes them over that version)?"
        : `"${name}" was changed on disk by another program, and you have unsaved edits here. ` +
          "Load the version on disk (your edits are dropped), or keep your edits (saving writes them over that version)?";
      const choice = await vscode.window.showWarningMessage(question,
        "Load from Disk",
        "Keep My Edits",
      );
      if (choice === "Keep My Edits") {
        doc.keptHash = hash;
      } else if (choice === "Load from Disk") {
        await this.loadFromDisk(doc, panel, name);
      }
    })();
  }

  /** The editor's "Read again" on a file that was not read: read it now, or say again why not. */
  private async readAgain(doc: SheetDocument, panel: vscode.WebviewPanel): Promise<void> {
    if (doc.readingAgain) return;
    doc.readingAgain = true;
    try {
      await doc.loadFromDisk(await vscode.workspace.fs.readFile(doc.uri), doc.changeStamp(), true);
      // Changes on disk while it was not read were not looked at (see look): one look now.
      this.diskChanged(doc, panel);
    } catch (err) {
      if (doc.isClosed) return;
      doc.unread = notRead(doc.uri, err);
      doc.notifyModelChanged();
    } finally {
      doc.readingAgain = false;
    }
  }

  /** Load from Disk: the sheet reloads itself, then File: Revert clears VS Code's unsaved mark. */
  private async loadFromDisk(doc: SheetDocument, panel: vscode.WebviewPanel, name: string): Promise<void> {
    try {
      await doc.loadFromDisk(await vscode.workspace.fs.readFile(doc.uri), doc.changeStamp(), true);
    } catch (err) {
      // Closed, or the read cancelled in its notification: the edits stay, and nothing needs saying.
      if (doc.isClosed || isCancelled(err)) return;
      void vscode.window.showWarningMessage(
        `"${name}" could not be read, so your edits were kept: ${shownError(err)}`,
      );
      return;
    }
    // Revert reads the same bytes again, so the model and its undo steps stay as just loaded.
    if (await this.activate(panel)) {
      await vscode.commands.executeCommand("workbench.action.files.revert");
    } else {
      void vscode.window.showInformationMessage(
        `Loaded "${name}" from disk. Its tab may still show unsaved changes; File: Revert on that tab clears the mark.`,
      );
    }
  }

  /**
   * The changed file could not be read (`hash` "") or version `hash` of it could not be parsed:
   * looked at again a second later, then the user is told. Each version gets its own second
   * try, so a look that finds another half-written version tries again too.
   */
  private unreadable(doc: SheetDocument, panel: vscode.WebviewPanel, name: string, hash: string): void {
    if (doc.reload.failed !== hash) {
      doc.reload.failed = hash;
      setTimeout(() => this.diskChanged(doc, panel), 1000);
      return;
    }
    doc.reload.failed = undefined;
    void vscode.window.showWarningMessage(
      `"${name}" changed on disk but could not be read (another program may still have it open). ` +
        "The sheet shows the earlier version; saving asks before it replaces the file.",
    );
  }

  /** Bring `panel` to the front and wait (up to a second) until it is the active editor. */
  private async activate(panel: vscode.WebviewPanel): Promise<boolean> {
    if (panel.active) return true;
    panel.reveal();
    for (let i = 0; i < 20 && !panel.active; i++) await new Promise((r) => setTimeout(r, 50));
    return panel.active;
  }

  /**
   * Open the sheet in Data Wrangler. Data Wrangler reads the file on disk, so unsaved edits are
   * saved first or left out, as the user chooses.
   */
  async openInDataWrangler(uri?: vscode.Uri): Promise<void> {
    const entry = uri
      ? this.open.get(uri.toString())
      : [...this.open.values()].find((e) => e.panel.active);
    const target = uri ?? entry?.doc.uri;
    if (!target) return;
    if (!vscode.extensions.getExtension(DATA_WRANGLER)) {
      void vscode.window.showWarningMessage("Data Wrangler is not installed.");
      return;
    }
    if (entry?.doc.isDirty) {
      const name = shownName(target.path);
      const choice = await vscode.window.showWarningMessage(
        `"${name}" has unsaved edits. Data Wrangler reads the file on disk.`,
        { modal: true },
        "Save and Open",
        "Open Saved Version",
      );
      if (!choice) return;
      if (choice === "Save and Open") {
        if (await this.activate(entry.panel)) await vscode.commands.executeCommand("workbench.action.files.save");
        // The save was cancelled (a question answered no): open nothing.
        if (entry.doc.isDirty) return;
      }
    }
    try {
      await vscode.commands.executeCommand("vscode.openWith", target, DATA_WRANGLER_EDITOR);
    } catch (err) {
      void vscode.window.showWarningMessage(`Data Wrangler could not open the file: ${shownError(err)}`);
    }
  }

  // Each keeps workbook.js loaded until it ends, even if VS Code disposes the document first.
  saveCustomDocument(doc: SheetDocument): Thenable<void> {
    return holdingWorkbook(() => doc.save());
  }
  saveCustomDocumentAs(doc: SheetDocument, target: vscode.Uri): Thenable<void> {
    return holdingWorkbook(() => doc.saveAs(target));
  }
  revertCustomDocument(doc: SheetDocument): Thenable<void> {
    return holdingWorkbook(() => doc.revert());
  }
  backupCustomDocument(doc: SheetDocument, ctx: vscode.CustomDocumentBackupContext): Thenable<vscode.CustomDocumentBackup> {
    return holdingWorkbook(() => doc.backup(ctx.destination));
  }

  private html(webview: vscode.Webview, media: vscode.Uri): string {
    const uri = (f: string) => webview.asWebviewUri(vscode.Uri.joinPath(media, f));
    const n = nonce();
    return `<!DOCTYPE html>
<html lang="en">
<head>
  <meta charset="UTF-8" />
  <meta name="viewport" content="width=device-width, initial-scale=1.0" />
  <meta http-equiv="Content-Security-Policy" content="default-src 'none'; form-action 'none'; base-uri 'none'; style-src ${webview.cspSource} 'unsafe-inline'; script-src 'nonce-${n}';" />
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
  <div id="notice" style="display:none"></div>
  <div id="unshown"><p id="unshownText"></p><button id="readAgain">Read Again</button></div>
  <div id="fbar"><span id="fname"></span><span id="fxl">fx</span><input id="fx" type="text" spellcheck="false" placeholder="Value or formula, e.g. =SUM(A1:A5)" /></div>
  <div id="grid-wrap"><div id="grid"></div></div>
  <div id="tabs"></div>
  <script nonce="${n}" src="${uri("formula.js")}"></script>
  <script nonce="${n}" src="${uri("grid.js")}"></script>
</body>
</html>`;
  }
}
