// Read-only previews (Word, PowerPoint, EPUB, images, fonts, XMind, archives).
// Each preview kind has its own webview script and stylesheet, so opening a
// font never loads the Word renderer.
import * as vscode from "vscode";
import * as path from "path";
import { createHash } from "crypto";
import { Archive, isTooLarge, openArchive, planExtract, retryingOpener, safeSegments, textPreview, writeEntries } from "./archive";
import { extensionOf, isObject, nonce } from "../util";
import { ZIP_BUDGET } from "../zipGuard";
import { MAX_POST_CHARS, countText } from "../sheet/limits";
import { postWithin } from "../postSize";
import { shownError, shownMember, shownName, shownPath, shownText } from "../shown";
import type * as DocxEdit from "../docx/edit";
import { holdPptx, pptxLoaded, pptxModule, pptxRelease, pptxResourceRoots, resetPptxForTesting, shutdownPptxSession, sweepPptxAtStartup } from "./pptxHost";
import { IdleRelease, idleTimersForTesting, unloadFile } from "../idleRelease";
import { isProcessAlive, sessionDir, sweepSessions } from "./sessionCache";

const KIND_BY_EXT: Record<string, string> = {
  docx: "docx",
  dotx: "docx",
  docm: "docx",
  dotm: "docx",
  pptx: "pptx",
  pptm: "pptx",
  epub: "epub",
  tif: "tiff",
  tiff: "tiff",
  heic: "heic",
  heif: "heic",
  psd: "psd",
  icns: "icns",
  ttf: "font",
  otf: "font",
  woff: "font",
  woff2: "font",
  xmind: "xmind",
  zip: "archive",
  jar: "archive",
  vsix: "archive",
  apk: "archive",
  tar: "archive",
  tgz: "archive",
  "tar.gz": "archive",
  "7z": "archive",
  rar: "archive",
};

const MAX_FILE = 512 * 1024 * 1024;
const MAX_ENTRY_PREVIEW = 32 * 1024 * 1024;
const MAX_TEXT_PREVIEW = 2 * 1024 * 1024;

const IMAGE_MIME: Record<string, string> = {
  png: "image/png",
  jpg: "image/jpeg",
  jpeg: "image/jpeg",
  gif: "image/gif",
  webp: "image/webp",
  bmp: "image/bmp",
  ico: "image/x-icon",
  svg: "image/svg+xml",
  avif: "image/avif",
};

const errorText = (err: unknown) => (err instanceof Error ? err.message : String(err));
// Its message can hold a member's name or 7-Zip's own words: shown cleaned (see shown.ts).
const showArchiveError = (err: unknown) => {
  void vscode.window.showErrorMessage(shownError(err));
};

type Post = (msg: unknown) => Thenable<boolean>;

// The Word editor (dist/docxedit.js) loads with the first "Edit text" and is given back when idle
// (see idleRelease.ts): only while no Word preview is open, no save runs and no offer to restore
// a failed save (whose session keeps the previous bytes) is still up.
let docxModule: typeof DocxEdit | undefined;
let docxHolds = 0;
const docxRelease = new IdleRelease({
  loaded: () => docxModule !== undefined,
  busy: () => docxHolds > 0,
  release: () => {
    docxModule = undefined;
    unloadFile(path.join(__dirname, "docxedit.js"));
  },
});
function docxEditor(): typeof DocxEdit {
  docxRelease.touch();
  return (docxModule ??= require(path.join(__dirname, "docxedit.js")));
}
/** Keeps the Word editor loaded until `work` settles. */
function holdingDocx<T>(work: () => Thenable<T>): Promise<T> {
  docxHolds++;
  return Promise.resolve()
    .then(work)
    .finally(() => {
      docxHolds--;
      docxRelease.touch();
    });
}

/**
 * Shows the offer to undo a save of the preview named `said`. Made here, outside the preview's
 * scope, so an offer left up (VS Code keeps it until it is answered or cleared) holds the name,
 * the ticket and `undo`, which the preview empties when it closes: not the preview itself.
 */
function offerUndoSave(said: string, ticket: DocxEdit.SaveTicket, undo: { restore?: (ticket: DocxEdit.SaveTicket) => Promise<void> }): void {
  void vscode.window.showInformationMessage(`Saved ${said}.`, "Undo save").then((choice) => {
    if (choice !== "Undo save") return;
    if (undo.restore) return undo.restore(ticket);
    void vscode.window.showInformationMessage(`The preview of ${said} was closed, so its save can no longer be undone here.`);
  });
}

/** Tests and the soak: the releases of docxedit.js and pptx.js. */
export const previewIdleForTesting = {
  docx: docxRelease,
  docxLoaded: (): boolean => docxModule !== undefined,
  docxHolds: (): number => docxHolds,
  pptx: pptxRelease,
  pptxLoaded: pptxLoaded,
  resetPptx: resetPptxForTesting,
  timers: idleTimersForTesting,
};

/** The extension is stopping: no more release checks. */
export function stopPreviewIdleRelease(): void {
  docxRelease.stop();
  pptxRelease.stop();
}

export class PreviewProvider implements vscode.CustomReadonlyEditorProvider {
  static readonly viewType = "sheetEditor.preview";

  constructor(private readonly context: vscode.ExtensionContext) {}

  openCustomDocument(uri: vscode.Uri): vscode.CustomDocument {
    return { uri, dispose: () => {} };
  }

  async resolveCustomEditor(document: vscode.CustomDocument, panel: vscode.WebviewPanel): Promise<void> {
    const uri = document.uri;
    const ext = extensionOf(uri.path);
    const kind = KIND_BY_EXT[ext];
    const media = vscode.Uri.joinPath(this.context.extensionUri, "dist", "webview");
    const slideRoots = kind === "pptx" ? pptxResourceRoots(this.context) : [];
    panel.webview.options = { enableScripts: true, localResourceRoots: [media, ...slideRoots] };
    panel.webview.html = this.html(panel.webview, media, kind);

    const name = uri.path.split("/").pop() || "";
    // The name as notifications show it (see shown.ts).
    const said = shownName(name);
    // Opened once, reopened after a failure or a change on disk. Each listing gets a
    // number, so a slow listing of an older version is never posted after a newer one.
    const archive = retryingOpener(() =>
      openArchive(ext, uri.scheme === "file" ? uri.fsPath : undefined, () => this.readFile(uri)),
    );
    const getArchive = () => archive.get();
    let archiveListing = 0;
    // Each message is counted before VS Code turns it into JSON (see MAX_POST_CHARS), and its
    // bytes are sent as their own buffers: one past the bound, or one whose post fails (VS Code
    // rejects it), is replaced by the reason, which the page shows.
    const shown = (why: string) => `This file could not be shown here: ${why}.`;
    const post: Post = (msg) => postWithin(panel.webview, msg, (why) => ({ type: "error", message: shown(why) }), MAX_POST_CHARS, MAX_FILE);
    const postError = (err: unknown) => post({ type: "error", message: err instanceof Error ? err.message : String(err) });
    // PowerPoint decks: slides arrive as PNG URLs, so the deck bytes never reach the webview.
    // The controller is a separate file (dist/pptx.js), loaded with the first deck.
    // The hold goes with the panel, or at once when the controller cannot start: never kept for the session.
    const unholdPptx = kind === "pptx" ? holdPptx() : undefined;
    if (unholdPptx) panel.onDidDispose(unholdPptx);
    let pptx: InstanceType<ReturnType<typeof pptxModule>["PptxPreview"]> | undefined;
    try {
      pptx = kind === "pptx" ? new (pptxModule().PptxPreview)(this.context, panel, uri, (u) => this.readFile(u)) : undefined;
    } catch (err) {
      unholdPptx?.();
      throw err;
    }

    const load = async () => {
      try {
        if (pptx) {
          await pptx.load();
          return;
        }
        if (kind === "archive") {
          const listing = ++archiveListing;
          const a = await getArchive();
          const entries = await a.list();
          if (listing !== archiveListing) return;
          await post({ type: "archive", name, format: a.format, entries, note: a.note });
          return;
        }
        const msg: Record<string, unknown> = { type: "load", name, ext, kind, bytes: await this.readFile(uri) };
        await post(msg);
      } catch (err) {
        await postError(err);
      }
    };

    // Word "Edit text". The listing and the save both carry a digest of the file
    // bytes, so a save never overwrites a file that changed after it was listed.
    const documentFile = (): DocxEdit.DocumentFile => ({
      read: () => this.readFile(uri),
      write: async (bytes) => vscode.workspace.fs.writeFile(uri, bytes),
    });
    // One session per open document: listing, saving and undo run one at a time,
    // and it keeps the previous bytes of the latest save, the only one that can be
    // undone. Undo offers hold a ticket, not bytes; closing the preview releases them.
    let docxSession: DocxEdit.EditSession | undefined;
    const editSession = () => (docxSession ??= new (docxEditor().EditSession)(documentFile()));
    let docxPanelClosed = false;
    // Saves of this preview not yet answered: the session they run on is kept until they are.
    let docxSaving = 0;
    // Once the preview is closed and no save runs, the session goes unless it keeps a failed
    // save's bytes: a pending "Undo save" then holds no Word editor a release has given back.
    const dropSession = () => {
      if (docxPanelClosed && docxSaving === 0 && !docxSession?.keepsFailedSave) docxSession = undefined;
    };
    // What the "Undo save" offers reach of this preview (see offerUndoSave); emptied when it closes.
    // A closed preview's save cannot be undone (its session keeps only a failed save's bytes),
    // so an offer answered then says so, as restoreSave would.
    const undo: { restore?: (ticket: DocxEdit.SaveTicket) => Promise<void> } = { restore: (ticket) => restoreSave(ticket) };
    if (kind === "docx") docxHolds++;
    panel.onDidDispose(() => {
      docxPanelClosed = true;
      undo.restore = undefined;
      docxSession?.dispose();
      dropSession();
      if (kind === "docx") {
        docxHolds--;
        docxRelease.touch();
      }
    });

    /** Sends the paragraphs to the edit panel. Returns the listing error, if there was one. */
    const sendParagraphs = async (): Promise<string | undefined> => {
      try {
        const { paras, warning, digest } = await editSession().list();
        await post({ type: "docxParas", paras, digest, ...(warning ? { warning } : {}) });
        return undefined;
      } catch (err) {
        const message = err instanceof Error ? err.message : String(err);
        // The reason shows in the edit panel; the document preview is left as it is.
        await post({ type: "docxParas", paras: [], digest: "", error: message });
        return message;
      }
    };

    const restoreSave = async (ticket: DocxEdit.SaveTicket) => {
      // Closed, with no failed save kept: the save's bytes went with the preview.
      if (docxPanelClosed && !docxSession) {
        void vscode.window.showInformationMessage(`The preview of ${said} was closed, so its save can no longer be undone here.`);
        return;
      }
      try {
        const result = await editSession().restore(ticket);
        dropSession();
        if (result === "superseded") {
          void vscode.window.showInformationMessage("Only the most recent save can be undone.");
          return;
        }
        if (result === "closed") {
          void vscode.window.showInformationMessage(`The preview of ${said} was closed, so its save can no longer be undone here.`);
          return;
        }
        if (result === "changed") {
          void vscode.window.showWarningMessage(
            `${said} no longer holds what this save wrote (another program or save has changed it since), so it was not overwritten.`,
          );
          return;
        }
        // A failed save can still be restored after its preview was closed; there is then nothing to reload.
        if (docxPanelClosed) void vscode.window.showInformationMessage(`Restored the previous version of ${said}.`);
        else await load();
      } catch (err) {
        void holdingDocx(() =>
          vscode.window.showErrorMessage(`Could not restore ${said}: ${shownError(err)}`, "Try again").then((choice) => {
            if (choice === "Try again") return restoreSave(ticket);
          }),
        );
      }
    };

    const saveParagraphs = (edits: Record<string, unknown>, digest: unknown) => {
      docxSaving++;
      return holdingDocx(() => saveParagraphsHeld(edits, digest)).finally(() => {
        docxSaving--;
        dropSession();
      });
    };
    const saveParagraphsHeld = async (edits: Record<string, unknown>, digest: unknown) => {
      try {
        const result = await editSession().save(edits, digest);
        switch (result.status) {
          case "unchanged":
            await post({ type: "docxSaved", ok: true });
            return;
          case "stale": {
            const listError = await sendParagraphs();
            const stale = "The file changed on disk after its text was listed, so nothing was saved.";
            await post({
              type: "docxSaved",
              ok: false,
              message:
                listError === undefined
                  ? `${stale} The list has been reloaded. Your typed text is back where its paragraph could be found for certain; any other typed text is shown above the list.`
                  : `${stale} It could not be listed again: ${listError}`,
            });
            return;
          }
          case "saved": {
            const { ticket } = result;
            await post({ type: "docxSaved", ok: true });
            // Not awaited: the save is complete, and the offer to undo stays up while the user keeps working.
            offerUndoSave(said, ticket, undo);
            return;
          }
          case "failed": {
            const { ticket } = result;
            if (ticket) {
              // The write failed part way and the previous bytes could not be put back: offer to restore them.
              // The session keeps those bytes, so the Word editor stays loaded while the offer is up.
              void holdingDocx(() =>
                vscode.window
                  .showErrorMessage(`Saving ${said} failed partway: ${shownText(result.message, 300)}`, "Restore previous version")
                  .then((choice) => {
                    if (choice === "Restore previous version") return restoreSave(ticket);
                  }),
              );
            }
            await post({ type: "docxSaved", ok: false, message: result.message });
            return;
          }
        }
      } catch (err) {
        await post({ type: "docxSaved", ok: false, message: err instanceof Error ? err.message : String(err) });
      }
    };

    const messageSub = panel.webview.onDidReceiveMessage(async (msg) => {
      if (!isObject(msg) || typeof msg.type !== "string") return;
      try {
        if (pptx && (await pptx.onMessage(msg))) return;
        switch (msg.type) {
          case "ready":
            await load();
            break;
          case "docxParas":
            if (kind === "docx") await sendParagraphs();
            break;
          case "docxSave":
            if (kind === "docx" && isObject(msg.edits)) await saveParagraphs(msg.edits, msg.digest);
            break;
          case "entry":
            // The reply echoes `seq`, so the webview can drop replies to older requests.
            if (kind === "archive" && typeof msg.path === "string") {
              const entryPath = msg.path;
              // A reply that cannot be sent says so for its entry.
              const reply: Post = (m) =>
                postWithin(panel.webview, { ...(m as object), seq: msg.seq }, (why) => ({ type: "entry", path: entryPath, view: "error", message: shown(why), seq: msg.seq }), MAX_POST_CHARS, MAX_FILE);
              try {
                await this.previewEntry(await getArchive(), entryPath, reply);
              } catch (err) {
                await reply({ type: "entry", path: entryPath, view: "error", message: errorText(err) });
              }
            }
            break;
          // Open and Extract report failures as notifications; the archive view stays up.
          case "openEntry":
            if (kind === "archive" && typeof msg.path === "string") {
              await this.openEntry(uri, await getArchive(), msg.path).catch(showArchiveError);
            }
            break;
          case "extract":
            if (kind === "archive") {
              const paths = Array.isArray(msg.paths) ? msg.paths.filter((p: unknown) => typeof p === "string") : undefined;
              await this.extract(uri, await getArchive(), paths).catch(showArchiveError);
            }
            break;
          case "openExternal":
            if (typeof msg.url === "string" && /^https?:\/\//i.test(msg.url)) {
              await vscode.env.openExternal(vscode.Uri.parse(msg.url));
            }
            break;
        }
      } catch (err) {
        await postError(err);
      }
    });

    // Reload when the file changes on disk (debounced; editors often write twice).
    const slash = uri.path.lastIndexOf("/");
    const folder = uri.with({ path: uri.path.slice(0, slash) || "/" });
    const watcher = vscode.workspace.createFileSystemWatcher(new vscode.RelativePattern(folder, name));
    let timer: NodeJS.Timeout | undefined;
    const reload = () => {
      clearTimeout(timer);
      timer = setTimeout(() => {
        archive.reset();
        load();
      }, 300);
    };
    watcher.onDidChange(reload);
    watcher.onDidCreate(reload);
    panel.onDidDispose(() => {
      clearTimeout(timer);
      pptx?.dispose();
      messageSub.dispose();
      watcher.dispose();
    });
  }

  private async readFile(uri: vscode.Uri): Promise<Uint8Array> {
    const stat = await vscode.workspace.fs.stat(uri);
    if (stat.size > MAX_FILE) {
      throw new Error(
        `This file is ${(stat.size / 1024 / 1024).toFixed(0)} MB, which is larger than the ${MAX_FILE / 1024 / 1024} MB preview limit.`,
      );
    }
    return vscode.workspace.fs.readFile(uri);
  }

  private async findEntry(archive: Archive, entryPath: string) {
    const entry = await archive.entry(entryPath);
    if (!entry) throw new Error(`${shownPath(entryPath)} is not in the archive.`);
    return entry;
  }

  private async previewEntry(archive: Archive, entryPath: string, post: Post): Promise<void> {
    const entry = await this.findEntry(archive, entryPath);
    if (entry.dir || entry.special) {
      await post({ type: "entry", path: entryPath, view: "none", size: entry.size, note: entry.special });
      return;
    }
    if (entry.size > MAX_ENTRY_PREVIEW) {
      await post({ type: "entry", path: entryPath, view: "binary", size: entry.size, note: "too large to preview" });
      return;
    }
    // The 7z and bsdtar readers may give more than the listed size (a repeated name, a wrong
    // listing): they hold no more than the preview shows, and stop past it.
    let bytes: Uint8Array;
    try {
      bytes = await archive.read(entryPath, MAX_ENTRY_PREVIEW);
    } catch (err) {
      if (!isTooLarge(err)) throw err;
      await post({ type: "entry", path: entryPath, view: "binary", size: entry.size, note: "too large to preview" });
      return;
    }
    if (bytes.length > MAX_ENTRY_PREVIEW) {
      await post({ type: "entry", path: entryPath, view: "binary", size: bytes.length, note: "too large to preview" });
      return;
    }
    const mime = IMAGE_MIME[extensionOf(entryPath)];
    if (mime) {
      await post({ type: "entry", path: entryPath, view: "image", mime, bytes, size: bytes.length });
      return;
    }
    const text = textPreview(bytes, MAX_TEXT_PREVIEW);
    if (text !== undefined) {
      await post({
        type: "entry",
        path: entryPath,
        view: "text",
        text,
        truncated: bytes.length > MAX_TEXT_PREVIEW,
        size: bytes.length,
      });
      return;
    }
    await post({ type: "entry", path: entryPath, view: "binary", size: bytes.length });
  }

  /** This extension host's archive cache folder: another window's folder is never touched. */
  private cacheRoot(): vscode.Uri {
    return vscode.Uri.file(sessionDir(PreviewProvider.archiveCacheParent(this.context), process.pid));
  }

  private static archiveCacheParent(context: vscode.ExtensionContext): string {
    return path.join(context.globalStorageUri.fsPath, "archive-cache");
  }

  /** Write one entry to a cache folder and open it in a normal editor tab. */
  private async openEntry(archiveUri: vscode.Uri, archive: Archive, entryPath: string): Promise<void> {
    const entry = await this.findEntry(archive, entryPath);
    const segments = safeSegments(entryPath);
    if (!segments || entry.dir || entry.special) throw new Error(`${shownPath(entryPath)} cannot be opened.`);
    // As for Extract: an entry past the per-entry limit is not read (7-Zip or bsdtar would be run for it).
    if (entry.size > ZIP_BUDGET.entryBytes) {
      throw new Error(`${shownPath(entryPath)} cannot be opened: it unpacks to more than ${countText(ZIP_BUDGET.entryBytes / (1024 * 1024))} MB.`);
    }
    const key = createHash("sha1").update(archiveUri.toString()).digest("hex").slice(0, 12);
    const target = vscode.Uri.joinPath(this.cacheRoot(), key, ...segments);
    await vscode.workspace.fs.writeFile(target, await archive.read(entryPath));
    await vscode.commands.executeCommand("vscode.open", target, { preview: true });
  }

  private async extract(archiveUri: vscode.Uri, archive: Archive, paths?: string[]): Promise<void> {
    const all = await archive.list();
    const selection = planExtract(all, paths, false);
    const chosenCount = selection.jobs.length + selection.unsafe;
    if (chosenCount === 0) {
      vscode.window.showInformationMessage("Nothing to extract.");
      return;
    }
    const slash = archiveUri.path.lastIndexOf("/");
    const picked = await vscode.window.showOpenDialog({
      canSelectFiles: false,
      canSelectFolders: true,
      canSelectMany: false,
      defaultUri: archiveUri.with({ path: archiveUri.path.slice(0, slash) || "/" }),
      openLabel: `Extract ${chosenCount} file${chosenCount === 1 ? "" : "s"} here`,
    });
    if (!picked || !picked[0]) return;
    const dest = picked[0];

    // Windows and macOS file systems fold case, and so do Windows drives under WSL (/mnt/c).
    const foldsCase =
      process.platform === "win32" || process.platform === "darwin" || /^\/mnt\/[a-z]\//i.test(dest.path);
    const plan = planExtract(all, paths, foldsCase);
    const { unsafe, duplicates } = plan;
    // A folder or file below the destination that is already a symbolic link would take the
    // write somewhere else (a link to another folder, say), so entries through one are skipped.
    // Each folder is looked at once; nothing below a folder that does not exist yet can be a link.
    const folders = new Map<string, "link" | "missing" | "folder">();
    const throughLink = async (segments: string[]): Promise<boolean> => {
      for (let i = 1; i < segments.length; i++) {
        const key = segments.slice(0, i).join("/");
        let kind = folders.get(key);
        if (kind === undefined) {
          try {
            const st = await vscode.workspace.fs.stat(vscode.Uri.joinPath(dest, ...segments.slice(0, i)));
            kind = st.type & vscode.FileType.SymbolicLink ? "link" : "folder";
          } catch {
            kind = "missing";
          }
          folders.set(key, kind);
        }
        if (kind === "link") return true;
        if (kind === "missing") return false;
      }
      return false;
    };
    let linked = 0;
    let jobs: { entry: (typeof plan.jobs)[number]["entry"]; target: vscode.Uri }[] = [];
    const exists = new Set<(typeof jobs)[number]>();
    for (const { entry, segments } of plan.jobs) {
      if (await throughLink(segments)) {
        linked++;
        continue;
      }
      const job = { entry, target: vscode.Uri.joinPath(dest, ...segments) };
      try {
        const st = await vscode.workspace.fs.stat(job.target);
        // A file that is a link, even to nothing, would have its target written.
        if (st.type & vscode.FileType.SymbolicLink) {
          linked++;
          continue;
        }
        exists.add(job);
      } catch {
        /* does not exist */
      }
      jobs.push(job);
    }
    const existing = exists.size;
    let overwrite = true;
    if (existing > 0) {
      const choice = await vscode.window.showWarningMessage(
        `${existing} of these files already exist in ${shownName(dest.path)}.`,
        { modal: true },
        "Overwrite",
        "Skip existing",
      );
      if (!choice) return;
      overwrite = choice === "Overwrite";
    }
    if (!overwrite) jobs = jobs.filter((job) => !exists.has(job));

    // One batched read for all files: reading entries one by one rescans the zip each time.
    const byPath = new Map(jobs.map((job) => [job.entry.path, job]));
    // A file that cannot be written (a name too long, say) is counted and the rest still go.
    const { written, tooLarge, tooLargeNames, failed, firstError } = await vscode.window.withProgress(
      { location: vscode.ProgressLocation.Notification, title: "Extracting", cancellable: true },
      (progress, token) =>
        writeEntries(
          archive,
          byPath.keys(),
          async (entryPath, data) => {
            progress.report({ message: shownMember(entryPath), increment: 100 / jobs.length });
            await vscode.workspace.fs.writeFile(byPath.get(entryPath)!.target, data);
          },
          () => token.isCancellationRequested,
          // A file skipped as too large is a step of the bar too, so it reaches its end.
          () => progress.report({ increment: 100 / jobs.length }),
        ),
    );
    let skipped = unsafe
      ? ` Skipped ${unsafe} entr${unsafe === 1 ? "y" : "ies"} whose path pointed outside the folder.`
      : "";
    if (duplicates) {
      skipped += ` Skipped ${duplicates} entr${duplicates === 1 ? "y" : "ies"} whose name matched another one's on this file system.`;
    }
    if (linked) {
      skipped += ` Skipped ${linked} entr${linked === 1 ? "y" : "ies"} that would have been written through a symbolic link.`;
    }
    if (tooLarge) {
      const more = tooLarge - tooLargeNames.length;
      skipped +=
        ` Skipped ${tooLarge} file${tooLarge === 1 ? " that needs" : "s that each need"} more than ${countText(ZIP_BUDGET.entryBytes / (1024 * 1024))} MB to read, ` +
        `more than one read may hold here: ${tooLargeNames.map(shownMember).join(", ")}${more > 0 ? ` and ${more} more` : ""}.`;
    }
    if (failed) {
      skipped += ` ${failed} file${failed === 1 ? "" : "s"} could not be written (first error: ${shownText(firstError ?? "", 300)}).`;
    }
    const report = `Extracted ${written} file${written === 1 ? "" : "s"}.${skipped}`;
    if (failed || tooLarge) vscode.window.showWarningMessage(report);
    else vscode.window.showInformationMessage(report);
  }

  private html(webview: vscode.Webview, media: vscode.Uri, kind: string | undefined): string {
    if (!kind) return "<!DOCTYPE html><html><body><p>Unsupported file type.</p></body></html>";
    const n = nonce();
    const uri = (f: string) => webview.asWebviewUri(vscode.Uri.joinPath(media, f));
    const csp = [
      "default-src 'none'",
      // default-src does not cover these two: no form is sent anywhere, and no <base> moves the page's links.
      "form-action 'none'",
      "base-uri 'none'",
      `img-src ${webview.cspSource} blob: data:`,
      "media-src blob: data:",
      `style-src ${webview.cspSource} 'unsafe-inline'${kind === "epub" ? " blob:" : ""}`,
      `font-src ${webview.cspSource} blob: data:`,
      `script-src 'nonce-${n}'${kind === "heic" ? " 'wasm-unsafe-eval'" : ""}`,
      kind === "epub" ? "frame-src blob:" : "",
      // The HEIF decoder fetches libheif.wasm itself (the host no longer posts 1.4 MB on every load).
      kind === "heic" ? `connect-src ${webview.cspSource}` : "",
      // Slides are fetched and decoded into ImageBitmaps (never <img>, whose decoded-image cache grows per slide).
      kind === "pptx" ? `connect-src ${webview.cspSource}` : "",
    ]
      .filter(Boolean)
      .join("; ");
    const extraScripts =
      kind === "heic"
        ? `<script nonce="${n}" src="${uri("libheif.js")}" data-wasm="${uri("libheif.wasm")}"></script>`
        : "";
    return `<!DOCTYPE html>
<html lang="en">
<head>
  <meta charset="UTF-8" />
  <meta name="viewport" content="width=device-width, initial-scale=1.0" />
  <meta http-equiv="Content-Security-Policy" content="${csp};" />
  <link href="${uri(`${kind}.css`)}" rel="stylesheet" />
  <title>Preview</title>
</head>
<body>
  <div id="app"><div class="loading">Loading…</div></div>
  ${extraScripts}
  <script nonce="${n}" src="${uri(`${kind}.js`)}"></script>
</body>
</html>`;
  }

  /**
   * Caches live for one session. At startup, remove the session folders of extension
   * hosts that are gone (VS Code was killed, so their deactivate never ran). Folders of
   * other live windows are kept.
   */
  static async sweep(context: vscode.ExtensionContext): Promise<void> {
    await Promise.all([
      sweepPptxAtStartup(context).catch(() => undefined),
      sweepSessions(PreviewProvider.archiveCacheParent(context), isProcessAlive, { legacy: /^[0-9a-f]{12}$/ }).catch(
        () => undefined,
      ),
    ]);
  }

  /** Deactivate: stop slide exports cooperatively, then delete this session's caches. */
  async shutdown(): Promise<void> {
    const archiveDir = sessionDir(PreviewProvider.archiveCacheParent(this.context), process.pid);
    await Promise.all([
      shutdownPptxSession(this.context).catch(() => undefined),
      Promise.resolve(
        vscode.workspace.fs.delete(vscode.Uri.file(archiveDir), { recursive: true, useTrash: false }),
      ).catch(() => undefined),
    ]);
  }
}
