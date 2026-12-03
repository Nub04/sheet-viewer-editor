// Read-only previews (Word, PowerPoint, EPUB, images, fonts, XMind, archives).
// Each preview kind has its own webview script and stylesheet, so opening a
// font never loads the Word renderer.
import * as vscode from "vscode";
import * as path from "path";
import { createHash } from "crypto";
import { Archive, openArchive, safeSegments } from "./archive";
import { extensionOf, isObject, nonce } from "../util";
import type * as DocxEdit from "../docx/edit";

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

/** Decode the start of an entry as UTF-8 text, or undefined if it looks binary. */
function asText(bytes: Uint8Array): string | undefined {
  if (bytes.subarray(0, 8000).includes(0)) return undefined;
  try {
    return new TextDecoder("utf-8", { fatal: true }).decode(bytes.subarray(0, MAX_TEXT_PREVIEW));
  } catch {
    // The cut may have split a multi-byte character; retry a little shorter.
    if (bytes.length > MAX_TEXT_PREVIEW) {
      try {
        return new TextDecoder("utf-8", { fatal: true }).decode(bytes.subarray(0, MAX_TEXT_PREVIEW - 4));
      } catch {
        return undefined;
      }
    }
    return undefined;
  }
}

type Post = (msg: unknown) => Thenable<boolean>;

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
    panel.webview.options = { enableScripts: true, localResourceRoots: [media] };
    panel.webview.html = this.html(panel.webview, media, kind);

    const name = uri.path.split("/").pop() || "";
    let archive: Promise<Archive> | undefined;
    const getArchive = () =>
      (archive ??= openArchive(ext, uri.scheme === "file" ? uri.fsPath : undefined, () => this.readFile(uri)));
    const post: Post = (msg) => panel.webview.postMessage(msg);
    const postError = (err: unknown) => post({ type: "error", message: err instanceof Error ? err.message : String(err) });

    const load = async () => {
      try {
        if (kind === "archive") {
          const a = await getArchive();
          await post({ type: "archive", name, format: a.format, entries: await a.list() });
          return;
        }
        const msg: Record<string, unknown> = { type: "load", name, ext, kind, bytes: await this.readFile(uri) };
        if (kind === "heic") msg.wasm = await vscode.workspace.fs.readFile(vscode.Uri.joinPath(media, "libheif.wasm"));
        await post(msg);
      } catch (err) {
        await postError(err);
      }
    };

    // Word "Edit text". The listing and the save both carry a digest of the file
    // bytes, so a save never overwrites a file that changed after it was listed.
    const docxEditor = (): typeof DocxEdit => require(path.join(__dirname, "docxedit.js"));
    const documentFile = (): DocxEdit.DocumentFile => ({
      read: () => this.readFile(uri),
      write: async (bytes) => vscode.workspace.fs.writeFile(uri, bytes),
    });
    // The most recent save, kept in memory so that it can be undone. Only that save can be undone.
    let lastSave: DocxEdit.SavedVersion | undefined;

    const sendParagraphs = async () => {
      try {
        const bytes = await this.readFile(uri);
        const edit = docxEditor();
        await post({ type: "docxParas", paras: await edit.listParas(bytes), digest: edit.documentDigest(bytes) });
      } catch (err) {
        // The reason shows in the edit panel; the document preview is left as it is.
        await post({ type: "docxParas", paras: [], digest: "", error: err instanceof Error ? err.message : String(err) });
      }
    };

    const restoreSave = async (version: DocxEdit.SavedVersion) => {
      if (lastSave !== version) {
        void vscode.window.showInformationMessage("Only the most recent save can be undone.");
        return;
      }
      try {
        if ((await docxEditor().restoreVersion(documentFile(), version)) === "changed") {
          void vscode.window.showWarningMessage(`${name} changed after it was saved, so the save was not undone.`);
          return;
        }
        lastSave = undefined;
        await load();
      } catch (err) {
        void vscode.window
          .showErrorMessage(`Could not restore ${name}: ${err instanceof Error ? err.message : String(err)}`, "Try again")
          .then((choice) => {
            if (choice === "Try again") return restoreSave(version);
          });
      }
    };

    const saveParagraphs = async (edits: Record<string, unknown>, digest: unknown) => {
      try {
        const result = await docxEditor().saveParagraphEdits(documentFile(), edits, digest);
        switch (result.status) {
          case "unchanged":
            await post({ type: "docxSaved", ok: true });
            return;
          case "stale":
            await sendParagraphs();
            await post({
              type: "docxSaved",
              ok: false,
              message: "The file changed on disk after its text was listed, so nothing was saved. The list has been reloaded.",
            });
            return;
          case "saved": {
            const { version } = result;
            lastSave = version;
            await post({ type: "docxSaved", ok: true });
            // Not awaited: the save is complete, and the offer to undo stays up while the user keeps working.
            void vscode.window.showInformationMessage(`Saved ${name}.`, "Undo save").then((choice) => {
              if (choice === "Undo save") return restoreSave(version);
            });
            return;
          }
          case "failed": {
            const { version } = result;
            if (version) {
              // The write failed part way and the previous bytes could not be put back: offer to restore them.
              lastSave = version;
              void vscode.window
                .showErrorMessage(`Saving ${name} failed partway: ${result.message}`, "Restore previous version")
                .then((choice) => {
                  if (choice === "Restore previous version") return restoreSave(version);
                });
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
            if (kind === "archive" && typeof msg.path === "string") await this.previewEntry(await getArchive(), msg.path, post);
            break;
          case "openEntry":
            if (kind === "archive" && typeof msg.path === "string") await this.openEntry(uri, await getArchive(), msg.path);
            break;
          case "extract":
            if (kind === "archive") {
              const paths = Array.isArray(msg.paths) ? msg.paths.filter((p: unknown) => typeof p === "string") : undefined;
              await this.extract(uri, await getArchive(), paths);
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
        archive = undefined;
        load();
      }, 300);
    };
    watcher.onDidChange(reload);
    watcher.onDidCreate(reload);
    panel.onDidDispose(() => {
      clearTimeout(timer);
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
    const entry = (await archive.list()).find((e) => e.path === entryPath);
    if (!entry) throw new Error(`${entryPath} is not in the archive.`);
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
    const bytes = await archive.read(entryPath);
    const mime = IMAGE_MIME[extensionOf(entryPath)];
    if (mime) {
      await post({ type: "entry", path: entryPath, view: "image", mime, bytes, size: bytes.length });
      return;
    }
    const text = asText(bytes);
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

  private cacheRoot(): vscode.Uri {
    return vscode.Uri.joinPath(this.context.globalStorageUri, "archive-cache");
  }

  /** Write one entry to a cache folder and open it in a normal editor tab. */
  private async openEntry(archiveUri: vscode.Uri, archive: Archive, entryPath: string): Promise<void> {
    const entry = await this.findEntry(archive, entryPath);
    const segments = safeSegments(entryPath);
    if (!segments || entry.dir || entry.special) throw new Error(`${entryPath} cannot be opened.`);
    const key = createHash("sha1").update(archiveUri.toString()).digest("hex").slice(0, 12);
    const target = vscode.Uri.joinPath(this.cacheRoot(), key, ...segments);
    await vscode.workspace.fs.writeFile(target, await archive.read(entryPath));
    await vscode.commands.executeCommand("vscode.open", target, { preview: true });
  }

  private async extract(archiveUri: vscode.Uri, archive: Archive, paths?: string[]): Promise<void> {
    const all = await archive.list();
    let chosen = all;
    if (paths && paths.length) {
      chosen = all.filter((e) => paths.some((p) => e.path === p || e.path.startsWith(p.endsWith("/") ? p : p + "/")));
    }
    const files = chosen.filter((e) => !e.dir && !e.special);
    if (files.length === 0) {
      vscode.window.showInformationMessage("Nothing to extract.");
      return;
    }
    const slash = archiveUri.path.lastIndexOf("/");
    const picked = await vscode.window.showOpenDialog({
      canSelectFiles: false,
      canSelectFolders: true,
      canSelectMany: false,
      defaultUri: archiveUri.with({ path: archiveUri.path.slice(0, slash) || "/" }),
      openLabel: `Extract ${files.length} file${files.length === 1 ? "" : "s"} here`,
    });
    if (!picked || !picked[0]) return;
    const dest = picked[0];

    const jobs: { entry: (typeof files)[number]; target: vscode.Uri }[] = [];
    let unsafe = 0;
    for (const entry of files) {
      const segments = safeSegments(entry.path);
      if (!segments) {
        unsafe++;
        continue;
      }
      jobs.push({ entry, target: vscode.Uri.joinPath(dest, ...segments) });
    }

    let existing = 0;
    for (const job of jobs) {
      try {
        await vscode.workspace.fs.stat(job.target);
        existing++;
      } catch {
        /* does not exist */
      }
    }
    let overwrite = true;
    if (existing > 0) {
      const choice = await vscode.window.showWarningMessage(
        `${existing} of these files already exist in ${dest.path.split("/").pop()}.`,
        { modal: true },
        "Overwrite",
        "Skip existing",
      );
      if (!choice) return;
      overwrite = choice === "Overwrite";
    }

    let written = 0;
    await vscode.window.withProgress(
      { location: vscode.ProgressLocation.Notification, title: "Extracting", cancellable: true },
      async (progress, token) => {
        for (const job of jobs) {
          if (token.isCancellationRequested) break;
          if (!overwrite) {
            try {
              await vscode.workspace.fs.stat(job.target);
              continue;
            } catch {
              /* does not exist: write it */
            }
          }
          progress.report({ message: job.entry.path, increment: 100 / jobs.length });
          await vscode.workspace.fs.writeFile(job.target, await archive.read(job.entry.path));
          written++;
        }
      },
    );
    const skipped = unsafe
      ? ` Skipped ${unsafe} entr${unsafe === 1 ? "y" : "ies"} whose path pointed outside the folder.`
      : "";
    vscode.window.showInformationMessage(`Extracted ${written} file${written === 1 ? "" : "s"}.${skipped}`);
  }

  private html(webview: vscode.Webview, media: vscode.Uri, kind: string | undefined): string {
    if (!kind) return "<!DOCTYPE html><html><body><p>Unsupported file type.</p></body></html>";
    const n = nonce();
    const uri = (f: string) => webview.asWebviewUri(vscode.Uri.joinPath(media, f));
    const csp = [
      "default-src 'none'",
      `img-src ${webview.cspSource} blob: data:`,
      "media-src blob: data:",
      `style-src ${webview.cspSource} 'unsafe-inline'${kind === "epub" ? " blob:" : ""}`,
      `font-src ${webview.cspSource} blob: data:`,
      `script-src 'nonce-${n}'${kind === "heic" ? " 'wasm-unsafe-eval'" : ""}`,
      kind === "epub" ? "frame-src blob:" : "",
    ]
      .filter(Boolean)
      .join("; ");
    const extraScripts = kind === "heic" ? `<script nonce="${n}" src="${uri("libheif.js")}"></script>` : "";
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

  /** The archive cache only lives for one session. */
  static async clearCache(context: vscode.ExtensionContext): Promise<void> {
    try {
      await vscode.workspace.fs.delete(vscode.Uri.joinPath(context.globalStorageUri, "archive-cache"), {
        recursive: true,
        useTrash: false,
      });
    } catch {
      /* nothing cached */
    }
  }
}
