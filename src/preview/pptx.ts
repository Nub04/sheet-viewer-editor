// PowerPoint preview controller: ties the provider, the webview and powerpoint.ts together.
// Slides come from the user's installed PowerPoint (exported as PNG). Without it,
// the webview gets the slide text instead.
import * as vscode from "vscode";
import * as fs from "fs";
import * as path from "path";
import {
  DeckExport,
  ExportError,
  OutlineSlide,
  currentHost,
  describeExportError,
  evictCache,
  exportCacheKey,
  extractOutline,
  openWithWindowsShell,
  runExclusive,
  wslToWindowsPath,
} from "./powerpoint";
import { isObject } from "../util";

const CACHE_DIR = "pptx-cache";
const EXPORT_WIDTH = 1920;
const MANIFEST_VERSION = 1;
const EVICT_DELAY_MS = 5_000;

interface ManifestSlide {
  index: number;
  file: string;
  hidden: boolean;
  notes: string;
}

interface Manifest {
  version: number;
  name: string;
  count: number;
  width: number;
  height: number;
  slides: ManifestSlide[];
}

/** Webview resource roots for the cached slide images. Added to localResourceRoots by the provider. */
export function pptxResourceRoots(context: vscode.ExtensionContext): vscode.Uri[] {
  return [vscode.Uri.joinPath(context.globalStorageUri, CACHE_DIR)];
}

function cacheRoot(context: vscode.ExtensionContext): string {
  return path.join(context.globalStorageUri.fsPath, CACHE_DIR);
}

function scriptPath(context: vscode.ExtensionContext): string {
  return path.join(context.extensionUri.fsPath, "dist", "export-slides.ps1");
}

function errorMessage(err: unknown): string {
  return err instanceof Error ? err.message : String(err);
}

/** A cached export is valid only if its manifest is complete and every PNG it lists exists. */
function readManifest(dir: string): Manifest | undefined {
  try {
    const m = JSON.parse(fs.readFileSync(path.join(dir, "manifest.json"), "utf8")) as Manifest;
    if (m.version !== MANIFEST_VERSION || !Array.isArray(m.slides) || m.slides.length !== m.count) return undefined;
    for (const s of m.slides) {
      if (!fs.existsSync(path.join(dir, s.file))) return undefined;
    }
    return m;
  } catch {
    return undefined;
  }
}

/** Write the manifest last, through a temp file, so a partial export is never a cache hit. */
async function writeManifest(dir: string, manifest: Manifest): Promise<void> {
  const target = path.join(dir, "manifest.json");
  const tmp = `${target}.tmp`;
  await fs.promises.writeFile(tmp, JSON.stringify(manifest));
  await fs.promises.rename(tmp, target);
}

let evictTimer: NodeJS.Timeout | undefined;
/** Eviction runs a few seconds after an export, never on activation. */
function scheduleEviction(root: string): void {
  if (evictTimer) return;
  evictTimer = setTimeout(() => {
    evictTimer = undefined;
    void evictCache(root).catch(() => undefined);
  }, EVICT_DELAY_MS);
  evictTimer.unref?.();
}

export class PptxPreview {
  private generation = 0;
  private disposed = false;
  private current?: DeckExport;
  private readonly name: string;
  private readonly ext: string;

  constructor(
    private readonly context: vscode.ExtensionContext,
    private readonly panel: vscode.WebviewPanel,
    private readonly uri: vscode.Uri,
    private readonly readFile: (u: vscode.Uri) => Promise<Uint8Array>,
  ) {
    this.name = uri.path.split("/").pop() || "presentation";
    this.ext = (this.name.split(".").pop() || "").toLowerCase();
  }

  /** Called on "ready" and whenever the file changes on disk. */
  async load(): Promise<void> {
    await this.run(false);
  }

  /** Returns true when the message was handled here. */
  async onMessage(msg: unknown): Promise<boolean> {
    if (!isObject(msg)) return false;
    switch (msg.type) {
      case "ready":
        await this.load();
        return true;
      case "rerender":
        await this.run(true);
        return true;
      case "openInPowerPoint":
        try {
          await this.openInPowerPoint();
        } catch {
          // Details stay out of the webview: they can echo local paths and command lines.
          this.post({ type: "error", message: "Couldn't open the file in PowerPoint." });
        }
        return true;
      default:
        return false;
    }
  }

  dispose(): void {
    this.disposed = true;
    this.generation++;
    this.current?.cancel();
  }

  private post(msg: unknown): void {
    if (this.disposed) return;
    Promise.resolve(this.panel.webview.postMessage(msg)).catch(() => undefined);
  }

  private assetUrl(file: string, stamp: number): string {
    return `${this.panel.webview.asWebviewUri(vscode.Uri.file(file))}?v=${stamp}`;
  }

  private postOutline(bytes: Uint8Array, reason: string): void {
    let slides: OutlineSlide[];
    try {
      slides = extractOutline(bytes);
    } catch (err) {
      this.post({ type: "error", message: errorMessage(err) });
      return;
    }
    this.post({ type: "outline", name: this.name, reason, slides });
  }

  private postCached(manifest: Manifest, dir: string, stamp: number, ms: number): void {
    this.post({
      type: "slidesStart",
      name: manifest.name,
      count: manifest.count,
      width: manifest.width,
      height: manifest.height,
    });
    for (const s of manifest.slides) {
      this.post({
        type: "slide",
        index: s.index,
        src: this.assetUrl(path.join(dir, s.file), stamp),
        hidden: s.hidden,
        notes: s.notes,
      });
    }
    this.post({ type: "slidesDone", fromCache: true, ms });
  }

  private async run(force: boolean): Promise<void> {
    if (this.disposed) return;
    const gen = ++this.generation;
    this.current?.cancel();
    const stale = () => this.disposed || gen !== this.generation;

    let bytes: Uint8Array;
    let stat: vscode.FileStat;
    try {
      bytes = await this.readFile(this.uri);
      stat = await vscode.workspace.fs.stat(this.uri);
    } catch (err) {
      if (!stale()) this.post({ type: "error", message: errorMessage(err) });
      return;
    }
    if (stale()) return;

    const host = currentHost();
    if (host.kind === "unavailable") {
      this.postOutline(bytes, host.reason);
      return;
    }

    const key = exportCacheKey(this.uri.toString(), stat.mtime, stat.size, EXPORT_WIDTH);
    const root = cacheRoot(this.context);
    const dir = path.join(root, key);
    if (force) await fs.promises.rm(dir, { recursive: true, force: true }).catch(() => undefined);
    const stamp = Date.now();

    if (!force) {
      const cached = readManifest(dir);
      if (cached) {
        const now = new Date();
        await fs.promises.utimes(path.join(dir, "manifest.json"), now, now).catch(() => undefined);
        this.postCached(cached, dir, stamp, 0);
        return;
      }
    }

    const slides: ManifestSlide[] = [];
    let info: { count: number; width: number; height: number } | undefined;
    const job: DeckExport = new DeckExport({
      bytes,
      ext: this.ext,
      width: EXPORT_WIDTH,
      host,
      scriptSource: scriptPath(this.context),
      onInfo: async (i) => {
        if (stale()) return job.cancel();
        info = i;
        await fs.promises.mkdir(dir, { recursive: true });
        this.post({ type: "slidesStart", name: this.name, count: i.count, width: i.width, height: i.height });
      },
      onSlide: async (s) => {
        if (stale()) return job.cancel();
        const file = `slide${s.index}.png`;
        const dest = path.join(dir, file);
        // Copy, then delete the temp PNG: copy+unlink also works across filesystems.
        await fs.promises.copyFile(s.pngPath, dest);
        await fs.promises.rm(s.pngPath, { force: true }).catch(() => undefined);
        slides.push({ index: s.index, file, hidden: s.hidden, notes: s.notes });
        this.post({
          type: "slide",
          index: s.index,
          src: this.assetUrl(dest, stamp),
          hidden: s.hidden,
          notes: s.notes,
        });
      },
    });
    this.current = job;

    try {
      // A folder without a manifest (failed or cancelled run) is simply written over
      // by the next export of this key, and it ages out through eviction. It is not
      // deleted here: another window may own the same key, and the manifest is only
      // written after the queue is released.
      const summary = await runExclusive(() => job.run());
      if (!info) throw new ExportError("no-output", "PowerPoint produced no slides.");
      await writeManifest(dir, {
        version: MANIFEST_VERSION,
        name: this.name,
        count: summary.count,
        width: summary.width,
        height: summary.height,
        slides,
      });
      scheduleEviction(root);
      if (!stale()) this.post({ type: "slidesDone", fromCache: false, ms: summary.ms });
    } catch (err) {
      if (job.isCancelled || stale()) return;
      // A partial export has no manifest, so it can't be a cache hit. Remove it.
      await fs.promises.rm(dir, { recursive: true, force: true }).catch(() => undefined);
      this.postOutline(bytes, describeExportError(err));
    } finally {
      if (this.current === job) this.current = undefined;
    }
  }

  private async openInPowerPoint(): Promise<void> {
    const host = currentHost();
    if (this.uri.scheme === "file" && host.kind === "win32") {
      await openWithWindowsShell(host.powershell, this.uri.fsPath);
    } else if (this.uri.scheme === "file" && host.kind === "wsl") {
      await openWithWindowsShell(host.powershell, await wslToWindowsPath(this.uri.fsPath));
    } else {
      await vscode.env.openExternal(this.uri);
    }
  }
}
