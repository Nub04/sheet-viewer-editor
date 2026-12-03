// PowerPoint preview controller: ties the provider, the webview and powerpoint.ts together.
// Slides come from the user's installed PowerPoint (exported as PNG). Without it,
// the webview gets the slide text instead.
import * as vscode from "vscode";
import * as fs from "fs";
import * as os from "os";
import * as path from "path";
import {
  DeckListener,
  DeckSubscription,
  OutlineSlide,
  SlideCache,
  currentHost,
  describeExportError,
  exportCacheKey,
  extractOutline,
  isProcessAlive,
  openWithWindowsShell,
  sessionDir,
  sweepExportLeftovers,
  sweepSessions,
  WorkDir,
  wslToWindowsPath,
} from "./powerpoint";
import { isObject } from "../util";
import {
  SlideMediaItem,
  asSlideMedia,
  mediaKinds,
  readZipEntryChecked,
  readZipEntryFromFile,
  resolveSlideMedia,
  scanSlideMedia,
} from "./slideMedia";

const CACHE_DIR = "pptx-cache";
const EXPORT_WIDTH = 1920;
/** How long deactivate waits for running exports to stop at their next slide. */
const SHUTDOWN_WAIT_MS = 3_000;
/** Cache folders written before caches were per session. */
const LEGACY_ENTRY = /^[0-9a-f]{40}$/;

function cacheParent(context: vscode.ExtensionContext): string {
  return path.join(context.globalStorageUri.fsPath, CACHE_DIR);
}

/** This extension host's slide cache folder. Deleted on shutdown; swept at the next start if the host died. */
export function pptxSessionDir(context: vscode.ExtensionContext): string {
  return sessionDir(cacheParent(context), process.pid);
}

/** Webview resource roots for the cached slide images. Added to localResourceRoots by the provider. */
export function pptxResourceRoots(context: vscode.ExtensionContext): vscode.Uri[] {
  return [vscode.Uri.file(pptxSessionDir(context))];
}

function scriptPath(context: vscode.ExtensionContext): string {
  return path.join(context.extensionUri.fsPath, "dist", "export-slides.ps1");
}

/**
 * Where the Windows-side work folder is, remembered so the next start can sweep it without
 * asking PowerShell for %TEMP% (on WSL that would cost a process start on every activation).
 */
const WORK_HINT = "work.json";
const workHintsWritten = new Map<string, string>();
function rememberWorkDir(context: vscode.ExtensionContext, work: WorkDir): void {
  const text = JSON.stringify({ local: work.local, win: work.win });
  const parent = cacheParent(context);
  if (workHintsWritten.get(parent) === text) return;
  workHintsWritten.set(parent, text);
  void fs.promises
    .mkdir(parent, { recursive: true })
    .then(() => fs.promises.writeFile(path.join(parent, WORK_HINT), text))
    .catch(() => {
      workHintsWritten.delete(parent);
    });
}

async function rememberedWorkDir(context: vscode.ExtensionContext): Promise<WorkDir | undefined> {
  try {
    const w = JSON.parse(await fs.promises.readFile(path.join(cacheParent(context), WORK_HINT), "utf8"));
    if (typeof w?.local === "string" && typeof w?.win === "string" && path.basename(w.local) === "sve-pptx") return w;
  } catch {
    /* no export has run from this storage folder yet */
  }
  return undefined;
}

/** One cache per session folder (in practice one per extension host). */
const slideCaches = new Map<string, SlideCache>();
function cacheFor(context: vscode.ExtensionContext): SlideCache {
  const root = pptxSessionDir(context);
  let cache = slideCaches.get(root);
  if (!cache) {
    cache = new SlideCache({
      root,
      scriptSource: scriptPath(context),
      width: EXPORT_WIDTH,
      host: currentHost,
      scan: scanSlideMedia,
      onWorkDir: (work) => rememberWorkDir(context, work),
    });
    slideCaches.set(root, cache);
  }
  return cache;
}

/**
 * Stop exports (cooperatively) and delete this session's slide images. If an export
 * does not stop in time, its folder is left for the next start's sweep.
 */
export async function shutdownPptx(context: vscode.ExtensionContext, waitMs = SHUTDOWN_WAIT_MS): Promise<void> {
  const root = pptxSessionDir(context);
  const cache = slideCaches.get(root);
  slideCaches.delete(root);
  if (cache) {
    await cache.shutdown(waitMs);
    return;
  }
  await fs.promises.rm(root, { recursive: true, force: true }).catch(() => undefined);
}

/**
 * Remove the cache folders of extension hosts that are gone (VS Code was killed), and their
 * deck copies and out folders on the Windows side: a deck such a host left open in PowerPoint
 * is closed and PowerPoint's settings are restored (see sweepExportLeftovers).
 */
export async function sweepPptx(context: vscode.ExtensionContext): Promise<string[]> {
  const [removed] = await Promise.all([
    sweepSessions(cacheParent(context), isProcessAlive, { legacy: LEGACY_ENTRY }),
    sweepWindowsLeftovers(context).catch(() => []),
  ]);
  return removed;
}

async function sweepWindowsLeftovers(context: vscode.ExtensionContext): Promise<string[]> {
  // Outside Windows, only a folder an earlier export remembered: activation never probes
  // for PowerShell (or reads anything on the Windows side) when no deck was ever exported.
  const remembered = process.platform === "win32" ? undefined : await rememberedWorkDir(context);
  if (process.platform !== "win32" && !remembered) return [];
  const host = currentHost();
  if (host.kind === "unavailable") return [];
  let work = remembered;
  if (host.kind === "win32") {
    const dir = path.join(os.tmpdir(), "sve-pptx");
    work = { local: dir, win: dir };
  }
  if (!work) return [];
  return sweepExportLeftovers({ host, work, scriptSource: scriptPath(context) });
}

function errorMessage(err: unknown): string {
  return err instanceof Error ? err.message : String(err);
}

export class PptxPreview {
  private disposed = false;
  private loadSeq = 0;
  /** Identity of the current subscription; events from an older one are dropped. */
  private token = {};
  private sub?: DeckSubscription;
  private key?: string;
  /** Everything posted for the current deck, replayed when the webview is rebuilt. */
  private log: unknown[] = [];
  /** Moving media of the current deck version, by slide (from the scan). */
  private media?: SlideMediaItem[][];
  /** Number of the latest wantMedia: only that one is answered. */
  private mediaSeq = 0;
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
        // The webview was rebuilt (tab shown again): the same deck replays, it is never exported again.
        await this.load();
        return true;
      case "rerender":
        await this.run(true);
        return true;
      case "wantMedia":
        // Not awaited: a newer request supersedes this one while its GIFs are read.
        if (Number.isInteger(msg.index)) void this.sendSlideMedia(msg.index as number).catch(() => undefined);
        return true;
      case "openInPowerPoint":
        try {
          await this.openInPowerPoint();
        } catch {
          // Not fatal: the slides stay. Details stay out of the webview: they can echo local paths.
          this.post({ type: "notice", message: "Couldn't open the file in PowerPoint." });
        }
        return true;
      default:
        return false;
    }
  }

  dispose(): void {
    if (this.disposed) return;
    this.disposed = true;
    this.loadSeq++;
    this.token = {};
    this.sub?.close();
    this.sub = undefined;
    this.log = [];
    this.media = undefined;
  }

  private post(msg: unknown): void {
    if (this.disposed) return;
    Promise.resolve(this.panel.webview.postMessage(msg)).catch(() => undefined);
  }

  /** Post and remember, so a rebuilt webview gets the same messages again. */
  private emit(msg: unknown): void {
    if (this.disposed) return;
    this.log.push(msg);
    this.post(msg);
  }

  private replay(): void {
    for (const msg of this.log) this.post(msg);
  }

  private assetUrl(file: string): string {
    // Each export job has its own folder, so a URL never changes meaning: no cache-busting stamp.
    return this.panel.webview.asWebviewUri(vscode.Uri.file(file)).toString();
  }

  private async showOutline(reason: string, outline: () => Promise<OutlineSlide[]>, token: object): Promise<void> {
    let slides: OutlineSlide[];
    try {
      slides = await outline();
    } catch (err) {
      if (token === this.token) this.emit({ type: "error", message: errorMessage(err) });
      return;
    }
    if (token === this.token) this.emit({ type: "outline", name: this.name, reason, slides });
  }

  private listener(token: object): DeckListener {
    const live = () => !this.disposed && token === this.token;
    return {
      start: (i) => {
        if (live()) this.emit({ type: "slidesStart", name: this.name, count: i.count, width: i.width, height: i.height });
      },
      slide: (s) => {
        if (live()) {
          this.emit({ type: "slide", index: s.index, src: this.assetUrl(s.path), thumb: this.assetUrl(s.thumb), hidden: s.hidden, notes: s.notes });
        }
      },
      notice: (message) => {
        // post, not emit: a rebuilt webview needn't repeat it.
        if (live()) this.post({ type: "notice", message });
      },
      media: (m) => {
        if (!live()) return;
        this.media = asSlideMedia(m);
        if (this.media) this.emit({ type: "media", slides: mediaKinds(this.media) });
      },
      done: (r) => {
        if (live()) this.emit({ type: "slidesDone", fromCache: r.fromCache, ms: r.ms });
      },
      fail: (err, outline) => {
        if (!live()) return;
        if (!outline) this.emit({ type: "error", message: errorMessage(err) });
        else void this.showOutline(describeExportError(err), outline, token);
      },
    };
  }

  private async run(force: boolean): Promise<void> {
    if (this.disposed) return;
    const seq = ++this.loadSeq;
    const stale = () => this.disposed || seq !== this.loadSeq;

    // Only stat here: the deck is read only when an export (or the outline) needs it.
    let stat: vscode.FileStat;
    try {
      stat = await vscode.workspace.fs.stat(this.uri);
    } catch (err) {
      if (stale()) return;
      this.switchTo(undefined);
      this.emit({ type: "error", message: errorMessage(err) });
      return;
    }
    if (stale()) return;

    const version = exportCacheKey(this.uri.toString(), stat.mtime, stat.size, EXPORT_WIDTH);
    const host = currentHost();
    if (host.kind === "unavailable") {
      const key = `outline:${version}`;
      if (!force && key === this.key && this.log.length) return this.replay();
      this.switchTo(key);
      const token = this.token;
      let bytes: Uint8Array;
      try {
        bytes = await this.readFile(this.uri);
      } catch (err) {
        if (token === this.token) this.emit({ type: "error", message: errorMessage(err) });
        return;
      }
      if (token !== this.token) return;
      await this.showOutline(host.reason, () => extractOutline(bytes), token);
      return;
    }

    const key = version;
    if (!force && key === this.key && this.sub) {
      // Same deck version (a reload of the webview): replay what was sent, keep any export running.
      this.replay();
      return;
    }
    // Subscribe first, then let the old subscription go: a Re-render of a deck that is
    // still exporting joins that export instead of cancelling and restarting it.
    const old = this.sub;
    this.switchTo(key);
    this.sub = cacheFor(this.context).open(
      { key, ext: this.ext, force, read: () => this.readFile(this.uri) },
      this.listener(this.token),
    );
    old?.close();
  }

  /** Start a new message log for a new deck version. Leaves the old subscription to the caller. */
  private switchTo(key: string | undefined): void {
    if (key === undefined || key.startsWith("outline:")) {
      this.sub?.close();
      this.sub = undefined;
    } else {
      this.sub = undefined;
    }
    this.key = key;
    this.token = {};
    this.log = [];
    this.media = undefined;
  }

  /**
   * Answer the webview's wantMedia for slide `index` (1-based): badges for video and audio,
   * and the bytes of each GIF that may play in place. Only the latest request is answered.
   * GIFs are read from the file one entry at a time; the deck is never held in memory.
   */
  private async sendSlideMedia(index: number): Promise<void> {
    const seq = ++this.mediaSeq;
    const token = this.token;
    const key = this.key;
    const items = this.media?.[index - 1];
    if (!items?.length || !key) return;
    const current = () => !this.disposed && seq === this.mediaSeq && token === this.token;
    // The scan describes this version of the file; a changed file is reloaded instead.
    let stat: vscode.FileStat;
    try {
      stat = await vscode.workspace.fs.stat(this.uri);
    } catch {
      return;
    }
    if (!current() || exportCacheKey(this.uri.toString(), stat.mtime, stat.size, EXPORT_WIDTH) !== key) return;
    let deck: Promise<Uint8Array> | undefined;
    const read = async (entry: string, maxBytes: number) => {
      if (this.uri.scheme === "file") return readZipEntryFromFile(this.uri.fsPath, entry, maxBytes);
      // Other file systems: one whole read per request, dropped when the answer is sent.
      deck ??= this.readFile(this.uri);
      return readZipEntryChecked(await deck, entry, maxBytes);
    };
    const out = await resolveSlideMedia(items, read, current);
    if (!out || !current()) return;
    // post, not emit: GIF bytes never stay in the replay log. A rebuilt webview asks again.
    this.post({ type: "slideMedia", index, items: out });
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
