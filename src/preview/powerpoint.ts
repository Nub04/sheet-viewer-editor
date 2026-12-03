// PowerPoint slide export and the text outline fallback, host side.
//
// Deliberately free of any `vscode` import: ./pptx.ts wires this to the
// extension host and the webview, and the tests load the bundled build directly.
import { ChildProcess, execFile, spawn } from "child_process";
import { createHash, randomBytes } from "crypto";
import * as fs from "fs";
import * as os from "os";
import * as path from "path";
import { strFromU8, unzipSync } from "fflate";

export const EXPORT_TIMEOUT_MS = 120_000;
export const PER_SLIDE_MS = 2_000;
const CANCEL_GRACE_MS = 4_000;
const KILL_SETTLE_MS = 5_000;
const STDERR_LIMIT = 4_000;

// ---------------------------------------------------------------------------
// Script output: one JSON object per line.
// ---------------------------------------------------------------------------

export type ExportEvent =
  | { type: "info"; count: number; width: number; height: number }
  | { type: "slide"; index: number; file: string; hidden: boolean; notes: string }
  | { type: "cancelled" }
  | { type: "error"; code: string; message: string };

const isCount = (v: unknown): v is number => typeof v === "number" && Number.isSafeInteger(v) && v >= 0;

/** Parse one stdout line. Anything that is not one of our JSON events is ignored. */
export function parseExportLine(line: string): ExportEvent | undefined {
  const text = line.replace(/^\uFEFF/, "").trim();
  if (!text.startsWith("{")) return undefined;
  let obj: any;
  try {
    obj = JSON.parse(text);
  } catch {
    return undefined;
  }
  if (!obj || typeof obj !== "object") return undefined;
  switch (obj.type) {
    case "info":
      if (isCount(obj.count) && isCount(obj.width) && isCount(obj.height)) {
        return { type: "info", count: obj.count, width: obj.width, height: obj.height };
      }
      return undefined;
    case "slide":
      if (isCount(obj.index) && typeof obj.file === "string" && /^slide\d+\.png$/.test(obj.file)) {
        return {
          type: "slide",
          index: obj.index,
          file: obj.file,
          hidden: obj.hidden === true,
          notes: typeof obj.notes === "string" ? obj.notes : "",
        };
      }
      return undefined;
    case "cancelled":
      return { type: "cancelled" };
    case "error":
      return {
        type: "error",
        code: typeof obj.code === "string" ? obj.code : "",
        message: typeof obj.message === "string" ? obj.message : "Export failed.",
      };
    default:
      return undefined;
  }
}

/**
 * Incremental line splitter for the child's stdout. Chunks may end mid-line,
 * and a BOM or CR may precede a line.
 */
export function createLineParser(onEvent: (ev: ExportEvent) => void): {
  push(chunk: string): void;
  end(): void;
} {
  let pending = "";
  const emit = (line: string) => {
    const ev = parseExportLine(line);
    if (ev) onEvent(ev);
  };
  return {
    push(chunk: string) {
      pending += chunk;
      let nl = pending.indexOf("\n");
      while (nl >= 0) {
        const line = pending.slice(0, nl);
        pending = pending.slice(nl + 1);
        emit(line);
        nl = pending.indexOf("\n");
      }
    },
    end() {
      const rest = pending;
      pending = "";
      if (rest.trim()) emit(rest);
    },
  };
}

// ---------------------------------------------------------------------------
// Cache keys and eviction.
// ---------------------------------------------------------------------------

/** Cache folder name: changes when the file, its mtime, its size or the export width changes. */
export function exportCacheKey(uri: string, mtimeMs: number, size: number, width: number): string {
  return createHash("sha1").update(`${uri}\n${mtimeMs}\n${size}\n${width}`).digest("hex");
}

export interface CacheEntry {
  key: string;
  lastUsed: number;
}

export const CACHE_KEEP_COUNT = 30;
export const CACHE_MAX_AGE_MS = 14 * 24 * 60 * 60 * 1000;

/**
 * Keys to delete: everything beyond the `keepCount` most recently used decks
 * that is also older than `maxAgeMs`. A deck survives if either rule keeps it.
 */
export function selectEvictions(
  entries: CacheEntry[],
  now: number,
  keepCount = CACHE_KEEP_COUNT,
  maxAgeMs = CACHE_MAX_AGE_MS,
): string[] {
  const newestFirst = [...entries].sort((a, b) => b.lastUsed - a.lastUsed);
  const out: string[] = [];
  newestFirst.forEach((entry, rank) => {
    if (rank >= keepCount && now - entry.lastUsed > maxAgeMs) out.push(entry.key);
  });
  return out;
}

/** Remove stale cache folders under `root`. Only folders named like our keys are touched. */
export async function evictCache(root: string, now = Date.now()): Promise<string[]> {
  let names: string[];
  try {
    names = await fs.promises.readdir(root);
  } catch {
    return [];
  }
  const entries: CacheEntry[] = [];
  for (const name of names) {
    if (!/^[0-9a-f]{40}$/.test(name)) continue;
    try {
      const st = await fs.promises.stat(path.join(root, name, "manifest.json"));
      entries.push({ key: name, lastUsed: st.mtimeMs });
    } catch {
      // No manifest: an export running now (in this window or another) or a failed one.
      // Its folder age ranks it, so a running export is not removed while it is young.
      const dir = await fs.promises.stat(path.join(root, name)).catch(() => undefined);
      entries.push({ key: name, lastUsed: dir?.mtimeMs ?? 0 });
    }
  }
  const doomed = selectEvictions(entries, now);
  for (const key of doomed) {
    await fs.promises.rm(path.join(root, key), { recursive: true, force: true }).catch(() => undefined);
  }
  return doomed;
}

// ---------------------------------------------------------------------------
// Platform detection.
// ---------------------------------------------------------------------------

export type Host =
  | { kind: "win32"; powershell: string }
  | { kind: "wsl"; powershell: string }
  | { kind: "unavailable"; reason: string };

export interface HostProbe {
  platform: string;
  env: Record<string, string | undefined>;
  osRelease: string;
  exists(p: string): boolean;
  mountsText(): string;
}

/** Drive mounts of the Windows filesystem inside WSL, `/mnt/c` first. */
export function windowsMountCandidates(mounts: string): string[] {
  const found: string[] = [];
  for (const line of mounts.split("\n")) {
    const fields = line.split(" ");
    if (fields.length < 3) continue;
    const mountPoint = fields[1].replace(/\\040/g, " ");
    if ((fields[2] === "9p" || fields[2] === "drvfs") && /^\/mnt\/[a-z]$/.test(mountPoint)) {
      found.push(mountPoint);
    }
  }
  return found.sort((a, b) => (a === "/mnt/c" ? -1 : b === "/mnt/c" ? 1 : a.localeCompare(b)));
}

export function detectHost(probe: HostProbe): Host {
  if (probe.platform === "win32") {
    const root = probe.env.SystemRoot || probe.env.SYSTEMROOT || "C:\\Windows";
    return {
      kind: "win32",
      powershell: path.win32.join(root, "System32", "WindowsPowerShell", "v1.0", "powershell.exe"),
    };
  }
  if (probe.platform === "linux" && (probe.env.WSL_DISTRO_NAME || /microsoft/i.test(probe.osRelease))) {
    for (const mount of windowsMountCandidates(probe.mountsText())) {
      const exe = `${mount}/Windows/System32/WindowsPowerShell/v1.0/powershell.exe`;
      if (probe.exists(exe)) return { kind: "wsl", powershell: exe };
    }
    return {
      kind: "unavailable",
      reason: "PowerPoint isn't available here (WSL, but Windows PowerShell wasn't found)",
    };
  }
  const where = probe.platform === "linux" ? "Linux" : probe.platform === "darwin" ? "macOS" : probe.platform;
  return { kind: "unavailable", reason: `PowerPoint isn't available here (${where})` };
}

export function realHostProbe(): HostProbe {
  return {
    platform: process.platform,
    env: process.env,
    osRelease: os.release(),
    exists: (p) => fs.existsSync(p),
    mountsText: () => {
      try {
        return fs.readFileSync("/proc/mounts", "utf8");
      } catch {
        return "";
      }
    },
  };
}

let cachedHost: Host | undefined;
/** Detected once per extension host process. */
export function currentHost(): Host {
  return (cachedHost ??= detectHost(realHostProbe()));
}

function execText(file: string, args: string[]): Promise<string> {
  return new Promise((resolve, reject) => {
    execFile(file, args, { windowsHide: true, timeout: 20_000 }, (err, stdout) => {
      if (err) reject(err);
      else resolve(String(stdout));
    });
  });
}

/** The Windows %TEMP% directory, as a Windows path and as the WSL path to it. */
let winTempPromise: Promise<{ win: string; local: string }> | undefined;
function windowsTemp(powershell: string): Promise<{ win: string; local: string }> {
  winTempPromise ??= (async () => {
    const win = (
      await execText(powershell, ["-NoProfile", "-NonInteractive", "-Command", "[IO.Path]::GetTempPath()"])
    )
      .trim()
      .replace(/[\\/]+$/, "");
    const local = (await execText("wslpath", ["-u", win])).trim();
    return { win, local };
  })();
  winTempPromise.catch(() => {
    winTempPromise = undefined;
  });
  return winTempPromise;
}

// ---------------------------------------------------------------------------
// Export: copy the deck to the Windows side, run the script, read its output.
// ---------------------------------------------------------------------------

export class ExportError extends Error {
  constructor(
    readonly code: string,
    message: string,
  ) {
    super(message);
    this.name = "ExportError";
  }
}

export interface ExportSummary {
  count: number;
  width: number;
  height: number;
  ms: number;
}

export interface SlideEvent {
  index: number;
  hidden: boolean;
  notes: string;
  /** Local path of the PNG the script just wrote (on the Windows side, reachable from this process). */
  pngPath: string;
}

/** Time limits. Injectable so the tests can exercise the timeout and kill paths in seconds. */
export interface ExportTimeouts {
  /** Limit from spawn until the "info" line arrives. */
  totalMs: number;
  /** Added to the limit for every slide once the slide count is known. */
  perSlideMs: number;
  /** Time between the cancel flag and a kill. */
  cancelGraceMs: number;
  /** After a kill, settle even if the child never reports "close" (its pipes may stay open). */
  settleMs: number;
}

export const DEFAULT_TIMEOUTS: ExportTimeouts = {
  totalMs: EXPORT_TIMEOUT_MS,
  perSlideMs: PER_SLIDE_MS,
  cancelGraceMs: CANCEL_GRACE_MS,
  settleMs: KILL_SETTLE_MS,
};

export interface ExportOptions {
  bytes: Uint8Array;
  /** "pptx" or "pptm". */
  ext: string;
  width: number;
  host: Host;
  /** Local path of the bundled export-slides.ps1. */
  scriptSource: string;
  timeouts?: Partial<ExportTimeouts>;
  onInfo?: (info: { count: number; width: number; height: number }) => void | Promise<void>;
  onSlide: (slide: SlideEvent) => void | Promise<void>;
}

const OLE_MAGIC = [0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1];

/**
 * What a .pptx or .pptm must look like before PowerPoint is asked to open it. An OLE
 * container is an encrypted (or rights-protected) package: PowerPoint would then show a password dialog on
 * the user's desktop and wait for it, so such a file never reaches PowerPoint.
 */
export function checkPackage(bytes: Uint8Array): ExportError | undefined {
  if (bytes.length >= OLE_MAGIC.length && OLE_MAGIC.every((b, i) => bytes[i] === b)) {
    return new ExportError("encrypted", "The presentation is encrypted or password protected.");
  }
  if (bytes.length < 4 || bytes[0] !== 0x50 || bytes[1] !== 0x4b) {
    return new ExportError("invalid-package", "This file isn't a valid PowerPoint package.");
  }
  return undefined;
}

/** The short reason shown next to the slide text when PowerPoint can't export a deck. */
export function describeExportError(err: unknown): string {
  if (err instanceof ExportError) {
    switch (err.code) {
      case "not-installed":
        return "Microsoft PowerPoint isn't installed on this computer";
      case "encrypted":
        return "The presentation is encrypted or password protected, so PowerPoint can't preview it here";
      case "invalid-package":
        return "This file isn't a valid PowerPoint package";
      case "open-failed":
        return "PowerPoint couldn't open this file. It may be damaged";
      case "timeout":
        return "PowerPoint took too long to export this deck";
    }
  }
  return `PowerPoint couldn't export this deck (${err instanceof Error ? err.message : String(err)})`;
}

type AbortReason = "timeout" | "callback" | "cancel";

/**
 * One export job. `run()` is queued through `runExclusive`, and `cancel()` may be
 * called at any time: before the child exists it prevents the spawn, while the child
 * runs it writes a cancel flag the script checks between slides and, after a grace
 * period, kills it.
 */
export class DeckExport {
  private child?: ChildProcess;
  private cancelled = false;
  private graceTimer?: NodeJS.Timeout;
  private abort?: (reason: AbortReason) => void;
  private outLocal = "";
  private deckLocal = "";
  private readonly timeouts: ExportTimeouts;

  constructor(private readonly opts: ExportOptions) {
    this.timeouts = { ...DEFAULT_TIMEOUTS, ...opts.timeouts };
  }

  get isCancelled(): boolean {
    return this.cancelled;
  }

  cancel(): void {
    if (this.cancelled) return;
    this.cancelled = true;
    // Before the copy starts, run() sees the flag at its next checkpoint and never spawns.
    if (!this.outLocal) return;
    try {
      fs.writeFileSync(path.join(this.outLocal, "cancel.flag"), "");
    } catch {
      /* the grace-period kill still ends it */
    }
    if (this.child) {
      this.graceTimer = setTimeout(() => this.abort?.("cancel"), this.timeouts.cancelGraceMs);
    }
  }

  private throwIfCancelled(): void {
    if (this.cancelled) throw new ExportError("cancelled", "Export cancelled.");
  }

  async run(): Promise<ExportSummary> {
    this.throwIfCancelled();
    const { host, bytes, ext } = this.opts;
    if (host.kind === "unavailable") throw new ExportError("unavailable", host.reason);
    const bad = checkPackage(bytes);
    if (bad) throw bad;
    if (!/^[a-z]{3,4}$/.test(ext)) throw new ExportError("bad-ext", "Unsupported PowerPoint extension.");

    const work = await workDir(host);
    this.throwIfCancelled();
    const scriptWin = await ensureScript(work, this.opts.scriptSource);
    this.throwIfCancelled();
    const id = randomBytes(6).toString("hex");
    // ASCII-only names on the Windows side: the user's path never reaches PowerShell.
    const deckName = `deck-${id}.${ext}`;
    const outName = `out-${id}`;
    this.deckLocal = path.join(work.local, deckName);
    this.outLocal = path.join(work.local, outName);
    const deckWin = path.win32.join(work.win, deckName);
    const outWin = path.win32.join(work.win, outName);

    const started = Date.now();
    try {
      await fs.promises.writeFile(this.deckLocal, bytes);
      await fs.promises.mkdir(this.outLocal, { recursive: true });
      // No await between this check and the spawn inside spawnAndParse: a cancel
      // arriving earlier is honoured here, and one arriving later finds the child.
      this.throwIfCancelled();
      const args = [
        "-NoProfile",
        "-NonInteractive",
        "-ExecutionPolicy",
        "Bypass",
        "-File",
        scriptWin,
        "-In",
        deckWin,
        "-Out",
        outWin,
        "-Width",
        String(this.opts.width),
      ];
      const summary = await this.spawnAndParse(host.powershell, args);
      return { ...summary, ms: Date.now() - started };
    } finally {
      this.outLocal = "";
      await fs.promises.rm(this.deckLocal, { force: true }).catch(() => undefined);
      await fs.promises.rm(path.join(work.local, outName), { recursive: true, force: true }).catch(() => undefined);
    }
  }

  private spawnAndParse(exe: string, args: string[]): Promise<Omit<ExportSummary, "ms">> {
    return new Promise((resolve, reject) => {
      let settled = false;
      let chain: Promise<void> = Promise.resolve();
      let callbackError: unknown;
      let failure: ExportError | undefined;
      let info: { count: number; width: number; height: number } | undefined;
      let abortReason: AbortReason | undefined;
      let timer: NodeJS.Timeout | undefined;
      let deadline: NodeJS.Timeout | undefined;
      let stderr = "";

      const child = spawn(exe, args, { windowsHide: true, stdio: ["ignore", "pipe", "pipe"] });
      this.child = child;

      const settle = (conclude: (code: number | null | undefined) => void, code?: number | null) => {
        if (settled) return;
        settled = true;
        clearTimeout(timer);
        clearTimeout(deadline);
        clearTimeout(this.graceTimer);
        this.child = undefined;
        this.abort = undefined;
        conclude(code);
      };

      const conclude = (code: number | null | undefined) => {
        const tail = stderr.trim() ? ` ${stderr.trim().slice(-300)}` : "";
        if (this.cancelled) reject(new ExportError("cancelled", "Export cancelled."));
        else if (callbackError) reject(callbackError);
        else if (abortReason === "timeout") reject(new ExportError("timeout", "PowerPoint took too long to export this deck."));
        else if (failure) reject(failure);
        else if (code !== undefined && code !== 0) reject(new ExportError("exit", `PowerShell exited with code ${code}.${tail}`));
        else if (!info) reject(new ExportError("no-output", `PowerShell produced no slide data.${tail}`));
        else resolve({ count: info.count, width: info.width, height: info.height });
      };

      // Every kill goes through here. If the child does not report "close" soon
      // after, the run settles anyway and its pipes are dropped, so a stuck
      // PowerShell can never hold the export queue.
      const kill = (reason: AbortReason) => {
        if (settled) return;
        abortReason ??= reason;
        child.kill();
        deadline ??= setTimeout(() => {
          child.stdout?.destroy();
          child.stderr?.destroy();
          settle(conclude, undefined);
        }, this.timeouts.settleMs);
      };
      this.abort = kill;

      const arm = (ms: number) => {
        clearTimeout(timer);
        timer = setTimeout(() => kill("timeout"), ms);
      };
      const after = (fn: () => void | Promise<void>) => {
        chain = chain.then(fn).catch((err) => {
          callbackError ??= err;
          kill("callback");
        });
      };
      arm(this.timeouts.totalMs);

      const parser = createLineParser((ev) => {
        switch (ev.type) {
          case "info": {
            const got = { count: ev.count, width: ev.width, height: ev.height };
            info = got;
            arm(this.timeouts.totalMs + this.timeouts.perSlideMs * ev.count);
            after(() => this.opts.onInfo?.(got));
            break;
          }
          case "slide":
            after(() =>
              this.opts.onSlide({
                index: ev.index,
                hidden: ev.hidden,
                notes: ev.notes,
                pngPath: path.join(this.outLocal, ev.file),
              }),
            );
            break;
          case "error":
            failure = new ExportError(ev.code, ev.message);
            break;
        }
      });

      child.stdout.setEncoding("utf8");
      child.stdout.on("data", (chunk: string) => parser.push(chunk));
      child.stdout.on("end", () => parser.end());
      child.stderr.setEncoding("utf8");
      child.stderr.on("data", (chunk: string) => {
        if (stderr.length < STDERR_LIMIT) stderr += chunk;
      });

      child.on("error", (err) =>
        settle(() => reject(new ExportError("spawn", `Could not start PowerShell: ${err.message}`))),
      );
      child.on("close", (code) => {
        // Settle after the last stdout line has been handled.
        void chain.then(() => settle(conclude, code));
      });
    });
  }
}

/** Working folder on the Windows side (`local` for this process, `win` for PowerShell). */
async function workDir(host: Host): Promise<{ local: string; win: string }> {
  if (host.kind === "win32") {
    const dir = path.join(os.tmpdir(), "sve-pptx");
    await fs.promises.mkdir(dir, { recursive: true });
    return { local: dir, win: dir };
  }
  if (host.kind !== "wsl") throw new ExportError("unavailable", host.kind === "unavailable" ? host.reason : "");
  const temp = await windowsTemp(host.powershell);
  const local = path.join(temp.local, "sve-pptx");
  await fs.promises.mkdir(local, { recursive: true });
  return { local, win: path.win32.join(temp.win, "sve-pptx") };
}

/** Copy the script to the Windows side when it changed, so PowerShell never runs it from a UNC or extension path. */
async function ensureScript(work: { local: string; win: string }, source: string): Promise<string> {
  const want = await fs.promises.readFile(source);
  const dest = path.join(work.local, "export-slides.ps1");
  let current: Buffer | undefined;
  try {
    current = await fs.promises.readFile(dest);
  } catch {
    /* not copied yet */
  }
  if (!current || !current.equals(want)) await fs.promises.writeFile(dest, want);
  return path.win32.join(work.win, "export-slides.ps1");
}

let queueTail: Promise<unknown> = Promise.resolve();
/** One PowerPoint automation at a time. */
export function runExclusive<T>(task: () => Promise<T>): Promise<T> {
  const result = queueTail.then(task, task);
  queueTail = result.then(
    () => undefined,
    () => undefined,
  );
  return result;
}

/** Linux path to the same file as seen from Windows (WSL). */
export async function wslToWindowsPath(localPath: string): Promise<string> {
  return (await execText("wslpath", ["-w", localPath])).trim();
}

/**
 * PowerShell command that opens one file with its Windows shell association (PowerPoint for a deck).
 * The path is a single-quoted literal with quotes doubled, so it can never become code.
 * Start-Process in Windows PowerShell 5.1 takes -FilePath; it has no -LiteralPath.
 */
export function buildStartCommand(windowsPath: string): string {
  const literal = `'${windowsPath.replace(/['\u2018\u2019\u201A\u201B]/g, "$&$&")}'`;
  return `Start-Process -FilePath ${literal}`;
}

/** Open the original deck in the user's own PowerPoint, through the Windows shell. */
export function openWithWindowsShell(powershell: string, windowsPath: string): Promise<void> {
  return new Promise((resolve, reject) => {
    execFile(
      powershell,
      ["-NoProfile", "-NonInteractive", "-Command", buildStartCommand(windowsPath)],
      { windowsHide: true, timeout: 20_000 },
      (err) => (err ? reject(new ExportError("open-shell", "PowerShell couldn't start the file.")) : resolve()),
    );
  });
}

// ---------------------------------------------------------------------------
// Outline fallback: slide text from the package, with no PowerPoint.
// ---------------------------------------------------------------------------

export interface OutlineSlide {
  index: number;
  title: string;
  paragraphs: string[];
  notes: string;
}

interface XNode {
  name: string; // local name (no prefix)
  attrs: Record<string, string>; // qualified names as written
  children: XNode[];
  text: string;
}

const ENTITIES: Record<string, string> = { amp: "&", lt: "<", gt: ">", quot: '"', apos: "'" };

function decodeEntities(s: string): string {
  return s.replace(/&(#x[0-9a-fA-F]+|#\d+|[a-zA-Z]+);/g, (whole, body: string) => {
    if (body[0] === "#") {
      const cp = body[1] === "x" || body[1] === "X" ? parseInt(body.slice(2), 16) : parseInt(body.slice(1), 10);
      return Number.isFinite(cp) && cp > 0 && cp <= 0x10ffff ? String.fromCodePoint(cp) : whole;
    }
    return ENTITIES[body] ?? whole;
  });
}

const XML_TOKEN =
  /<!--[\s\S]*?-->|<!\[CDATA\[([\s\S]*?)\]\]>|<\?[\s\S]*?\?>|<![^>]*>|<\/([^\s>]+)\s*>|<([^\s/>]+)((?:\s+[^\s=/>]+\s*=\s*(?:"[^"]*"|'[^']*'))*)\s*(\/?)>|([^<]+)/g;
const XML_ATTR = /([^\s=]+)\s*=\s*(?:"([^"]*)"|'([^']*)')/g;

/** Small forgiving XML reader: enough for OOXML parts, no DTDs, no namespaces resolved. */
function parseXml(xml: string): XNode {
  const root: XNode = { name: "", attrs: {}, children: [], text: "" };
  const stack: XNode[] = [root];
  for (const m of xml.matchAll(XML_TOKEN)) {
    const top = stack[stack.length - 1];
    if (m[1] !== undefined) {
      top.text += m[1];
    } else if (m[0].startsWith("<!") || m[0].startsWith("<?")) {
      continue;
    } else if (m[2] !== undefined) {
      if (stack.length > 1) stack.pop();
    } else if (m[3] !== undefined) {
      const attrs: Record<string, string> = {};
      for (const a of (m[4] || "").matchAll(XML_ATTR)) attrs[a[1]] = decodeEntities(a[2] ?? a[3] ?? "");
      const node: XNode = { name: m[3].split(":").pop() || m[3], attrs, children: [], text: "" };
      top.children.push(node);
      if (m[5] !== "/") stack.push(node);
    } else if (m[6] !== undefined) {
      top.text += decodeEntities(m[6]);
    }
  }
  return root;
}

function descendants(node: XNode, name: string, out: XNode[] = []): XNode[] {
  for (const child of node.children) {
    if (child.name === name) out.push(child);
    descendants(child, name, out);
  }
  return out;
}

function collectShapes(node: XNode, out: XNode[]): void {
  for (const child of node.children) {
    if (child.name === "sp" || child.name === "graphicFrame") out.push(child);
    else if (child.name === "grpSp") collectShapes(child, out);
  }
}

/** Placeholder type of a shape: "title", "body", "sldNum", ...; undefined for plain shapes. */
function placeholderType(shape: XNode): string | undefined {
  const ph = descendants(shape, "ph")[0];
  if (!ph) return undefined;
  return ph.attrs.type ?? "obj";
}

/** Text of one a:p: runs and fields in order, a:br as a line break, slide-number fields dropped. */
function paragraphText(p: XNode): string {
  let out = "";
  for (const child of p.children) {
    if (child.name === "r") {
      for (const t of child.children) if (t.name === "t") out += t.text;
    } else if (child.name === "fld") {
      if (/^slidenum/i.test(child.attrs.type || "")) continue;
      for (const t of child.children) if (t.name === "t") out += t.text;
    } else if (child.name === "br") {
      out += "\n";
    }
  }
  return out
    .split("\n")
    .map((line) => line.trim())
    .join("\n")
    .trim();
}

const SKIPPED_PLACEHOLDERS = new Set(["sldNum", "dt", "ftr"]);

function readSlide(xml: string): { title: string; paragraphs: string[] } {
  const root = parseXml(xml);
  const spTree = descendants(root, "spTree")[0] ?? root;
  const shapes: XNode[] = [];
  collectShapes(spTree, shapes);
  let title = "";
  let titleFound = false;
  const paragraphs: string[] = [];
  for (const shape of shapes) {
    const type = placeholderType(shape);
    if (type && SKIPPED_PLACEHOLDERS.has(type)) continue;
    const texts = descendants(shape, "p").map(paragraphText).filter(Boolean);
    if (!titleFound && (type === "title" || type === "ctrTitle")) {
      title = texts.join(" ");
      titleFound = true;
      continue;
    }
    paragraphs.push(...texts);
  }
  return { title, paragraphs };
}

function readNotes(xml: string): string {
  const root = parseXml(xml);
  const spTree = descendants(root, "spTree")[0] ?? root;
  const shapes: XNode[] = [];
  collectShapes(spTree, shapes);
  const parts: string[] = [];
  for (const shape of shapes) {
    if (placeholderType(shape) === "body") parts.push(...descendants(shape, "p").map(paragraphText).filter(Boolean));
  }
  return parts.join("\n");
}

interface Relationship {
  id: string;
  type: string;
  target: string;
}

function readRels(xml: string): Relationship[] {
  return descendants(parseXml(xml), "Relationship").map((r) => ({
    id: r.attrs.Id ?? "",
    type: r.attrs.Type ?? "",
    target: r.attrs.Target ?? "",
  }));
}

/** Resolve a relationship target (relative or "/absolute") against the folder of its source part. */
function resolvePart(baseDir: string, target: string): string {
  const raw = target.startsWith("/") ? target.slice(1) : `${baseDir}${target}`;
  const out: string[] = [];
  for (const seg of raw.split("/")) {
    if (!seg || seg === ".") continue;
    if (seg === "..") out.pop();
    else out.push(seg);
  }
  return out.join("/");
}

const MAX_PART_BYTES = 16 * 1024 * 1024;
const MAX_TOTAL_BYTES = 64 * 1024 * 1024;

const keepPart = (name: string): boolean =>
  name === "ppt/presentation.xml" ||
  name === "ppt/_rels/presentation.xml.rels" ||
  name.startsWith("ppt/slides/") ||
  name.startsWith("ppt/notesSlides/");

/**
 * Slide text in presentation order, with notes. Reads only the XML parts it
 * needs: media and layouts are never inflated.
 */
export function extractOutline(bytes: Uint8Array): OutlineSlide[] {
  const bad = checkPackage(bytes);
  if (bad) throw new Error(bad.message);
  // fflate allocates each part from the size the archive header declares, so the
  // declared sizes are capped, per part and in total, before anything is inflated.
  let declaredTotal = 0;
  let files: Record<string, Uint8Array>;
  try {
    files = unzipSync(bytes, {
      filter: (f) => {
        if (!keepPart(f.name)) return false;
        if (f.originalSize > MAX_PART_BYTES || declaredTotal + f.originalSize > MAX_TOTAL_BYTES) return false;
        declaredTotal += f.originalSize;
        return true;
      },
    });
  } catch {
    throw new Error("This file isn't a readable PowerPoint package.");
  }
  const presBytes = files["ppt/presentation.xml"];
  if (!presBytes) throw new Error("This file is not a PowerPoint presentation.");
  const presRelsBytes = files["ppt/_rels/presentation.xml.rels"];
  const presRels = new Map(presRelsBytes ? readRels(strFromU8(presRelsBytes)).map((r) => [r.id, r]) : []);
  const pres = parseXml(strFromU8(presBytes));

  const slides: OutlineSlide[] = [];
  for (const sldId of descendants(pres, "sldId")) {
    // The relationship id is the attribute ending in ":id" (r:id); the bare "id" is the slide number.
    const ridKey = Object.keys(sldId.attrs).find((k) => k.endsWith(":id"));
    const rel = ridKey ? presRels.get(sldId.attrs[ridKey]) : undefined;
    if (!rel) continue;
    const slidePath = resolvePart("ppt/", rel.target);
    // A part skipped by the size cap keeps its place, so later slide numbers still match the deck.
    const slideBytes = files[slidePath];
    const { title, paragraphs } = slideBytes ? readSlide(strFromU8(slideBytes)) : { title: "", paragraphs: [] };

    const dir = slidePath.slice(0, slidePath.lastIndexOf("/") + 1);
    const relsBytes = files[`${dir}_rels/${slidePath.slice(dir.length)}.rels`];
    let notes = "";
    if (relsBytes && slideBytes) {
      const notesRel = readRels(strFromU8(relsBytes)).find((r) => /\/notesSlide$/.test(r.type));
      const notesPath = notesRel ? resolvePart(dir, notesRel.target) : undefined;
      const notesBytes = notesPath ? files[notesPath] : undefined;
      if (notesBytes) notes = readNotes(strFromU8(notesBytes));
    }
    slides.push({ index: slides.length + 1, title, paragraphs, notes });
  }
  return slides;
}
