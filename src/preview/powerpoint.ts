// PowerPoint slide export, the per-session slide cache and the text outline fallback, host side.
//
// Deliberately free of any `vscode` import: ./pptx.ts wires this to the
// extension host and the webview, and the tests load the bundled build directly.
import { ChildProcess, execFile, spawn } from "child_process";
import { createHash, randomBytes } from "crypto";
import * as fs from "fs";
import * as os from "os";
import * as path from "path";
import { strFromU8 } from "fflate";
import { unzipSync } from "../zipGuard";
import { entryData, readZipLayout, type ZipEntry } from "./zipLayout";

import { isProcessAlive } from "./sessionCache";
export { isProcessAlive, sessionDir, sweepSessions } from "./sessionCache";

export const EXPORT_TIMEOUT_MS = 120_000;
/** Thumbnail width: 60 decoded 1920 px slides cost about 500 MB in the webview, 60 at 320 px about 15 MB. */
export const THUMB_WIDTH = 320;
export const PER_SLIDE_MS = 2_000;
const KILL_SETTLE_MS = 5_000;
const CLEANUP_TIMEOUT_MS = 30_000;
const STDERR_LIMIT = 4_000;

// ---------------------------------------------------------------------------
// Script output: one JSON object per line.
// ---------------------------------------------------------------------------

export type ExportEvent =
  | { type: "info"; count: number; width: number; height: number }
  | { type: "slide"; index: number; file: string; hidden: boolean; notes: string }
  /** The small copy of slide `index` for the thumbnail strip. Sent right before its "slide" line. */
  | { type: "thumb"; index: number; file: string }
  | { type: "cancelled" }
  /** The script holds the machine-wide export lock: the wait for another window's export is over. */
  | { type: "locked" }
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
    case "thumb":
      if (isCount(obj.index) && typeof obj.file === "string" && /^thumb\d+\.png$/.test(obj.file)) {
        return { type: "thumb", index: obj.index, file: obj.file };
      }
      return undefined;
    case "cancelled":
      return { type: "cancelled" };
    case "locked":
      return { type: "locked" };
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

/** Cache key: changes when the file, its mtime, its size or the export width changes. */
export function exportCacheKey(uri: string, mtimeMs: number, size: number, width: number): string {
  return createHash("sha1").update(`${uri}\n${mtimeMs}\n${size}\n${width}`).digest("hex");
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

/** /proc/mounts escapes space, tab, newline and backslash as three octal digits. */
const unescapeMount = (s: string): string => s.replace(/\\([0-7]{3})/g, (_m, o: string) => String.fromCharCode(parseInt(o, 8)));

/**
 * Mount points of Windows drives inside WSL, drive C first. A drive mount is a 9p or
 * drvfs mount whose source is a drive (`C:\`) or whose options name one (`path=C:\`),
 * so a custom automount root (`/c`, `/win/c`) is found as well as `/mnt/c`.
 */
export function windowsMountCandidates(mounts: string): string[] {
  const found: { mountPoint: string; drive: string }[] = [];
  for (const line of mounts.split("\n")) {
    const fields = line.split(" ");
    if (fields.length < 3) continue;
    if (fields[2] !== "9p" && fields[2] !== "drvfs") continue;
    const source = unescapeMount(fields[0]);
    const options = unescapeMount(fields[3] ?? "");
    const drive = /^([A-Za-z]):\\?$/.exec(source)?.[1] ?? /(?:^|[,;])path=([A-Za-z]):/.exec(options)?.[1];
    if (!drive) continue;
    found.push({ mountPoint: unescapeMount(fields[1]), drive: drive.toLowerCase() });
  }
  found.sort((a, b) =>
    a.drive === b.drive ? a.mountPoint.localeCompare(b.mountPoint) : a.drive === "c" ? -1 : b.drive === "c" ? 1 : a.drive.localeCompare(b.drive),
  );
  return found.map((f) => f.mountPoint);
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
      const exe = `${mount.replace(/\/+$/, "")}/Windows/System32/WindowsPowerShell/v1.0/powershell.exe`;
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
/** Detected once per load of this module: again after an idle release gives the module back (see pptxHost.ts). */
export function currentHost(): Host {
  return (cachedHost ??= detectHost(realHostProbe()));
}

/** Tests only: replace the detected host (a fake PowerShell), or reset it with undefined. */
export function setHostForTesting(host: Host | undefined): void {
  cachedHost = host;
}

function execText(file: string, args: string[]): Promise<string> {
  return new Promise((resolve, reject) => {
    execFile(file, args, { windowsHide: true, timeout: 20_000 }, (err, stdout) => {
      if (err) reject(err);
      else resolve(String(stdout));
    });
  });
}

/**
 * PowerShell command that prints the Windows %TEMP% folder. Without the encoding line,
 * stdout uses the OEM code page and a non-ASCII user name comes back as "?".
 */
export const WINDOWS_TEMP_COMMAND = "[Console]::OutputEncoding = [Text.UTF8Encoding]::new($false); [IO.Path]::GetTempPath()";

/** The Windows %TEMP% directory, as a Windows path and as the WSL path to it. */
let winTempPromise: Promise<{ win: string; local: string }> | undefined;
function windowsTemp(powershell: string): Promise<{ win: string; local: string }> {
  winTempPromise ??= (async () => {
    const win = (await execText(powershell, ["-NoProfile", "-NonInteractive", "-Command", WINDOWS_TEMP_COMMAND]))
      .replace(/^\uFEFF/, "")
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
  /** Local path of the slide's thumbnail PNG, when the script reported one. */
  thumbPath?: string;
}

/** Time limits. Injectable so the tests can exercise the timeout and kill paths in seconds. */
export interface ExportTimeouts {
  /** Limit from spawn until the "info" line arrives. */
  totalMs: number;
  /** Added to the limit for every slide once the slide count is known. */
  perSlideMs: number;
  /** After a kill, settle even if the child never reports "close" (its pipes may stay open). */
  settleMs: number;
  /** Limit for the cleanup script that runs after a kill. */
  cleanupMs: number;
}

export const DEFAULT_TIMEOUTS: ExportTimeouts = {
  totalMs: EXPORT_TIMEOUT_MS,
  perSlideMs: PER_SLIDE_MS,
  settleMs: KILL_SETTLE_MS,
  cleanupMs: CLEANUP_TIMEOUT_MS,
};

export interface ExportOptions {
  bytes: Uint8Array;
  /** "pptx" or "pptm". */
  ext: string;
  width: number;
  /** Width of the thumbnail PNGs. */
  thumbWidth?: number;
  host: Host;
  /** Local path of the bundled export-slides.ps1. */
  scriptSource: string;
  timeouts?: Partial<ExportTimeouts>;
  onInfo?: (info: { count: number; width: number; height: number }) => void | Promise<void>;
  onSlide: (slide: SlideEvent) => void | Promise<void>;
  /** Called with the Windows-side work folder once it is known (remembered for the startup sweep). */
  onWorkDir?: (work: WorkDir) => void;
}

const OLE_MAGIC = [0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1];

/** An OLE container is an encrypted (or rights-protected) package; anything else must be a zip. */
function checkContainer(bytes: Uint8Array): ExportError | undefined {
  if (bytes.length >= OLE_MAGIC.length && OLE_MAGIC.every((b, i) => bytes[i] === b)) {
    return new ExportError("encrypted", "The presentation is encrypted or password protected.");
  }
  if (bytes.length < 4 || bytes[0] !== 0x50 || bytes[1] !== 0x4b) {
    return new ExportError("invalid-package", "This file isn't a valid PowerPoint package.");
  }
  return undefined;
}

/**
 * The relationship types of a hyperlink. PowerPoint follows one only when it is clicked
 * in a slide show, so a hyperlink to an outside file or web page is allowed.
 */
const HYPERLINK_TYPES = new Set([
  "http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink",
  "http://purl.oclc.org/ooxml/officeDocument/relationships/hyperlink",
]);

/**
 * A zip entry name as a part name: percent-decoded, forward slashes, without the one leading
 * slash a part name is written with, case folded. Undefined when it cannot be decoded, or
 * when a segment is empty, "." or "..": a reader that resolves those (or keeps them) could
 * take such a name for another part than this check does. A folder entry keeps its
 * trailing slash. The fold upper-cases and then lower-cases, so names equal under any
 * reader's case mapping ("\u017f" upper-cases to "S") fold to one.
 */
function partNameOf(entry: string): string | undefined {
  let name: string;
  try {
    name = decodeURIComponent(entry.replace(/\\/g, "/")).replace(/\\/g, "/");
  } catch {
    return undefined;
  }
  if (name.startsWith("/")) name = name.slice(1);
  const segments = (name.endsWith("/") ? name.slice(0, -1) : name).split("/");
  if (segments.some((s) => s === "" || s === "." || s === "..")) return undefined;
  return name.toUpperCase().toLowerCase();
}

/** A relationships part: "<folder>/_rels/<source>.rels", or "_rels/.rels" for the package. */
const isRelsPart = (name: string): boolean => /(^|\/)_rels\/[^/]*\.rels$/.test(name);
/** One piece of a part stored in several zip entries ("[0].piece" ... "[n].last.piece"). */
const isPiece = (name: string): boolean => /(^|\/)\[\d+\](\.last)?\.piece$/.test(name);

/**
 * The text of an XML part. UTF-8 or UTF-16, as the package format allows, told apart by a
 * byte order mark or the first bytes of "<"; undefined for bytes that are neither, or a
 * declaration that names another encoding.
 */
function xmlText(bytes: Uint8Array): string | undefined {
  let encoding = "utf-8";
  if (bytes[0] === 0xff && bytes[1] === 0xfe) encoding = "utf-16le";
  else if (bytes[0] === 0xfe && bytes[1] === 0xff) encoding = "utf-16be";
  else if (bytes[0] === 0x3c && bytes[1] === 0x00) encoding = "utf-16le";
  else if (bytes[0] === 0x00 && bytes[1] === 0x3c) encoding = "utf-16be";
  let text: string;
  try {
    // ignoreBOM false: the decoder drops the byte order mark it was chosen by.
    text = new TextDecoder(encoding, { fatal: true }).decode(bytes);
  } catch {
    return undefined;
  }
  const declared = /^\s*<\?xml\s[^>]*?\bencoding\s*=\s*["']([^"']*)["']/.exec(text)?.[1];
  if (declared !== undefined && !/^utf-?(8|16)$/i.test(declared.trim())) return undefined;
  return text;
}

interface PackageRelationship {
  /** The relationships part it is in. */
  part: string;
  id: string;
  type: string;
  target: string;
  /** False only for TargetMode left out or exactly "Internal", with a target inside the package. */
  external: boolean;
}

/**
 * The relationships of one relationships part, or undefined when the part cannot be read
 * the way PowerPoint would read it: not UTF-8 or UTF-16, a document type declaration
 * (which could define entities), a relationship with an attribute given twice, or XML
 * that stops before its root element closes (an entry whose stated size is smaller than
 * its data is cut there without an error).
 */
function readRelationships(part: string, bytes: Uint8Array): PackageRelationship[] | undefined {
  const xml = xmlText(bytes);
  if (xml === undefined || /<!DOCTYPE|<!ENTITY/i.test(xml)) return undefined;
  const out: PackageRelationship[] = [];
  let depth = 0;
  let roots = 0;
  let closed = false;
  let bad = false;
  const scan = scanXml(xml, {
    open(name, raw) {
      if (closed || bad) {
        bad = true;
        return;
      }
      if (depth === 0) {
        roots++;
        if (name !== "Relationships") bad = true;
      }
      depth++;
      if (name !== "Relationship") return;
      const attrs: Record<string, string> = {};
      for (const a of raw.matchAll(XML_ATTR)) {
        if (a[1] in attrs) bad = true;
        attrs[a[1]] = decodeEntities(a[2] ?? a[3] ?? "");
      }
      const target = attrs.Target ?? "";
      const mode = attrs.TargetMode;
      // Inside the package: a relative or "/"-rooted part name. Not "//host", "\\host",
      // "C:\..." or any "scheme:" (a drive letter reads as one too).
      const inside = !/^[\\/]{2}/.test(target.trim()) && !/^[a-z][a-z0-9+.-]*:/i.test(target.trim());
      // The id trimmed, as usesOtherThanClick trims the values it compares with it.
      out.push({ part, id: (attrs.Id ?? "").trim(), type: attrs.Type ?? "", target, external: !((mode === undefined || mode === "Internal") && inside) });
    },
    close() {
      depth--;
      if (depth < 0) bad = true;
      if (depth === 0) closed = true;
    },
    text() {},
  });
  return !bad && scan.complete && roots === 1 && closed ? out : undefined;
}

/**
 * Reads what checkPackage needs from the entries of a zip with one reading: every
 * relationships part and ppt/presentation.xml, and every part's entry by part name. Fails
 * (undefined) when the package cannot be read as PowerPoint reads it: two entries with the
 * same part name (PowerPoint and this reader might each take another), a name partNameOf
 * cannot read, a folder entry with data, a part stored in pieces, a part of an unknown
 * compression method, or relationships parts larger than
 * MAX_PART_BYTES each or MAX_TOTAL_BYTES together.
 */
function readPackageParts(
  bytes: Uint8Array,
  entries: ZipEntry[],
): { rels: Map<string, Uint8Array>; presentation?: Uint8Array; byName: Map<string, ZipEntry> } | undefined {
  const byName = new Map<string, ZipEntry>();
  const rels = new Map<string, Uint8Array>();
  let presentation: Uint8Array | undefined;
  let total = 0;
  try {
    for (const entry of entries) {
      const name = partNameOf(entry.name);
      if (name === undefined || isPiece(name)) return undefined;
      // A folder entry holds nothing; one with data could be a part to a reader that drops the slash.
      if (name.endsWith("/")) {
        if (entry.size !== 0) return undefined;
        continue;
      }
      if (byName.has(name)) return undefined;
      byName.set(name, entry);
      if (name === "ppt/presentation.xml") {
        // As before: too large to hold a password to modify worth finding.
        if (entry.size <= MAX_PART_BYTES) presentation = entryData(bytes, entry);
      } else if (isRelsPart(name)) {
        if (entry.size > MAX_PART_BYTES || total + entry.size > MAX_TOTAL_BYTES) return undefined;
        total += entry.size;
        rels.set(name, entryData(bytes, entry));
      }
    }
  } catch {
    return undefined;
  }
  return { rels, presentation, byName };
}

/**
 * Relationship types, by their last segment in lower case, of parts that run active content
 * which can load from an address in its own data: ActiveX controls and web add-ins.
 */
const ACTIVE_CONTENT_TYPES = new Set(["control", "activexcontrolbinary", "webextension", "webextensiontaskpanes"]);
/** The folders PowerPoint keeps those parts in (part names are folded to lower case). */
const ACTIVE_CONTENT_FOLDERS = ["ppt/activex/", "ppt/webextensions/"];
/** Relationship types, by their last segment in lower case, of parts that can hold an OLE object: slides, layouts, masters, notes. */
const SLIDE_TYPES = new Set(["slide", "slidelayout", "slidemaster", "notesslide", "notesmaster", "handoutmaster"]);
/** The folders PowerPoint keeps those parts in. */
const SLIDE_PART = /^ppt\/(slides|slidelayouts|slidemasters|notesslides|notesmasters|handoutmasters)\/[^/]+\.xml$/;
/** A linked OLE object's p:link element, under any prefix or none. */
const LINK_ELEMENT = /<(?:[a-z_][\w.-]*:)?link[\s/>]/i;
/** All the slide parts read for p:link, together. One part may be up to MAX_TOTAL_BYTES. */
const MAX_SCANNED_BYTES = 256 * 1024 * 1024;

const typeKind = (type: string): string => type.slice(type.lastIndexOf("/") + 1).toLowerCase();

/**
 * The part a relationship's internal `target` names, from the part `source` (undefined for the
 * package's own relationships), folded as partNameOf folds; undefined when it leaves the package.
 */
function resolveTarget(source: string | undefined, target: string): string | undefined {
  let t: string;
  try {
    t = decodeURIComponent(target.trim().split("#")[0]).replace(/\\/g, "/");
  } catch {
    return undefined;
  }
  const path = t.startsWith("/") ? [] : (source ?? "").split("/").slice(0, -1);
  for (const segment of t.split("/")) {
    if (segment === "" || segment === ".") continue;
    if (segment !== "..") path.push(segment);
    else if (path.pop() === undefined) return undefined;
  }
  return path.join("/").toUpperCase().toLowerCase();
}

/**
 * Whether one of the `names` parts has a p:link element: a linked OLE object, whose source
 * address is inside the embedded object rather than in a relationship. "unreadable" when a
 * part is too large to read, not UTF-8 or UTF-16, or has a document type declaration (an
 * entity could hold the element). The parts are read one at a time.
 */
function linksObjects(bytes: Uint8Array, byName: Map<string, ZipEntry>, names: Set<string>): boolean | "unreadable" {
  let total = 0;
  for (const name of names) {
    const entry = byName.get(name);
    if (!entry) continue;
    if (entry.size > MAX_TOTAL_BYTES || total + entry.size > MAX_SCANNED_BYTES) return "unreadable";
    total += entry.size;
    let text: string | undefined;
    try {
      text = xmlText(entryData(bytes, entry));
    } catch {
      return "unreadable";
    }
    if (text === undefined || /<!DOCTYPE|<!ENTITY/i.test(text)) return "unreadable";
    if (LINK_ELEMENT.test(text)) return true;
  }
  return false;
}

/** The elements that use a hyperlink as one: PowerPoint follows it on a click or a hover in a slide show. */
const CLICK_ELEMENTS = new Set(["hlinkClick", "hlinkHover", "hlinkMouseOver"]);

/** The part a relationships part belongs to ("ppt/slides/_rels/slide1.xml.rels" -> "ppt/slides/slide1.xml"); undefined for the package's own. */
function sourceOf(rels: string): string | undefined {
  const m = /^(.*?)_rels\/([^/]*)\.rels$/.exec(rels);
  return m && m[2] ? m[1] + m[2] : undefined;
}

/**
 * True when part `bytes` uses one of the relationship `ids` from anything but a click or
 * hover element (a picture's r:link, say), or cannot be read to the end: XML that is not
 * UTF-8 or UTF-16, has a document type declaration, or stops before its root closes.
 * A relationship is used through a prefixed attribute, so only those are looked at.
 */
function usesOtherThanClick(bytes: Uint8Array, ids: Set<string>): boolean {
  const xml = xmlText(bytes);
  if (xml === undefined || /<!DOCTYPE|<!ENTITY/i.test(xml)) return true;
  let used = false;
  let depth = 0;
  let roots = 0;
  let closed = false;
  const scan = scanXml(
    xml,
    {
      open(name, raw) {
        if (closed) used = true;
        if (depth === 0) roots++;
        depth++;
        if (used || CLICK_ELEMENTS.has(name)) return;
        for (const a of raw.matchAll(XML_ATTR)) {
          // Trimmed: r:link=" rId9" may still name rId9 to PowerPoint.
          if (a[1].includes(":") && !a[1].startsWith("xmlns:") && ids.has(decodeEntities(a[2] ?? a[3] ?? "").trim())) used = true;
        }
      },
      close() {
        depth--;
        if (depth < 0) used = true;
        if (depth === 0) closed = true;
      },
      text() {},
    },
    // Bounded by the part size, not by a token count a large real slide could pass.
    MAX_PART_BYTES,
  );
  return used || !scan.complete || roots !== 1 || !closed;
}

/**
 * Hyperlinks are allowed because PowerPoint follows one only on a click. That holds for a
 * hyperlink used as one. A part that uses an outside hyperlink's id for anything else might
 * have PowerPoint fetch it on open, so such a deck counts as linking to outside files, and
 * so does one whose parts with outside hyperlinks are too large to read. `bySource` maps
 * each part name to the ids of its outside hyperlinks; only those parts are read.
 */
function misusesHyperlinks(bytes: Uint8Array, byName: Map<string, ZipEntry>, bySource: Map<string, Set<string>>): boolean {
  let total = 0;
  for (const [source, ids] of bySource) {
    const entry = byName.get(source);
    if (!entry) continue;
    if (entry.size > MAX_PART_BYTES || total + entry.size > MAX_TOTAL_BYTES) return true;
    total += entry.size;
    let data: Uint8Array;
    try {
      data = entryData(bytes, entry);
    } catch {
      return true;
    }
    if (usesOtherThanClick(data, ids)) return true;
  }
  return false;
}

/**
 * What a .pptx or .pptm must look like before PowerPoint is asked to open it.
 *
 * - An OLE container is an encrypted (or rights-protected) package, and a deck with a
 *   password to modify may also prompt: PowerPoint would show a password dialog on the
 *   user's desktop and wait for it.
 * - A relationship to something outside the package (a picture, video, sound, linked
 *   object or any other part that is not a hyperlink) is fetched by PowerPoint while it
 *   renders the slides, from any web or network address the file names, which tells that
 *   server the file was opened and can send the user's Windows sign-in to it. Every
 *   relationships part is read, in any folder, and hyperlinks are the one external kind
 *   allowed, when they are used as hyperlinks (see misusesHyperlinks).
 * - Some outside addresses are not in a relationship: an ActiveX control or a web add-in
 *   can load from one in its own data, and a linked OLE object (p:link) keeps its source's
 *   address inside the embedded object. A deck with any part in ppt/activeX/ or
 *   ppt/webextensions/, any relationship that loads such a part, or a p:link element in a
 *   slide, layout, master or notes part (found by folder and by relationship) counts as
 *   linking to outside files too.
 * - A package this reader cannot read the way PowerPoint does is not checked, so it is
 *   not opened either. That includes a zip whose layout zip readers could read two ways
 *   (two directories, a zip after a zip, a local header that names another file): which
 *   one PowerPoint would read is not known (see zipLayout.ts).
 *
 * Such a file never reaches PowerPoint; the preview shows the slide text instead.
 */
export function checkPackage(bytes: Uint8Array): ExportError | undefined {
  const container = checkContainer(bytes);
  if (container) return container;
  const unchecked = (why: string) => new ExportError("invalid-package", `This file isn't a valid PowerPoint package: ${why}.`);
  const layout = readZipLayout(bytes);
  if ("problem" in layout) return unchecked(layout.problem);
  const parts = readPackageParts(bytes, layout.entries);
  if (!parts) return unchecked("its zip entries could not all be read");
  const linksOut = () => new ExportError("external-links", "The presentation links to outside files.");
  const hyperlinks = new Map<string, Set<string>>();
  const slides = new Set<string>();
  for (const [name, data] of parts.rels) {
    const rels = readRelationships(name, data);
    if (!rels) return unchecked(`the relationships part ${name} could not be read`);
    const source = sourceOf(name);
    for (const r of rels) {
      const kind = typeKind(r.type);
      if (ACTIVE_CONTENT_TYPES.has(kind)) return linksOut();
      if (!r.external) {
        const target = SLIDE_TYPES.has(kind) ? resolveTarget(source, r.target) : undefined;
        if (target !== undefined) slides.add(target);
        continue;
      }
      if (!HYPERLINK_TYPES.has(r.type)) return linksOut();
      if (source !== undefined) (hyperlinks.get(source) ?? hyperlinks.set(source, new Set()).get(source)!).add(r.id);
    }
  }
  for (const name of parts.byName.keys()) {
    if (ACTIVE_CONTENT_FOLDERS.some((folder) => name.startsWith(folder))) return linksOut();
    if (SLIDE_PART.test(name)) slides.add(name);
  }
  if (hyperlinks.size > 0 && misusesHyperlinks(bytes, parts.byName, hyperlinks)) return linksOut();
  const linked = linksObjects(bytes, parts.byName, slides);
  if (linked === "unreadable") return unchecked("a slide could not be read to check it for linked objects");
  if (linked) return linksOut();
  const pres = parts.presentation;
  if (pres && /<(?:[\w.-]+:)?modifyVerifier[\s/>]/.test(strFromU8(pres))) {
    return new ExportError("write-protected", "The presentation has a password to modify.");
  }
  return undefined;
}

/** Why the zip layout of `bytes` can be read more than one way, or undefined when it cannot (for tests). */
export function zipLayoutProblem(bytes: Uint8Array): string | undefined {
  const layout = readZipLayout(bytes);
  return "problem" in layout ? layout.problem : undefined;
}

/** The sentence the text outline shows for a deck that was not given to PowerPoint because of `err`, when it has its own. */
export function outlineNotice(err: unknown): string | undefined {
  if (err instanceof ExportError && err.code === "external-links") return "This presentation links to outside files, so it is shown as text only.";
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
      case "write-protected":
        return "The presentation has a password to modify, so PowerPoint can't preview it here";
      case "invalid-package":
        return "This file isn't a valid PowerPoint package";
      case "external-links":
        return "This presentation links to outside files";
      case "macro-guard":
        return "PowerPoint couldn't be set to keep macros off, so the deck wasn't opened";
      case "open-failed":
        return "PowerPoint couldn't open this file. It may be damaged";
      case "timeout":
        return "PowerPoint took too long to export this deck";
      case "busy":
        return "PowerPoint is busy exporting a deck for another window";
      case "unavailable":
        return err.message;
    }
  }
  return `PowerPoint couldn't export this deck (${err instanceof Error ? err.message : String(err)})`;
}

type AbortReason = "timeout";

/**
 * One export job. `run()` is queued through `runExclusive`, and `cancel()` may be
 * called at any time. Before the child exists it prevents the spawn; while the child
 * runs it writes a cancel flag that the script checks between slides. The script is
 * never killed for a cancel: a kill skips its `finally`, which closes the deck in
 * PowerPoint. Only the overall deadline kills, and then a cleanup script runs.
 */
export class DeckExport {
  private child?: ChildProcess;
  private cancelled = false;
  private killed = false;
  private outLocal = "";
  private readonly timeouts: ExportTimeouts;

  constructor(private readonly opts: ExportOptions) {
    this.timeouts = { ...DEFAULT_TIMEOUTS, ...opts.timeouts };
  }

  get isCancelled(): boolean {
    return this.cancelled;
  }

  /** True when the deadline killed PowerShell (and the cleanup script ran). */
  get wasKilled(): boolean {
    return this.killed;
  }

  cancel(): void {
    if (this.cancelled) return;
    this.cancelled = true;
    this.requestStop();
  }

  /**
   * Ask the script to stop at its next checkpoint. Before the out folder exists there is
   * nothing to write: run() checks `cancelled` right before it spawns.
   */
  private requestStop(): void {
    if (!this.outLocal) return;
    try {
      fs.writeFileSync(path.join(this.outLocal, "cancel.flag"), "");
    } catch {
      /* the overall deadline still ends it */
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
    try {
      this.opts.onWorkDir?.(work);
    } catch {
      /* only a hint for the next start */
    }
    this.throwIfCancelled();
    const scriptWin = await ensureScript(work, this.opts.scriptSource);
    this.throwIfCancelled();
    const id = randomBytes(6).toString("hex");
    // ASCII-only names on the Windows side: the user's path never reaches PowerShell.
    const deckName = `deck-${id}.${ext}`;
    const outName = `out-${id}`;
    const deckLocal = path.join(work.local, deckName);
    const outLocal = path.join(work.local, outName);
    const deckWin = path.win32.join(work.win, deckName);
    const outWin = path.win32.join(work.win, outName);

    const started = Date.now();
    try {
      await fs.promises.writeFile(deckLocal, bytes);
      await fs.promises.mkdir(outLocal, { recursive: true });
      // Who started this run: if this host dies, the next start can tell these files are leftovers.
      await fs.promises.writeFile(path.join(outLocal, OWNER_FILE), JSON.stringify(currentOwner(host.kind)));
      this.outLocal = outLocal;
      // No await between this check and the spawn inside spawnAndParse: a cancel
      // arriving earlier is honoured here, and one arriving later writes the flag.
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
        "-ThumbWidth",
        String(this.opts.thumbWidth ?? THUMB_WIDTH),
        // The wait for another window's export, inside the limit before the "locked" line.
        "-LockWaitMs",
        String(lockWaitMs(this.timeouts.totalMs)),
      ];
      const summary = await this.spawnAndParse(host.powershell, args, outLocal);
      return { ...summary, ms: Date.now() - started };
    } finally {
      this.outLocal = "";
      // A killed script never reached its own finally: close the deck and restore
      // PowerPoint's settings now, while the deck copy and the state file still exist.
      if (this.killed) await this.cleanup(host.powershell, scriptWin, deckWin, outWin);
      await fs.promises.rm(deckLocal, { force: true }).catch(() => undefined);
      await fs.promises.rm(outLocal, { recursive: true, force: true }).catch(() => undefined);
    }
  }

  /** Run the script in -Cleanup mode. Bounded; a stuck cleanup is left to the next export's orphan check. */
  private cleanup(powershell: string, scriptWin: string, deckWin: string, outWin: string): Promise<void> {
    const lockWait = String(Math.max(1_000, this.timeouts.cleanupMs - 10_000));
    const args = ["-NoProfile", "-NonInteractive", "-ExecutionPolicy", "Bypass", "-File", scriptWin, "-Cleanup", "-In", deckWin, "-Out", outWin, "-LockWaitMs", lockWait];
    return new Promise((resolve) => {
      try {
        execFile(powershell, args, { windowsHide: true, timeout: this.timeouts.cleanupMs }, () => resolve());
      } catch {
        resolve();
      }
    });
  }

  private spawnAndParse(exe: string, args: string[], outLocal: string): Promise<Omit<ExportSummary, "ms">> {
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
        this.child = undefined;
        conclude(code);
      };

      const conclude = (code: number | null | undefined) => {
        const tail = stderr.trim() ? ` ${stderr.trim().slice(-300)}` : "";
        if (callbackError) reject(callbackError);
        else if (this.cancelled) reject(new ExportError("cancelled", "Export cancelled."));
        else if (abortReason === "timeout") reject(new ExportError("timeout", "PowerPoint took too long to export this deck."));
        else if (failure) reject(failure);
        else if (code !== undefined && code !== 0) reject(new ExportError("exit", `PowerShell exited with code ${code}.${tail}`));
        else if (!info) reject(new ExportError("no-output", `PowerShell produced no slide data.${tail}`));
        else resolve({ count: info.count, width: info.width, height: info.height });
      };

      // The only kill. If the child does not report "close" soon after, the run settles
      // anyway and its pipes are dropped, so a stuck PowerShell can never hold the queue.
      const kill = (reason: AbortReason) => {
        if (settled) return;
        abortReason ??= reason;
        this.killed = true;
        child.kill();
        deadline ??= setTimeout(() => {
          child.stdout?.destroy();
          child.stderr?.destroy();
          settle(conclude, undefined);
        }, this.timeouts.settleMs);
      };

      const arm = (ms: number) => {
        clearTimeout(timer);
        timer = setTimeout(() => kill("timeout"), ms);
      };
      // Callbacks run one at a time, in order. Once the run has settled, queued ones are
      // dropped: their PNGs are about to be deleted.
      const after = (fn: () => void | Promise<void>) => {
        if (settled) return;
        chain = chain
          .then(() => (settled ? undefined : fn()))
          .catch((err) => {
            // A failed callback stops the script through the flag, never by a kill.
            callbackError ??= err;
            this.requestStop();
          });
      };
      arm(this.timeouts.totalMs);
      // Thumbnail paths by slide index, until the slide's own line arrives.
      const thumbs = new Map<number, string>();

      const parser = createLineParser((ev) => {
        switch (ev.type) {
          case "locked":
            // Waiting for another window's export is over: the open gets the full limit.
            arm(this.timeouts.totalMs);
            break;
          case "info": {
            const got = { count: ev.count, width: ev.width, height: ev.height };
            info = got;
            arm(this.timeouts.totalMs + this.timeouts.perSlideMs * ev.count);
            after(() => this.opts.onInfo?.(got));
            break;
          }
          case "thumb":
            thumbs.set(ev.index, path.join(outLocal, ev.file));
            break;
          case "slide": {
            const pngPath = path.join(outLocal, ev.file);
            const thumbPath = thumbs.get(ev.index);
            thumbs.delete(ev.index);
            after(() =>
              callbackError ? undefined : this.opts.onSlide({ index: ev.index, hidden: ev.hidden, notes: ev.notes, pngPath, thumbPath }),
            );
            break;
          }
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

/** The script's wait for the export lock: what is left of the pre-"locked" limit after start-up. */
export function lockWaitMs(totalMs: number): number {
  return Math.max(1_000, totalMs - 10_000);
}

/** Working folder on the Windows side (`local` for this process, `win` for PowerShell). */
export interface WorkDir {
  local: string;
  win: string;
}

async function workDir(host: Host): Promise<WorkDir> {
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
async function ensureScript(work: WorkDir, source: string): Promise<string> {
  const want = await fs.promises.readFile(source);
  const dest = path.join(work.local, "export-slides.ps1");
  let current: Buffer | undefined;
  try {
    current = await fs.promises.readFile(dest);
  } catch {
    /* not copied yet */
  }
  if (!current || !current.equals(want)) {
    // Through a temp name: another window may be starting the same script right now.
    const tmp = `${dest}.${randomBytes(4).toString("hex")}.tmp`;
    await fs.promises.writeFile(tmp, want);
    await fs.promises.rename(tmp, dest).catch(async () => {
      await fs.promises.rm(tmp, { force: true }).catch(() => undefined);
    });
  }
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
 * Invoke-Item -LiteralPath, not Start-Process -FilePath: -FilePath is a wildcard, so
 * "a [b].pptx" would open a sibling named "a b.pptx".
 */
export function buildStartCommand(windowsPath: string): string {
  const literal = `'${windowsPath.replace(/['\u2018\u2019\u201A\u201B]/g, "$&$&")}'`;
  return `Invoke-Item -LiteralPath ${literal}`;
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
// Leftovers of a dead extension host on the Windows side.
//
// On WSL, killing the extension host also ends powershell.exe at its next stdout write,
// so neither the script's finally nor this process's cleanup runs: the deck copy stays
// open in PowerPoint with DisplayAlerts and AutomationSecurity changed. Every out-<id>
// folder carries an owner file; at the next start, the folders whose owner is gone are
// handed to the script's -Sweep mode (which closes the deck and restores the settings
// from the run's state file) and then deleted.
// ---------------------------------------------------------------------------

export const OWNER_FILE = "owner.txt";

/** The extension host that started an export. Only owners of the same kind (and WSL distro) are judged. */
export interface ExportOwner {
  kind: string;
  /** WSL distro name. */
  distro?: string;
  /** Linux boot id: a different one means that host is gone (the distro restarted). */
  boot?: string;
  pid: number;
  /** Process start time (Linux clock ticks), so a reused pid isn't taken for the owner. */
  start?: string;
}

function readText(file: string): string | undefined {
  try {
    return fs.readFileSync(file, "utf8").trim();
  } catch {
    return undefined;
  }
}

/** Start time of a Linux process (field 22 of /proc/<pid>/stat), or undefined. */
export function processStart(pid: number | "self"): string | undefined {
  const stat = readText(`/proc/${pid}/stat`);
  if (!stat) return undefined;
  const fields = stat.slice(stat.lastIndexOf(")") + 2).split(" ");
  return fields[19];
}

export function currentOwner(kind: string): ExportOwner {
  if (kind !== "wsl") return { kind, pid: process.pid };
  return {
    kind,
    distro: process.env.WSL_DISTRO_NAME ?? "",
    boot: readText("/proc/sys/kernel/random/boot_id") ?? "",
    pid: process.pid,
    start: processStart("self"),
  };
}

export interface OwnerProbe {
  isAlive(pid: number): boolean;
  startOf(pid: number): string | undefined;
}

const realOwnerProbe: OwnerProbe = { isAlive: isProcessAlive, startOf: (pid) => processStart(pid) };

/** True only when `owner` is known to be gone. An owner this host can't judge (another kind or distro) is never dead. */
export function ownerIsDead(owner: ExportOwner, me: ExportOwner, probe: OwnerProbe = realOwnerProbe): boolean {
  if (!owner || typeof owner !== "object" || !Number.isSafeInteger(owner.pid) || owner.pid <= 0) return false;
  if (owner.kind !== me.kind) return false;
  if (me.kind === "wsl") {
    if (owner.distro !== me.distro) return false;
    if (owner.boot !== me.boot) return true;
  }
  if (owner.pid === me.pid && owner.start === me.start) return false;
  if (!probe.isAlive(owner.pid)) return true;
  const start = owner.start ? probe.startOf(owner.pid) : undefined;
  return start !== undefined && start !== owner.start;
}

const OUT_DIR_RE = /^out-([0-9a-f]{12})$/;
const SWEEP_TIMEOUT_MS = 30_000;

function stateEnded(outLocal: string): boolean | undefined {
  const text = readText(path.join(outLocal, "state.txt"));
  if (text === undefined) return undefined;
  return /^ended=1$/m.test(text);
}

export interface LeftoverSweepOptions {
  host: Host;
  work: WorkDir;
  /** Local path of the bundled export-slides.ps1. */
  scriptSource: string;
  me?: ExportOwner;
  probe?: OwnerProbe;
  timeoutMs?: number;
}

/**
 * Remove the deck copies and out folders of dead extension hosts from the Windows work
 * folder. PowerShell runs only when one of them may still have a deck open or settings
 * changed (a state file without ended=1); it never starts PowerPoint. Returns the ids removed.
 */
export async function sweepExportLeftovers(opts: LeftoverSweepOptions): Promise<string[]> {
  const { host, work } = opts;
  if (host.kind === "unavailable") return [];
  const me = opts.me ?? currentOwner(host.kind);
  let names: string[];
  try {
    names = await fs.promises.readdir(work.local);
  } catch {
    return [];
  }
  const dead: string[] = [];
  for (const name of names) {
    const m = OUT_DIR_RE.exec(name);
    if (!m) continue;
    let owner: ExportOwner;
    try {
      owner = JSON.parse(await fs.promises.readFile(path.join(work.local, name, OWNER_FILE), "utf8"));
    } catch {
      continue; // no owner file: left to the script's one-day rule
    }
    if (ownerIsDead(owner, me, opts.probe)) dead.push(m[1]);
  }
  if (!dead.length) return [];
  if (dead.some((id) => stateEnded(path.join(work.local, `out-${id}`)) === false)) {
    try {
      const scriptWin = await ensureScript(work, opts.scriptSource);
      const args = ["-NoProfile", "-NonInteractive", "-ExecutionPolicy", "Bypass", "-File", scriptWin, "-Sweep", "-Work", work.win, "-LockWaitMs", "20000"];
      await new Promise<void>((resolve) => {
        try {
          execFile(host.powershell, args, { windowsHide: true, timeout: opts.timeoutMs ?? SWEEP_TIMEOUT_MS }, () => resolve());
        } catch {
          resolve();
        }
      });
    } catch {
      /* the next export's own orphan check tries again */
    }
  }
  const removed: string[] = [];
  for (const id of dead) {
    const out = path.join(work.local, `out-${id}`);
    // Still unhandled (its PowerShell may still be finishing, or the sweep couldn't run): next time.
    if (stateEnded(out) === false) continue;
    for (const ext of ["pptx", "pptm"]) await fs.promises.rm(path.join(work.local, `deck-${id}.${ext}`), { force: true }).catch(() => undefined);
    await fs.promises.rm(out, { recursive: true, force: true }).catch(() => undefined);
    removed.push(id);
  }
  return removed;
}

// ---------------------------------------------------------------------------
// Slide cache for one extension host session.
//
// Layout under the session folder (see sessionCache.ts):
//   <key>.json   manifest: the export of one deck version, written last
//   j-<id>/      the PNGs of one export job; the name never changes
// Each job writes only into its own j-<id> folder. A job becomes the cache entry for
// its key when its manifest is renamed into place, so URLs already sent to a webview
// stay valid. A failed or cancelled job removes only its own folder. A re-render
// writes a new job folder and swaps the manifest; the older folder stays until the
// session ends, because another panel may still show it.
// ---------------------------------------------------------------------------

export const MANIFEST_VERSION = 3;
const KEY_RE = /^[0-9a-f]{40}$/;
const JOB_DIR_RE = /^j-[0-9a-f]{12}$/;
const SLIDE_FILE_RE = /^slide\d+\.png$/;
const THUMB_FILE_RE = /^thumb\d+\.png$/;

export interface ManifestSlide {
  index: number;
  file: string;
  thumb: string;
  hidden: boolean;
  notes: string;
}

export interface Manifest {
  version: number;
  dir: string;
  count: number;
  width: number;
  height: number;
  slides: ManifestSlide[];
  /** What `SlideCacheOptions.scan` found in the deck (moving media), kept so a cache hit needs no deck read. */
  media?: unknown;
}

/** A cached export is valid only if its manifest is complete and every slide and thumbnail PNG it lists exists. */
export function readManifest(root: string, key: string): Manifest | undefined {
  if (!KEY_RE.test(key)) return undefined;
  try {
    const m = JSON.parse(fs.readFileSync(path.join(root, `${key}.json`), "utf8")) as Manifest;
    if (m.version !== MANIFEST_VERSION || typeof m.dir !== "string" || !JOB_DIR_RE.test(m.dir)) return undefined;
    if (!Array.isArray(m.slides) || m.slides.length !== m.count) return undefined;
    const dir = path.join(root, m.dir);
    for (const s of m.slides) {
      if (typeof s.file !== "string" || !SLIDE_FILE_RE.test(s.file) || !fs.existsSync(path.join(dir, s.file))) return undefined;
      if (typeof s.thumb !== "string" || !THUMB_FILE_RE.test(s.thumb) || !fs.existsSync(path.join(dir, s.thumb))) return undefined;
    }
    return m;
  } catch {
    return undefined;
  }
}

/** Write the manifest last, through a temp file, so a partial export is never a cache hit. */
async function writeManifest(root: string, key: string, manifest: Manifest): Promise<void> {
  const target = path.join(root, `${key}.json`);
  const tmp = `${target}.${randomBytes(4).toString("hex")}.tmp`;
  await fs.promises.writeFile(tmp, JSON.stringify(manifest));
  await fs.promises.rename(tmp, target);
}

export interface DeckInfo {
  count: number;
  width: number;
  height: number;
}

export interface DeckSlide {
  index: number;
  /** Absolute path of the slide PNG in the session cache. */
  path: string;
  /** Absolute path of its thumbnail PNG. */
  thumb: string;
  hidden: boolean;
  notes: string;
}

/** Receives one deck's slides. A listener that joins a running job gets the slides so far first. */
export interface DeckListener {
  start(info: DeckInfo): void;
  slide(slide: DeckSlide): void;
  done(result: { fromCache: boolean; ms: number }): void;
  /** What `SlideCacheOptions.scan` found, right after `start`. Not called when there is no scan result. */
  media?(media: unknown): void;
  /** A non-fatal message: a Re-render failed, and the cached slides were sent again instead. */
  notice?(message: string): void;
  /** `outline` reads the slide text from the deck bytes (shared by every listener), or is undefined if the deck couldn't be read. */
  fail(err: unknown, outline: (() => Promise<OutlineSlide[]>) | undefined): void;
}

export interface DeckRequest {
  key: string;
  ext: string;
  /** Skip the cache (Re-render). Joins an export of the same key that is already running. */
  force: boolean;
  /** Reads the deck. Called only when an export is needed, never on a cache hit. */
  read: () => Promise<Uint8Array>;
}

export interface DeckSubscription {
  /** Stop listening. When the last listener of a running job leaves, the job is cancelled. */
  close(): void;
}

export interface SlideCacheOptions {
  /** This session's cache folder. */
  root: string;
  scriptSource: string;
  width: number;
  host: () => Host;
  timeouts?: Partial<ExportTimeouts>;
  /** Thumbnail width (default THUMB_WIDTH). */
  thumbWidth?: number;
  /**
   * Runs once on the deck bytes an export reads (moving media). The result is passed to
   * listeners and stored in the manifest, so a cache hit never reads the deck for it.
   * A throw or a rejection counts as no result.
   */
  scan?: (bytes: Uint8Array) => unknown;
  /** Called with the Windows-side work folder when an export resolves it. */
  onWorkDir?: (work: WorkDir) => void;
}

class CacheJob {
  readonly listeners = new Set<DeckListener>();
  info?: DeckInfo;
  media?: unknown;
  readonly slides: DeckSlide[] = [];
  cancelled = false;
  finished = false;
  export?: DeckExport;
  settled: Promise<void> = Promise.resolve();

  /** The job's own folder (j-<id>) under the session root. */
  constructor(readonly dir: string) {}

  cancel(): void {
    this.cancelled = true;
    this.export?.cancel();
  }
}

export class SlideCache {
  private readonly jobs = new Map<string, CacheJob>();
  private readonly running = new Set<CacheJob>();
  /** The job folder each listener shows, and how many listeners show each folder. */
  private readonly shown = new Map<DeckListener, string>();
  private readonly refs = new Map<string, number>();
  /** The folder of each key's manifest, as far as this cache has seen it. */
  private readonly current = new Map<string, string>();
  private notInstalled?: ExportError;
  private closed = false;

  constructor(private readonly opts: SlideCacheOptions) {}

  get root(): string {
    return this.opts.root;
  }

  /** Number of jobs not yet settled. */
  get pending(): number {
    return this.running.size;
  }

  /**
   * True while the cache holds something worth keeping its module loaded for: an export under way,
   * or a deck's exported slides (a manifest seen). An export that failed (PowerPoint not installed,
   * a deck it could not open) leaves neither.
   */
  get holding(): boolean {
    return this.running.size > 0 || this.current.size > 0;
  }

  open(req: DeckRequest, listener: DeckListener): DeckSubscription {
    const live = this.jobs.get(req.key);
    if (live && !live.cancelled && !live.finished) {
      // A second panel, or a Re-render while the deck is still exporting: share the job.
      live.listeners.add(listener);
      this.show(listener, live.dir);
      if (live.info) {
        listener.start(live.info);
        if (live.media !== undefined) listener.media?.(live.media);
      }
      for (const s of live.slides) listener.slide(s);
      return this.subscription(live, listener);
    }
    if (!req.force) {
      const cached = readManifest(this.opts.root, req.key);
      if (cached) {
        this.emitCached(req.key, cached, listener);
        return { close: () => this.unshow(listener) };
      }
    }
    if (this.closed) {
      listener.fail(new ExportError("cancelled", "The extension is shutting down."), undefined);
      return { close: () => undefined };
    }
    const job = new CacheJob(`j-${randomBytes(6).toString("hex")}`);
    job.listeners.add(listener);
    this.show(listener, job.dir);
    this.jobs.set(req.key, job);
    this.running.add(job);
    job.settled = this.runJob(job, req)
      .catch(() => undefined)
      .finally(() => {
        if (this.jobs.get(req.key) === job) this.jobs.delete(req.key);
        this.running.delete(job);
        job.export = undefined; // drops the deck bytes
      });
    return this.subscription(job, listener);
  }

  /**
   * Cancel every job (through the script's cancel flag, never a kill) and wait up to
   * `waitMs` for them to settle. Only then is the session folder deleted: a job still
   * running keeps it, and the next start's sweep removes it. Returns true if deleted.
   */
  async shutdown(waitMs: number): Promise<boolean> {
    this.closed = true;
    const pending = [...this.running];
    for (const job of pending) job.cancel();
    let timer: NodeJS.Timeout | undefined;
    const allSettled = Promise.all(pending.map((j) => j.settled)).then(() => true);
    const timedOut = new Promise<boolean>((resolve) => {
      timer = setTimeout(() => resolve(false), waitMs);
    });
    const settled = pending.length ? await Promise.race([allSettled, timedOut]) : true;
    clearTimeout(timer);
    if (!settled) return false;
    await fs.promises.rm(this.opts.root, { recursive: true, force: true }).catch(() => undefined);
    return true;
  }

  private subscription(job: CacheJob, listener: DeckListener): DeckSubscription {
    return {
      close: () => {
        job.listeners.delete(listener);
        if (job.listeners.size === 0 && !job.finished) job.cancel();
        this.unshow(listener);
      },
    };
  }

  // A Re-render writes a new job folder and swaps the manifest. The older folder is
  // deleted once no listener shows it and no manifest points to it, so URLs already
  // sent to a webview stay valid while that panel still shows them.

  private show(listener: DeckListener, dir: string): void {
    const prev = this.shown.get(listener);
    if (prev === dir) return;
    this.shown.set(listener, dir);
    this.refs.set(dir, (this.refs.get(dir) ?? 0) + 1);
    if (prev !== undefined) this.release(prev);
  }

  private unshow(listener: DeckListener): void {
    const prev = this.shown.get(listener);
    if (prev === undefined) return;
    this.shown.delete(listener);
    this.release(prev);
  }

  private release(dir: string): void {
    const n = (this.refs.get(dir) ?? 1) - 1;
    if (n > 0) {
      this.refs.set(dir, n);
      return;
    }
    this.refs.delete(dir);
    this.dropIfUnused(dir);
  }

  private dropIfUnused(dir: string): void {
    if (this.closed || this.refs.has(dir) || !JOB_DIR_RE.test(dir)) return;
    for (const d of this.current.values()) if (d === dir) return;
    for (const job of this.running) if (job.dir === dir && !job.finished) return;
    void fs.promises.rm(path.join(this.opts.root, dir), { recursive: true, force: true }).catch(() => undefined);
  }

  /** Record that `key`'s manifest now points to `dir`; the folder it pointed to before may go. */
  private setCurrent(key: string, dir: string): void {
    const old = this.current.get(key);
    this.current.set(key, dir);
    if (old !== undefined && old !== dir) this.dropIfUnused(old);
  }

  private emitCached(key: string, m: Manifest, listener: DeckListener): void {
    const dir = path.join(this.opts.root, m.dir);
    this.setCurrent(key, m.dir);
    this.show(listener, m.dir);
    listener.start({ count: m.count, width: m.width, height: m.height });
    if (m.media !== undefined) listener.media?.(m.media);
    for (const s of m.slides) {
      listener.slide({ index: s.index, path: path.join(dir, s.file), thumb: path.join(dir, s.thumb), hidden: s.hidden, notes: s.notes });
    }
    listener.done({ fromCache: true, ms: 0 });
  }

  private async runJob(job: CacheJob, req: DeckRequest): Promise<void> {
    const { root } = this.opts;
    let bytes: Uint8Array | undefined;
    let readFailed = false;
    const fail = (err: unknown) => {
      job.finished = true;
      // A failed Re-render keeps the slides already in the cache, with a notice.
      const cached = req.force ? readManifest(root, req.key) : undefined;
      if (cached) {
        const why = `Re-render failed: ${describeExportError(err)}.`;
        for (const l of [...job.listeners]) {
          this.emitCached(req.key, cached, l);
          l.notice?.(why);
        }
        return;
      }
      let memo: Promise<OutlineSlide[]> | undefined;
      // Read lazily: a job that failed before reading the deck reads it only if the outline is shown.
      const outline = readFailed
        ? undefined
        : () => (memo ??= (bytes ? Promise.resolve(bytes) : req.read()).then((b) => extractOutline(b)));
      for (const l of [...job.listeners]) l.fail(err, outline);
    };
    const cancelled = () => new ExportError("cancelled", "Export cancelled.");

    if (this.notInstalled) return fail(this.notInstalled);
    const dirName = job.dir;
    const dir = path.join(root, dirName);

    try {
      const outcome = await runExclusive(async (): Promise<ExportSummary | Manifest> => {
        if (job.cancelled) throw cancelled();
        // Checked again inside the queue: another job may have finished this key while this one waited.
        if (!req.force) {
          const cached = readManifest(root, req.key);
          if (cached) return cached;
        }
        if (this.notInstalled) throw this.notInstalled;
        // Read (and scan) only now: decks waiting in the queue are never held in memory.
        try {
          bytes = await req.read();
        } catch (err) {
          readFailed = true;
          throw err;
        }
        if (job.cancelled) throw cancelled();
        if (this.opts.scan) {
          try {
            job.media = await this.opts.scan(bytes);
          } catch {
            job.media = undefined;
          }
          if (job.cancelled) throw cancelled();
        }
        const exp = new DeckExport({
          bytes,
          ext: req.ext,
          width: this.opts.width,
          thumbWidth: this.opts.thumbWidth,
          host: this.opts.host(),
          scriptSource: this.opts.scriptSource,
          timeouts: this.opts.timeouts,
          onWorkDir: this.opts.onWorkDir,
          onInfo: async (info) => {
            if (job.cancelled) return;
            await fs.promises.mkdir(dir, { recursive: true });
            job.info = info;
            for (const l of [...job.listeners]) {
              l.start(info);
              if (job.media !== undefined) l.media?.(job.media);
            }
          },
          onSlide: async (s) => {
            if (job.cancelled) return;
            if (!s.thumbPath) throw new ExportError("incomplete", `PowerPoint didn't export a thumbnail for slide ${s.index}.`);
            const dest = path.join(dir, `slide${s.index}.png`);
            const thumb = path.join(dir, `thumb${s.index}.png`);
            // Copy, then delete the temp PNGs: copy+unlink also works across filesystems.
            await fs.promises.copyFile(s.pngPath, dest);
            await fs.promises.copyFile(s.thumbPath, thumb);
            await fs.promises.rm(s.pngPath, { force: true }).catch(() => undefined);
            await fs.promises.rm(s.thumbPath, { force: true }).catch(() => undefined);
            const slide: DeckSlide = { index: s.index, path: dest, thumb, hidden: s.hidden, notes: s.notes };
            job.slides.push(slide);
            for (const l of [...job.listeners]) l.slide(slide);
          },
        });
        job.export = exp;
        if (job.cancelled) exp.cancel();
        const summary = await exp.run();
        const info = job.info;
        if (!info || job.slides.length !== summary.count) {
          throw new ExportError("incomplete", "PowerPoint didn't export every slide.");
        }
        // Still inside the queue, so a job waiting for the same key sees this manifest.
        const slides = [...job.slides].sort((a, b) => a.index - b.index);
        const previous = manifestDir(root, req.key);
        await writeManifest(root, req.key, {
          version: MANIFEST_VERSION,
          dir: dirName,
          count: summary.count,
          width: summary.width,
          height: summary.height,
          slides: slides.map((s) => ({
            index: s.index,
            file: path.basename(s.path),
            thumb: path.basename(s.thumb),
            hidden: s.hidden,
            notes: s.notes,
          })),
          media: job.media,
        });
        if (previous !== undefined && !this.current.has(req.key)) this.current.set(req.key, previous);
        job.finished = true;
        this.setCurrent(req.key, dirName);
        return summary;
      });
      if ("dir" in outcome) {
        job.finished = true;
        for (const l of [...job.listeners]) this.emitCached(req.key, outcome, l);
        this.dropIfUnused(dirName);
        return;
      }
      job.finished = true;
      for (const l of [...job.listeners]) l.done({ fromCache: false, ms: outcome.ms });
    } catch (err) {
      if (err instanceof ExportError && err.code === "not-installed") this.notInstalled = err;
      // Only this job's own folder: nothing else ever points into it.
      await fs.promises.rm(dir, { recursive: true, force: true }).catch(() => undefined);
      if (job.cancelled) return;
      fail(err);
    }
  }
}

/** The job folder a key's manifest names, without validating the manifest. */
function manifestDir(root: string, key: string): string | undefined {
  try {
    const dir = JSON.parse(fs.readFileSync(path.join(root, `${key}.json`), "utf8"))?.dir;
    return typeof dir === "string" && JOB_DIR_RE.test(dir) ? dir : undefined;
  } catch {
    return undefined;
  }
}

// ---------------------------------------------------------------------------
// Outline fallback: slide text from the package, with no PowerPoint.
//
// A streaming scan, not a tree: memory stays at the depth of the XML, and every part
// is capped by size and by token count. The scan is linear in the input (no regex
// backtracking over unclosed constructs), and the host gets the thread back between parts.
// ---------------------------------------------------------------------------

export interface OutlineSlide {
  index: number;
  title: string;
  paragraphs: string[];
  notes: string;
}

const ENTITIES: Record<string, string> = { amp: "&", lt: "<", gt: ">", quot: '"', apos: "'" };

function decodeEntities(s: string): string {
  if (!s.includes("&")) return s;
  return s.replace(/&(#x[0-9a-fA-F]+|#\d+|[a-zA-Z]+);/g, (whole, body: string) => {
    if (body[0] === "#") {
      const cp = body[1] === "x" || body[1] === "X" ? parseInt(body.slice(2), 16) : parseInt(body.slice(1), 10);
      return Number.isFinite(cp) && cp > 0 && cp <= 0x10ffff ? String.fromCodePoint(cp) : whole;
    }
    return ENTITIES[body] ?? whole;
  });
}

const XML_ATTR = /([^\s=]+)\s*=\s*(?:"([^"]*)"|'([^']*)')/g;

export function parseAttrs(raw: string): Record<string, string> {
  const attrs: Record<string, string> = {};
  for (const a of raw.matchAll(XML_ATTR)) attrs[a[1]] = decodeEntities(a[2] ?? a[3] ?? "");
  return attrs;
}

const localName = (qname: string): string => {
  const colon = qname.lastIndexOf(":");
  return colon >= 0 ? qname.slice(colon + 1) : qname;
};

/** Maximum tags plus text runs read from one part. A real slide has a few thousand. */
export const MAX_XML_TOKENS = 200_000;

export interface XmlHandler {
  open(name: string, rawAttrs: string): void;
  close(name: string): void;
  /** `raw` is still entity-encoded unless `cdata`. */
  text(raw: string, cdata: boolean): void;
}

export interface XmlScanResult {
  /** Tags plus text runs read. */
  tokens: number;
  /** False when the scan stopped early: token limit or an unterminated construct. */
  complete: boolean;
}

/**
 * Forgiving, linear-time XML scan: no DTDs, no namespaces resolved, local names only.
 * Stops at the first unterminated construct or after `maxTokens` tokens.
 */
export function scanXml(xml: string, h: XmlHandler, maxTokens = MAX_XML_TOKENS): XmlScanResult {
  const n = xml.length;
  let i = 0;
  let tokens = 0;
  const stop = (complete: boolean): XmlScanResult => ({ tokens, complete });
  while (i < n) {
    if (++tokens > maxTokens) return stop(false);
    const lt = xml.indexOf("<", i);
    if (lt < 0) {
      h.text(xml.slice(i), false);
      return stop(true);
    }
    if (lt > i) h.text(xml.slice(i, lt), false);
    if (xml.startsWith("<!--", lt)) {
      const e = xml.indexOf("-->", lt + 4);
      if (e < 0) return stop(false);
      i = e + 3;
      continue;
    }
    if (xml.startsWith("<![CDATA[", lt)) {
      const e = xml.indexOf("]]>", lt + 9);
      if (e < 0) return stop(false);
      h.text(xml.slice(lt + 9, e), true);
      i = e + 3;
      continue;
    }
    if (xml.startsWith("<?", lt)) {
      const e = xml.indexOf("?>", lt + 2);
      if (e < 0) return stop(false);
      i = e + 2;
      continue;
    }
    if (xml.startsWith("<!", lt)) {
      const e = xml.indexOf(">", lt + 2);
      if (e < 0) return stop(false);
      i = e + 1;
      continue;
    }
    // A tag: the first '>' outside a quoted attribute value ends it.
    let j = lt + 1;
    let quote = 0;
    for (; j < n; j++) {
      const c = xml.charCodeAt(j);
      if (quote) {
        if (c === quote) quote = 0;
      } else if (c === 34 || c === 39) {
        quote = c;
      } else if (c === 62) {
        break;
      }
    }
    if (j >= n) return stop(false);
    const body = xml.slice(lt + 1, j);
    i = j + 1;
    if (body.charCodeAt(0) === 47) {
      h.close(localName(body.slice(1).trim()));
      continue;
    }
    const m = /^[^\s/>]+/.exec(body);
    if (!m) continue;
    const name = localName(m[0]);
    const selfClosing = body.endsWith("/");
    h.open(name, body.slice(m[0].length, selfClosing ? -1 : undefined));
    if (selfClosing) h.close(name);
  }
  return stop(true);
}

/** Text of one a:p: runs and fields in order, a:br as a line break, slide-number fields dropped. */
function tidyParagraph(raw: string): string {
  return raw
    .split("\n")
    .map((line) => line.trim())
    .join("\n")
    .trim();
}

interface ShapeText {
  /** Placeholder type: "title", "body", "sldNum", ...; "obj" for a typeless placeholder; undefined for plain shapes. */
  type?: string;
  paragraphs: string[];
}

/**
 * The text shapes of a slide or notes part, in shape-tree order: each p:sp and
 * p:graphicFrame directly in p:spTree or inside p:grpSp groups.
 */
function readShapes(xml: string): ShapeText[] {
  const shapes: ShapeText[] = [];
  const stack: string[] = [];
  let treeDepth = -1;
  let shape: ShapeText | undefined;
  let shapeDepth = -1;
  let paraSlots: (string | undefined)[] = [];
  const paraStack: { depth: number; slot: number; text: string }[] = [];
  const skipField = new Set<number>(); // depths of slide-number a:fld elements

  const inGroupsOnly = (from: number, to: number): boolean => {
    for (let k = from; k < to; k++) if (stack[k] !== "grpSp") return false;
    return true;
  };

  scanXml(xml, {
    open(name, rawAttrs) {
      const depth = stack.length;
      stack.push(name);
      if (treeDepth < 0) {
        if (name === "spTree") treeDepth = depth;
        return;
      }
      if (!shape) {
        if ((name === "sp" || name === "graphicFrame") && inGroupsOnly(treeDepth + 1, depth)) {
          shape = { paragraphs: [] };
          shapeDepth = depth;
          paraSlots = [];
        }
        return;
      }
      switch (name) {
        case "ph":
          if (shape.type === undefined) shape.type = parseAttrs(rawAttrs).type ?? "obj";
          break;
        case "p":
          paraStack.push({ depth, slot: paraSlots.length, text: "" });
          paraSlots.push(undefined);
          break;
        case "br": {
          const top = paraStack[paraStack.length - 1];
          if (top && top.depth === depth - 1) top.text += "\n";
          break;
        }
        case "fld":
          if (/^slidenum/i.test(parseAttrs(rawAttrs).type || "")) skipField.add(depth);
          break;
      }
    },
    close() {
      const depth = stack.length - 1;
      if (depth < 0) return;
      stack.pop();
      skipField.delete(depth);
      if (shape) {
        const top = paraStack[paraStack.length - 1];
        if (top && top.depth === depth) {
          paraStack.pop();
          paraSlots[top.slot] = tidyParagraph(top.text);
        }
        if (depth === shapeDepth) {
          shape.paragraphs = paraSlots.filter((p): p is string => !!p);
          shapes.push(shape);
          shape = undefined;
          shapeDepth = -1;
          paraStack.length = 0;
        }
      }
      if (depth === treeDepth) treeDepth = -1;
    },
    text(raw, cdata) {
      if (!shape) return;
      const d = stack.length - 1;
      if (d < 2 || stack[d] !== "t") return;
      const parent = stack[d - 1];
      if (parent !== "r" && parent !== "fld") return;
      if (parent === "fld" && skipField.has(d - 1)) return;
      const top = paraStack[paraStack.length - 1];
      if (!top || top.depth !== d - 2) return;
      top.text += cdata ? raw : decodeEntities(raw);
    },
  });
  return shapes;
}

const SKIPPED_PLACEHOLDERS = new Set(["sldNum", "dt", "ftr"]);

function readSlide(xml: string): { title: string; paragraphs: string[] } {
  let title = "";
  let titleFound = false;
  const paragraphs: string[] = [];
  for (const shape of readShapes(xml)) {
    if (shape.type && SKIPPED_PLACEHOLDERS.has(shape.type)) continue;
    if (!titleFound && (shape.type === "title" || shape.type === "ctrTitle")) {
      title = shape.paragraphs.join(" ");
      titleFound = true;
      continue;
    }
    // One by one: a shape can hold more paragraphs than a call takes arguments.
    for (const p of shape.paragraphs) paragraphs.push(p);
  }
  return { title, paragraphs };
}

function readNotes(xml: string): string {
  const parts: string[] = [];
  for (const shape of readShapes(xml)) if (shape.type === "body") for (const p of shape.paragraphs) parts.push(p);
  return parts.join("\n");
}

/** Attributes of every element with the given local name. */
export function elementsNamed(xml: string, wanted: string): Record<string, string>[] {
  const out: Record<string, string>[] = [];
  scanXml(xml, {
    open(name, rawAttrs) {
      if (name === wanted) out.push(parseAttrs(rawAttrs));
    },
    close() {},
    text() {},
  });
  return out;
}

interface Relationship {
  id: string;
  type: string;
  target: string;
}

function readRels(xml: string): Relationship[] {
  return elementsNamed(xml, "Relationship").map((r) => ({ id: r.Id ?? "", type: r.Type ?? "", target: r.Target ?? "" }));
}

/** Resolve a relationship target (relative or "/absolute") against the folder of its source part. */
export function resolvePart(baseDir: string, target: string): string {
  const raw = target.startsWith("/") ? target.slice(1) : `${baseDir}${target}`;
  const out: string[] = [];
  for (const seg of raw.split("/")) {
    if (!seg || seg === ".") continue;
    if (seg === "..") out.pop();
    else out.push(seg);
  }
  return out.join("/");
}

/** Per XML part; slide XML is rarely above a few hundred KiB. */
export const MAX_PART_BYTES = 2 * 1024 * 1024;
/** All XML parts together. */
export const MAX_TOTAL_BYTES = 32 * 1024 * 1024;

const keepPart = (name: string): boolean =>
  name === "ppt/presentation.xml" ||
  name === "ppt/_rels/presentation.xml.rels" ||
  name.startsWith("ppt/slides/") ||
  name.startsWith("ppt/notesSlides/");

const yieldToHost = (): Promise<void> => new Promise((resolve) => setImmediate(resolve));

/**
 * Slide text in presentation order, with notes. Reads only the XML parts it
 * needs: media and layouts are never inflated. Yields between slides, so a big
 * deck never holds the extension host for long.
 */
export async function extractOutline(bytes: Uint8Array): Promise<OutlineSlide[]> {
  // Only the container: the outline reads text on this side and opens nothing a part links to,
  // so it is the view for decks checkPackage keeps from PowerPoint.
  const bad = checkContainer(bytes);
  if (bad) throw new Error(bad.message);
  // fflate allocates each part from the size the archive header declares, so the
  // declared sizes are capped, per part and in total, before anything is inflated.
  let declaredTotal = 0;
  let files: Map<string, Uint8Array>;
  try {
    // A Map of the same arrays: a part name taken from a relationship ("constructor") then
    // finds only an entry of that name, never an Object.prototype member.
    files = new Map(Object.entries(unzipSync(bytes, {
      filter: (f) => {
        if (!keepPart(f.name)) return false;
        if (f.originalSize > MAX_PART_BYTES || declaredTotal + f.originalSize > MAX_TOTAL_BYTES) return false;
        declaredTotal += f.originalSize;
        return true;
      },
    })));
  } catch {
    throw new Error("This file isn't a readable PowerPoint package.");
  }
  const take = (name: string): string | undefined => {
    const part = files.get(name);
    if (!part) return undefined;
    files.delete(name); // each part is read once; let it go as soon as it is decoded
    return strFromU8(part);
  };
  const presXml = take("ppt/presentation.xml");
  if (presXml === undefined) throw new Error("This file is not a PowerPoint presentation.");
  const presRelsXml = take("ppt/_rels/presentation.xml.rels");
  const presRels = new Map(presRelsXml ? readRels(presRelsXml).map((r) => [r.id, r]) : []);
  const sldIds = elementsNamed(presXml, "sldId");

  const slides: OutlineSlide[] = [];
  for (const sldId of sldIds) {
    // The relationship id is the attribute ending in ":id" (r:id); the bare "id" is the slide number.
    const ridKey = Object.keys(sldId).find((k) => k.endsWith(":id"));
    const rel = ridKey ? presRels.get(sldId[ridKey]) : undefined;
    if (!rel) continue;
    await yieldToHost();
    const slidePath = resolvePart("ppt/", rel.target);
    // A part skipped by the size cap keeps its place, so later slide numbers still match the deck.
    const slideXml = take(slidePath);
    const { title, paragraphs } = slideXml !== undefined ? readSlide(slideXml) : { title: "", paragraphs: [] };

    const dir = slidePath.slice(0, slidePath.lastIndexOf("/") + 1);
    const relsXml = take(`${dir}_rels/${slidePath.slice(dir.length)}.rels`);
    let notes = "";
    if (relsXml !== undefined && slideXml !== undefined) {
      const notesRel = readRels(relsXml).find((r) => /\/notesSlide$/.test(r.type));
      const notesXml = notesRel ? take(resolvePart(dir, notesRel.target)) : undefined;
      if (notesXml !== undefined) notes = readNotes(notesXml);
    }
    slides.push({ index: slides.length + 1, title, paragraphs, notes });
  }
  return slides;
}
