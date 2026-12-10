// Archive readers for the archive preview. Zip-based formats and tar are read
// in-process; .7z and .rar go through 7-Zip or bsdtar if one is installed.
import { execFile } from "child_process";
import { gunzipSync } from "zlib";
import { unzipSync, ZIP_BUDGET, ZipBudget } from "../zipGuard";
import { shownPath } from "../shown";

export interface ArchiveEntry {
  path: string;
  size: number;
  packed?: number;
  mtime?: number;
  dir: boolean;
  /** Set for links and device files, which cannot be previewed or extracted. */
  special?: string;
}

/** Called once per entry by `readMany`; returning false stops the reading. */
export type EachEntry = (path: string, data: Uint8Array) => boolean | void | Promise<boolean | void>;

export interface Archive {
  format: string;
  /** All entries in archive order. Listed once and cached: do not modify the array. */
  list(): Promise<ArchiveEntry[]>;
  /**
   * The entry with exactly this path, the first copy if the name repeats. The zip
   * and tar readers read that same copy, so its declared size bounds what they return.
   */
  entry(path: string): Promise<ArchiveEntry | undefined>;
  /**
   * `limit`: the most the read may hold, for a reader that copies the entry out (7-Zip,
   * bsdtar), below its own per-entry limit; past it the read fails (isTooLarge).
   */
  read(path: string, limit?: number): Promise<Uint8Array>;
  /**
   * Read many entries in as few passes over the archive as possible. `each` runs
   * for every requested file entry that exists, in archive order, except those
   * too large to read here, which go to `tooLarge` instead (see ZipArchive).
   */
  readMany(paths: Iterable<string>, each: EachEntry, tooLarge?: (path: string) => void): Promise<void>;
  /** Set once list() has ended early: what the listing leaves out, for the line above it. */
  note?: string;
}

/** A zip is inflated in passes of at most this much declared (uncompressed) size. */
export const READ_BATCH_BYTES = 64 * 1024 * 1024;

/**
 * Largest tar a .tar.gz may unpack to: the 512 MB the preview reads from any file. The whole
 * tar is held in memory, and 1 MB of gzip can unpack to 1 GB.
 */
export const MAX_TAR_BYTES = 512 * 1024 * 1024;

/** Caches the listing and a path index; subclasses only say how to list and read. */
abstract class BaseArchive implements Archive {
  abstract readonly format: string;
  private listing?: Promise<ArchiveEntry[]>;
  private index?: Map<string, ArchiveEntry>;

  protected abstract listEntries(): Promise<ArchiveEntry[]>;
  abstract read(path: string, limit?: number): Promise<Uint8Array>;

  list(): Promise<ArchiveEntry[]> {
    if (!this.listing) {
      const listing = this.listEntries();
      this.listing = listing;
      // A failed listing (a tool timing out, say) is not remembered.
      listing.catch(() => {
        if (this.listing === listing) this.listing = undefined;
      });
    }
    return this.listing;
  }

  async entry(path: string): Promise<ArchiveEntry | undefined> {
    if (!this.index) {
      const index = new Map<string, ArchiveEntry>();
      for (const e of await this.list()) if (!index.has(e.path)) index.set(e.path, e);
      this.index = index;
    }
    return this.index.get(path);
  }

  /**
   * The most one entry's read may hold, for readers that copy each entry out (7-Zip, bsdtar):
   * a larger one goes to `tooLarge` and is not read. Undefined for tar, whose reads are views
   * of the archive already held.
   */
  protected readonly memberLimit: number | undefined = undefined;

  /** The listed sizes of the entries past memberLimit. */
  protected async overLimit(): Promise<Set<string>> {
    const over = new Set<string>();
    if (this.memberLimit === undefined) return over;
    for (const e of await this.list()) if (e.size > this.memberLimit) over.add(e.path);
    return over;
  }

  /** One read per entry. Fine for tar (reads are slices); the zip and 7-Zip readers override it. */
  async readMany(paths: Iterable<string>, each: EachEntry, tooLarge?: (path: string) => void): Promise<void> {
    const over = await this.overLimit();
    for (const path of await this.wanted(paths)) {
      if (over.has(path)) {
        tooLarge?.(path);
        continue;
      }
      const data = await this.readOrSkip(path, tooLarge);
      if (data && (await each(path, data)) === false) return;
    }
  }

  /** An entry read for readMany (Extract): as read(), held to memberLimit where one is set. */
  protected readOne(path: string): Promise<Uint8Array> {
    return this.read(path);
  }

  /**
   * readOne, or undefined for an entry found larger than memberLimit as it is read (its listed
   * size was wrong): it goes to `tooLarge`, as one listed larger does, and the rest are read.
   */
  protected async readOrSkip(path: string, tooLarge?: (path: string) => void): Promise<Uint8Array | undefined> {
    try {
      return await this.readOne(path);
    } catch (err) {
      if ((err as { code?: unknown })?.code !== OUTPUT_TOO_LARGE) throw err;
      tooLarge?.(path);
      return undefined;
    }
  }

  /** The requested paths that are readable files, once each, in archive order. */
  protected async wanted(paths: Iterable<string>): Promise<string[]> {
    const want = new Set(paths);
    const out: string[] = [];
    for (const e of await this.list()) {
      if (!e.dir && !e.special && want.delete(e.path)) out.push(e.path);
    }
    return out;
  }
}

/**
 * The entry `name` from what unzipSync returned. fflate stores the entries on a
 * plain object, so only its own properties are entries, except that an entry
 * named "__proto__" was stored as the object's prototype.
 */
function unzipped(files: Record<string, Uint8Array>, name: string): Uint8Array | undefined {
  if (name === "__proto__") {
    const proto: unknown = Object.getPrototypeOf(files);
    return proto instanceof Uint8Array ? proto : undefined;
  }
  return Object.prototype.hasOwnProperty.call(files, name) ? files[name] : undefined;
}

class ZipArchive extends BaseArchive {
  format = "zip";
  constructor(
    private bytes: Uint8Array,
    private budget: ZipBudget,
  ) {
    super();
  }

  protected async listEntries(): Promise<ArchiveEntry[]> {
    const entries: ArchiveEntry[] = [];
    // The filter sees every entry's metadata; returning false skips inflating it.
    unzipSync(this.bytes, {
      filter: (f) => {
        // Some Windows tools write folder entries with a backslash at the end.
        entries.push({ path: f.name, size: f.originalSize, packed: f.size, dir: /[/\\]$/.test(f.name) });
        return false;
      },
    });
    return entries;
  }

  async read(path: string): Promise<Uint8Array> {
    // A name can repeat. Only its first copy is inflated, the one entry() describes.
    let found = false;
    const data = unzipped(unzipSync(this.bytes, { filter: (f) => !found && f.name === path && (found = true) }, this.budget), path);
    if (!data) throw new Error(`${shownPath(path)} is not in the archive.`);
    return data;
  }

  /**
   * Each unzipSync call walks the whole central directory, so reading entries one
   * by one costs O(n) each. Here one pass inflates a whole batch of entries, and a
   * batch holds at most READ_BATCH_BYTES of declared size, which bounds memory.
   * A stored entry is copied at its packed size, so a batch counts the larger of the two.
   * As in read(), only the first copy of a repeated name is inflated.
   * An entry named "__proto__" is read in a pass of its own: fflate makes it the
   * result's prototype, a Uint8Array, and later names in the same pass would land
   * on that array ("length" throws, "100" past its end is dropped).
   *
   * An entry whose size (the larger of the two) is over the budget's per-entry limit
   * is not read: it goes to `tooLarge`, and the rest are still read. A batch holds at
   * most the budget's total too, so the total limit applies to each batch, not to the
   * archive: an archive of any total size is read in full, a batch at a time.
   */
  async readMany(paths: Iterable<string>, each: EachEntry, tooLarge?: (path: string) => void): Promise<void> {
    const sizes = new Map<string, number>();
    for (const e of await this.list()) if (!sizes.has(e.path)) sizes.set(e.path, Math.max(e.size, e.packed ?? 0));
    const wanted: string[] = [];
    for (const path of await this.wanted(paths)) {
      if ((sizes.get(path) ?? 0) > this.budget.entryBytes) tooLarge?.(path);
      else wanted.push(path);
    }
    const most = Math.min(READ_BATCH_BYTES, this.budget.totalBytes);
    let i = 0;
    while (i < wanted.length) {
      const batch = new Set<string>();
      let size = 0;
      while (
        i < wanted.length &&
        (batch.size === 0 || (wanted[i] !== "__proto__" && size + (sizes.get(wanted[i]) ?? 0) <= most))
      ) {
        size += sizes.get(wanted[i]) ?? 0;
        batch.add(wanted[i++]);
        if (wanted[i - 1] === "__proto__") break;
      }
      const pending = new Set(batch);
      const files = unzipSync(this.bytes, { filter: (f) => pending.delete(f.name) }, this.budget);
      for (const name of batch) {
        const data = unzipped(files, name);
        delete files[name];
        if (data && (await each(name, data)) === false) return;
      }
    }
  }
}

function cString(bytes: Uint8Array, off: number, len: number): string {
  let end = off;
  while (end < off + len && bytes[end] !== 0) end++;
  return new TextDecoder("utf-8").decode(bytes.subarray(off, end));
}

/**
 * Tar numeric field: octal digits, or base-256 when the high bit is set (GNU), 0 when empty.
 * NaN for anything else: a sign or another character, a negative base-256 number, or a
 * value past 2^53, which a number here cannot hold exactly.
 */
function tarNumber(bytes: Uint8Array, off: number, len: number): number {
  if (bytes[off] & 0x80) {
    // 0x80 starts a positive number; 0xff a negative one, and any other leading byte one past 2^88.
    if (bytes[off] !== 0x80) return NaN;
    let v = 0;
    for (let i = off + 1; i < off + len; i++) v = v * 256 + bytes[i];
    return Number.isSafeInteger(v) ? v : NaN;
  }
  const s = cString(bytes, off, len).trim();
  if (!s) return 0;
  return /^[0-7]+$/.test(s) ? parseInt(s, 8) : NaN;
}

/** A PAX size: decimal digits only, as the format writes it; NaN for anything else. */
function paxNumber(s: string): number {
  const v = /^[0-9]+$/.test(s) ? Number(s) : NaN;
  return Number.isSafeInteger(v) ? v : NaN;
}

/**
 * The longest name a GNU long-name record or a PAX path gives that is read, in bytes; the rest is
 * not. Far past any path a file system holds, and a 512 MB record no longer becomes a 512 MB name.
 */
const MAX_TAR_NAME_BYTES = 64 * 1024;
/**
 * The most characters of names a tar listing keeps, all entries together: 32 MB of ASCII. Each
 * name may be 64 KB (MAX_TAR_NAME_BYTES), so 1 MB of gzip held thousands of them, and the listing
 * held them all, then sent them to the webview. The entries past it are not listed (see note).
 */
export const MAX_TAR_LISTED_NAME_CHARS = 32 * 1024 * 1024;

/** The PAX keys the listing uses: the others (times, owners, attributes) are skipped unread. */
const PAX_KEYS = ["path", "size"].map((k) => new TextEncoder().encode(k + "="));

/**
 * The path and size records of a PAX extended header: "<len> key=value\n", where <len> counts
 * bytes, not characters. Parsed on the raw bytes so that non-ASCII values keep their bounds. A
 * path is read up to MAX_TAR_NAME_BYTES.
 */
export function parsePax(bytes: Uint8Array): { path?: string; size?: string } {
  const utf8 = new TextDecoder("utf-8");
  const out: { path?: string; size?: string } = {};
  let pos = 0;
  while (pos < bytes.length) {
    let space = pos;
    let len = 0;
    while (space < bytes.length && bytes[space] >= 0x30 && bytes[space] <= 0x39) len = len * 10 + bytes[space++] - 0x30;
    // A record holds at least its length, the space and the newline.
    if (space === pos || bytes[space] !== 0x20 || len < space - pos + 2 || pos + len > bytes.length) break;
    const record = bytes.subarray(space + 1, pos + len - 1);
    const k = PAX_KEYS.findIndex((key) => record.length >= key.length && key.every((b, i) => record[i] === b));
    if (k === 0) out.path = utf8.decode(record.subarray(PAX_KEYS[0].length, PAX_KEYS[0].length + MAX_TAR_NAME_BYTES));
    else if (k === 1) out.size = utf8.decode(record.subarray(PAX_KEYS[1].length));
    pos += len;
  }
  return out;
}

class TarArchive extends BaseArchive {
  private records?: { entry: ArchiveEntry; offset: number }[];
  private offsets?: Map<string, { entry: ArchiveEntry; offset: number }>;
  note?: string;
  constructor(
    private bytes: Uint8Array,
    readonly format: string,
  ) {
    super();
  }

  private scan() {
    if (this.records) return this.records;
    const b = this.bytes;
    const records: { entry: ArchiveEntry; offset: number }[] = [];
    let off = 0;
    let longName: string | undefined;
    let pax: { path?: string; size?: string } = {};
    let nameChars = 0;
    while (off + 512 <= b.length) {
      // Two zero blocks end the archive.
      if (b[off] === 0) {
        let allZero = true;
        for (let i = off; i < off + 512; i++) {
          if (b[i] !== 0) {
            allZero = false;
            break;
          }
        }
        if (allZero) break;
      }
      const size = tarNumber(b, off + 124, 12);
      const type = String.fromCharCode(b[off + 156] || 0x30);
      const dataStart = off + 512;
      const next = dataStart + Math.ceil(size / 512) * 512;
      // A damaged header ends the listing, with the entries before it, as the end of the file does:
      // a size tar does not write (next is NaN), a next header that is not past this one, or data
      // that leaves the file. Without this a negative size read the same header for ever.
      if (!(next > off) || dataStart + size > b.length) break;
      if (type === "L") {
        // GNU long name for the next entry
        longName = cString(b, dataStart, Math.min(size, MAX_TAR_NAME_BYTES));
        off = next;
        continue;
      }
      if (type === "x") {
        // In place: several headers in a row each set what they hold, and a later one wins.
        const found = parsePax(b.subarray(dataStart, dataStart + size));
        if (found.path !== undefined) pax.path = found.path;
        if (found.size !== undefined) pax.size = found.size;
        off = next;
        continue;
      }
      // "g": PAX global header; "K": GNU long link target. Neither is an entry.
      if (type === "g" || type === "K") {
        off = next;
        continue;
      }
      let name = cString(b, off, 100);
      if (cString(b, off + 257, 6).startsWith("ustar")) {
        const prefix = cString(b, off + 345, 155);
        if (prefix) name = `${prefix}/${name}`;
      }
      if (longName !== undefined) name = longName;
      if (pax.path) name = pax.path;
      const mtime = (tarNumber(b, off + 136, 12) || 0) * 1000;
      const paxSize = pax.size ? paxNumber(pax.size) : size;
      if (Number.isNaN(paxSize)) break;
      const entry: ArchiveEntry = {
        path: name,
        size: paxSize,
        mtime,
        dir: type === "5" || name.endsWith("/"),
      };
      if (type === "1" || type === "2") entry.special = type === "2" ? "symbolic link" : "hard link";
      else if (type !== "0" && type !== "\0" && type !== "5" && type !== "7") entry.special = "special file";
      if (name) {
        nameChars += name.length;
        if (nameChars > MAX_TAR_LISTED_NAME_CHARS) {
          this.note = `The entries after the first ${records.length.toLocaleString("en-US")} are not listed: their names together pass ${MAX_TAR_LISTED_NAME_CHARS / 1024 / 1024} MB.`;
          break;
        }
        records.push({ entry, offset: dataStart });
      }
      longName = undefined;
      pax = {};
      off = next;
    }
    this.records = records;
    return records;
  }

  protected async listEntries(): Promise<ArchiveEntry[]> {
    return this.scan().map((r) => r.entry);
  }

  async read(path: string): Promise<Uint8Array> {
    if (!this.offsets) {
      this.offsets = new Map();
      for (const r of this.scan()) if (!this.offsets.has(r.entry.path)) this.offsets.set(r.entry.path, r);
    }
    const r = this.offsets.get(path);
    if (!r || r.entry.dir || r.entry.special) throw new Error(`${shownPath(path)} cannot be read from the archive.`);
    return this.bytes.subarray(r.offset, r.offset + r.entry.size);
  }
}

/** The least a 7-Zip batch may write (stdout and stderr each), so its banner fits. */
const BATCH_CAP_FLOOR = 1024 * 1024;

/** The code of execFile's error for a process that wrote more than its maxBuffer. */
const OUTPUT_TOO_LARGE = "ERR_CHILD_PROCESS_STDIO_MAXBUFFER";
/** True for a read that failed as the entry gives more than the read may hold. */
export const isTooLarge = (err: unknown): boolean => (err as { code?: unknown })?.code === OUTPUT_TOO_LARGE;

/**
 * The most a 7-Zip or bsdtar listing may write. 7-Zip's list took 171 bytes an entry for names
 * of about 16 characters, so this holds about 750,000 such entries; a longer listing is refused,
 * not held (it was up to 1 GB).
 */
const LIST_MAX_BYTES = 128 * 1024 * 1024;

/** Run a tool and collect stdout, at most `maxBuffer` bytes; the error message is the last stderr line. */
function run(cmd: string, args: string[], maxBuffer: number): Promise<Buffer> {
  return new Promise((resolve, reject) => {
    execFile(cmd, args, { encoding: "buffer", maxBuffer, timeout: 120_000, windowsHide: true }, (err, stdout, stderr) => {
      if (err) {
        const msg = stderr && stderr.length ? stderr.toString("utf8").trim().split("\n").pop() : err.message;
        reject(Object.assign(new Error(msg || err.message), { code: (err as any).code }));
      } else {
        resolve(stdout);
      }
    }).stdin?.end();
  });
}

/** True if the command exists (it may still exit non-zero). */
async function available(cmd: string, args: string[]): Promise<boolean> {
  try {
    await run(cmd, args, 1 << 20);
    return true;
  } catch (err: any) {
    return err.code !== "ENOENT";
  }
}

/** A listing by 7-Zip or bsdtar, refused past LIST_MAX_BYTES. */
async function listing(cmd: string, args: string[]): Promise<string> {
  try {
    return (await run(cmd, args, LIST_MAX_BYTES)).toString("utf8");
  } catch (err) {
    if ((err as { code?: unknown })?.code !== OUTPUT_TOO_LARGE) throw err;
    throw new Error(`This archive's list of entries is longer than ${LIST_MAX_BYTES / 1024 / 1024} MB, too long to show here.`);
  }
}

/**
 * One entry copied out by 7-Zip or bsdtar, at most `limit` bytes (the per-entry limit, 512 MB):
 * past it the tool is stopped and the read fails, keeping the code readOrSkip looks for.
 */
async function member(path: string, cmd: string, args: string[], limit: number): Promise<Buffer> {
  try {
    return await run(cmd, args, limit);
  } catch (err) {
    if ((err as { code?: unknown })?.code !== OUTPUT_TOO_LARGE) throw err;
    throw Object.assign(new Error(`${shownPath(path)} unpacks to more than ${limit / 1024 / 1024} MB, too large to read here.`), { code: OUTPUT_TOO_LARGE });
  }
}

/** Parse `7z l -slt` output. */
function parse7zList(text: string): ArchiveEntry[] {
  const start = text.indexOf("\n----------");
  const body = start >= 0 ? text.slice(start + 11) : text;
  const entries: ArchiveEntry[] = [];
  for (const block of body.split(/\r?\n\r?\n/)) {
    const f: Record<string, string> = {};
    for (const line of block.split(/\r?\n/)) {
      const i = line.indexOf(" = ");
      if (i > 0) f[line.slice(0, i).trim()] = line.slice(i + 3);
    }
    if (!f.Path) continue;
    const dir = f.Folder === "+" || /D/.test(f.Attributes || "");
    const mtime = f.Modified ? Date.parse(f.Modified.replace(" ", "T")) : undefined;
    entries.push({
      path: f.Path.replace(/\\/g, "/"),
      size: Number(f.Size || 0),
      packed: f["Packed Size"] ? Number(f["Packed Size"]) : undefined,
      mtime: Number.isFinite(mtime) ? mtime : undefined,
      dir,
    });
  }
  return entries;
}

/** Parse `bsdtar -tvf` output. */
function parseBsdtarList(text: string): ArchiveEntry[] {
  const entries: ArchiveEntry[] = [];
  for (const line of text.split(/\r?\n/)) {
    const m = line.match(/^(\S+)\s+\d+\s+\S+\s+\S+\s+(\d+)\s+(\w{3}\s+\d+\s+[\d:]+)\s+(.*)$/);
    if (!m) continue;
    const link = m[1].startsWith("l");
    entries.push({
      path: link ? m[4].replace(/ -> .*$/, "") : m[4],
      size: Number(m[2]),
      dir: m[1].startsWith("d"),
      special: link ? "symbolic link" : undefined,
    });
  }
  return entries;
}

class SevenZipArchive extends BaseArchive {
  /** Each entry is copied out of 7-Zip's output: as for a zip, at most 512 MB each (see ZIP_BUDGET). */
  protected readonly memberLimit: number;
  constructor(
    private bin: string,
    private file: string,
    readonly format: string,
    budget: ZipBudget,
  ) {
    super();
    this.memberLimit = budget.entryBytes;
  }
  protected async listEntries() {
    return parse7zList(await listing(this.bin, ["l", "-slt", "--", this.file]));
  }
  /** An entry that gives more than its limit (its listed size was wrong) fails, not holds more. */
  async read(path: string, limit = this.memberLimit) {
    return member(path, this.bin, ["e", "-so", "-spd", "--", this.file, path], Math.min(limit, this.memberLimit));
  }

  /**
   * One 7-Zip process per batch instead of one per entry (each process also
   * unpacks a solid block from its start). 7-Zip writes the files to stdout one
   * after another in archive order, so the output is cut at the listed sizes. A
   * batch holds at most READ_BATCH_BYTES and a command line Windows accepts. If
   * the output does not add up (a repeated name, say), that batch is read entry
   * by entry instead. A batch's process may write no more than the batch's listed size or
   * 1 MB (BATCH_CAP_FLOOR, so 7-Zip's banner fits), whichever is more, and never more than
   * memberLimit: past that it is stopped, and the batch is read entry by entry, each held to
   * memberLimit.
   */
  async readMany(paths: Iterable<string>, each: EachEntry, tooLarge?: (path: string) => void): Promise<void> {
    const over = await this.overLimit();
    const wanted: string[] = [];
    for (const path of await this.wanted(paths)) {
      if (over.has(path)) tooLarge?.(path);
      else wanted.push(path);
    }
    const sizes = new Map<string, number>();
    for (const e of await this.list()) if (!sizes.has(e.path)) sizes.set(e.path, e.size);
    let i = 0;
    while (i < wanted.length) {
      const batch: string[] = [];
      let bytes = 0;
      let chars = this.file.length;
      while (i < wanted.length) {
        const size = sizes.get(wanted[i]) ?? 0;
        const len = wanted[i].length + 3;
        if (batch.length > 0 && (bytes + size > READ_BATCH_BYTES || chars + len > MAX_COMMAND_CHARS)) break;
        batch.push(wanted[i++]);
        bytes += size;
        chars += len;
      }
      let out: Buffer | undefined;
      if (batch.length > 1) {
        // Node holds stderr to the same cap, and 7-Zip writes a banner there: a batch of empty or
        // tiny files gets at least 1 MB (output past its listed size is discarded below anyway).
        const cap = Math.min(this.memberLimit, Math.max(bytes, BATCH_CAP_FLOOR));
        out = await run(this.bin, ["e", "-so", "-spd", "--", this.file, ...batch], cap).catch(() => undefined);
        if (out && out.length !== bytes) out = undefined;
      }
      let offset = 0;
      for (const path of batch) {
        let data: Uint8Array | undefined;
        if (out) {
          const size = sizes.get(path) ?? 0;
          data = out.subarray(offset, offset + size);
          offset += size;
        } else {
          data = await this.readOrSkip(path, tooLarge);
        }
        if (data && (await each(path, data)) === false) return;
      }
    }
  }
}

/** Room for 7-Zip's arguments on a Windows command line (32,767 characters at most). */
const MAX_COMMAND_CHARS = 24_000;

class BsdtarArchive extends BaseArchive {
  /** As for 7-Zip: each entry is copied out, at most 512 MB each. */
  protected readonly memberLimit: number;
  constructor(
    private file: string,
    readonly format: string,
    budget: ZipBudget,
  ) {
    super();
    this.memberLimit = budget.entryBytes;
  }
  protected async listEntries() {
    return parseBsdtarList(await listing("bsdtar", ["-tvf", this.file]));
  }
  /** Held to memberLimit, as for 7-Zip. */
  async read(path: string, limit = this.memberLimit) {
    return member(path, "bsdtar", ["-xOf", this.file, "--", literal(path)], Math.min(limit, this.memberLimit));
  }
}

/** A member name as bsdtar takes it: it treats names as patterns. */
function literal(path: string): string {
  return path.replace(/([\\*?[\]])/g, "\\$1");
}

const NEED_TOOL =
  "Previewing .7z and .rar needs 7-Zip or bsdtar on the machine VS Code runs on. On Fedora: sudo dnf install 7zip (or bsdtar). On Ubuntu: sudo apt install 7zip (or libarchive-tools).";

export async function openArchive(
  ext: string,
  fsPath: string | undefined,
  readBytes: () => Promise<Uint8Array>,
  budget: ZipBudget = ZIP_BUDGET,
): Promise<Archive> {
  if (ext === "7z" || ext === "rar") {
    if (!fsPath) throw new Error("7z and rar archives can only be previewed from a local or remote file system.");
    for (const bin of ["7z", "7zz", "7za"]) {
      if (await available(bin, ["i"])) return new SevenZipArchive(bin, fsPath, ext, budget);
    }
    if (await available("bsdtar", ["--version"])) return new BsdtarArchive(fsPath, ext, budget);
    throw new Error(NEED_TOOL);
  }
  const bytes = await readBytes();
  if (ext === "tar") return new TarArchive(bytes, "tar");
  if (ext === "tgz" || ext === "tar.gz") return new TarArchive(gunzipTar(bytes), "tar.gz");
  return new ZipArchive(bytes, budget);
}

/** The tar inside a .tar.gz, refused once it passes MAX_TAR_BYTES. */
function gunzipTar(bytes: Uint8Array): Uint8Array {
  let tar: Buffer;
  try {
    tar = gunzipSync(bytes, { maxOutputLength: MAX_TAR_BYTES });
  } catch (err) {
    if ((err as { code?: unknown })?.code === "ERR_BUFFER_TOO_LARGE") {
      throw new Error(`This archive unpacks to more than ${MAX_TAR_BYTES / 1024 / 1024} MB, which is larger than the preview limit.`);
    }
    throw err;
  }
  // A view, not a copy: the tar can be hundreds of MB.
  return new Uint8Array(tar.buffer, tar.byteOffset, tar.length);
}

/** Names Windows maps to devices, with or without an extension ("nul.tar.gz"). */
const WINDOWS_DEVICE = /^(con|prn|aux|nul|com[0-9\u00b9\u00b2\u00b3]|lpt[0-9\u00b9\u00b2\u00b3])(\.|$)/i;

/**
 * Split an entry path into safe path segments, or undefined if it would leave
 * the target folder (`..`, drive letters). The rules apply on every platform,
 * because a Linux or WSL host may be writing to a Windows drive:
 * - characters Windows rejects become `_`;
 * - trailing dots and spaces, which Windows drops, become `_`;
 * - device names such as CON or nul.txt get a `_` prefix.
 */
export function safeSegments(entryPath: string): string[] | undefined {
  const out: string[] = [];
  for (const seg of entryPath.replace(/\\/g, "/").split("/")) {
    if (seg === "" || seg === ".") continue;
    if (seg === ".." || /^[a-zA-Z]:$/.test(seg)) return undefined;
    let safe = seg.replace(/[<>:"|?*\u0000-\u001f]/g, "_").replace(/[. ]+$/, (tail) => "_".repeat(tail.length));
    if (WINDOWS_DEVICE.test(safe)) safe = "_" + safe;
    out.push(safe);
  }
  return out.length ? out : undefined;
}

export interface ExtractJob {
  entry: ArchiveEntry;
  segments: string[];
}

export interface ExtractPlan {
  jobs: ExtractJob[];
  /** Entries whose path would leave the target folder. */
  unsafe: number;
  /** Entries that would land on a file another entry already writes. */
  duplicates: number;
}

/** "a\\b", "./a/b" and "/a/b" all become "a/b". */
function normalizedPath(path: string): string {
  return path.replace(/\\/g, "/").split("/").filter((s) => s && s !== ".").join("/");
}

/**
 * Pick the files to extract and where each goes.
 * @param paths exact entry paths (the webview sends the raw path of every file
 *   under a selected folder); a path ending in "/" also takes everything below
 *   it. Undefined or empty means everything.
 * @param caseInsensitive the target file system folds case, so "README" and
 *   "readme" would overwrite each other: the later one is skipped.
 */
export function planExtract(all: ArchiveEntry[], paths: string[] | undefined, caseInsensitive: boolean): ExtractPlan {
  let chosen = all;
  if (paths && paths.length) {
    const exact = new Set(paths);
    const folders = paths.filter((p) => p.endsWith("/")).map((p) => normalizedPath(p) + "/");
    chosen = all.filter(
      (e) => exact.has(e.path) || (folders.length > 0 && folders.some((f) => (normalizedPath(e.path) + "/").startsWith(f))),
    );
  }
  const jobs: ExtractJob[] = [];
  const targets = new Set<string>();
  let unsafe = 0;
  let duplicates = 0;
  for (const entry of chosen) {
    if (entry.dir || entry.special) continue;
    const segments = safeSegments(entry.path);
    if (!segments) {
      unsafe++;
      continue;
    }
    const key = caseInsensitive ? segments.join("/").toLowerCase() : segments.join("/");
    if (targets.has(key)) {
      duplicates++;
      continue;
    }
    targets.add(key);
    jobs.push({ entry, segments });
  }
  return { jobs, unsafe, duplicates };
}

export interface WriteResult {
  written: number;
  /** Files not read because each is larger than a read may unpack (see ZipArchive.readMany): how many, and the first few names. */
  tooLarge: number;
  tooLargeNames: string[];
  /** Entries read but not written (a name too long for the disk, say). */
  failed: number;
  firstError?: string;
}

/** How many of the files too large to extract the message names. */
const TOO_LARGE_NAMED = 3;

/**
 * Read `paths` in one batched pass and hand each file to `write`. A failed write
 * is counted and the rest still go; `cancelled` is checked before every file.
 */
export async function writeEntries(
  archive: Archive,
  paths: Iterable<string>,
  write: (path: string, data: Uint8Array) => Promise<void>,
  cancelled: () => boolean = () => false,
  skipped: (path: string) => void = () => {},
): Promise<WriteResult> {
  const result: WriteResult = { written: 0, tooLarge: 0, tooLargeNames: [], failed: 0 };
  await archive.readMany(
    paths,
    async (path, data) => {
      if (cancelled()) return false;
      try {
        await write(path, data);
        result.written++;
      } catch (err) {
        result.failed++;
        result.firstError ??= err instanceof Error ? err.message : String(err);
      }
    },
    (path) => {
      if (result.tooLarge++ < TOO_LARGE_NAMED) result.tooLargeNames.push(path);
      skipped(path);
    },
  );
  return result;
}

/**
 * Decode the start of an entry as UTF-8 text, or undefined if it looks binary.
 * A cut inside a multi-byte character is moved back to the character's start.
 */
export function textPreview(bytes: Uint8Array, max: number): string | undefined {
  if (bytes.subarray(0, 8000).includes(0)) return undefined;
  let cut = Math.min(bytes.length, max);
  if (cut < bytes.length) {
    for (let back = 0; back < 3 && cut > 0 && (bytes[cut] & 0xc0) === 0x80; back++) cut--;
  }
  try {
    return new TextDecoder("utf-8", { fatal: true }).decode(bytes.subarray(0, cut));
  } catch {
    return undefined;
  }
}

/**
 * A lazily opened value that is opened again after a failure (7-Zip installed
 * after the first try, a file that was being written) or after `reset`.
 */
export function retryingOpener<T>(open: () => Promise<T>): { get(): Promise<T>; reset(): void } {
  let current: Promise<T> | undefined;
  return {
    get() {
      if (!current) {
        const opening = open();
        current = opening;
        opening.catch(() => {
          if (current === opening) current = undefined;
        });
      }
      return current;
    },
    reset() {
      current = undefined;
    },
  };
}
