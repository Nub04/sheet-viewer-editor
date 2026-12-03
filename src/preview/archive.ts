// Archive readers for the archive preview. Zip-based formats and tar are read
// in-process; .7z and .rar go through 7-Zip or bsdtar if one is installed.
import { execFile } from "child_process";
import { gunzipSync } from "zlib";
import { unzipSync } from "fflate";

export interface ArchiveEntry {
  path: string;
  size: number;
  packed?: number;
  mtime?: number;
  dir: boolean;
  /** Set for links and device files, which cannot be previewed or extracted. */
  special?: string;
}

export interface Archive {
  format: string;
  list(): Promise<ArchiveEntry[]>;
  read(path: string): Promise<Uint8Array>;
}

class ZipArchive implements Archive {
  format = "zip";
  constructor(private bytes: Uint8Array) {}

  async list(): Promise<ArchiveEntry[]> {
    const entries: ArchiveEntry[] = [];
    // The filter sees every entry's metadata; returning false skips inflating it.
    unzipSync(this.bytes, {
      filter: (f) => {
        entries.push({ path: f.name, size: f.originalSize, packed: f.size, dir: f.name.endsWith("/") });
        return false;
      },
    });
    return entries;
  }

  async read(path: string): Promise<Uint8Array> {
    const data = unzipSync(this.bytes, { filter: (f) => f.name === path })[path];
    if (!data) throw new Error(`${path} is not in the archive.`);
    return data;
  }
}

function cString(bytes: Uint8Array, off: number, len: number): string {
  let end = off;
  while (end < off + len && bytes[end] !== 0) end++;
  return new TextDecoder("utf-8").decode(bytes.subarray(off, end));
}

/** Tar numeric field: octal text, or base-256 when the high bit is set. */
function tarNumber(bytes: Uint8Array, off: number, len: number): number {
  if (bytes[off] & 0x80) {
    let v = 0;
    for (let i = off + 1; i < off + len; i++) v = v * 256 + bytes[i];
    return v;
  }
  const s = cString(bytes, off, len).trim();
  return (s && parseInt(s, 8)) || 0;
}

/** PAX extended header records: "<len> key=value\n". */
function parsePax(text: string): Record<string, string> {
  const out: Record<string, string> = {};
  let pos = 0;
  while (pos < text.length) {
    const space = text.indexOf(" ", pos);
    if (space < 0) break;
    const len = parseInt(text.slice(pos, space), 10);
    if (!len) break;
    const record = text.slice(space + 1, pos + len - 1);
    const eq = record.indexOf("=");
    if (eq > 0) out[record.slice(0, eq)] = record.slice(eq + 1);
    pos += len;
  }
  return out;
}

class TarArchive implements Archive {
  private records?: { entry: ArchiveEntry; offset: number }[];
  constructor(
    private bytes: Uint8Array,
    readonly format: string,
  ) {}

  private scan() {
    if (this.records) return this.records;
    const b = this.bytes;
    const records: { entry: ArchiveEntry; offset: number }[] = [];
    let off = 0;
    let longName: string | undefined;
    let pax: Record<string, string> = {};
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
      if (type === "L") {
        // GNU long name for the next entry
        longName = cString(b, dataStart, size);
        off = next;
        continue;
      }
      if (type === "x") {
        pax = { ...pax, ...parsePax(new TextDecoder().decode(b.subarray(dataStart, dataStart + size))) };
        off = next;
        continue;
      }
      if (type === "g") {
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
      const mtime = tarNumber(b, off + 136, 12) * 1000;
      const entry: ArchiveEntry = {
        path: name,
        size: pax.size ? Number(pax.size) : size,
        mtime,
        dir: type === "5" || name.endsWith("/"),
      };
      if (type === "1" || type === "2") entry.special = type === "2" ? "symbolic link" : "hard link";
      else if (type !== "0" && type !== "\0" && type !== "5" && type !== "7") entry.special = "special file";
      if (name) records.push({ entry, offset: dataStart });
      longName = undefined;
      pax = {};
      off = next;
    }
    this.records = records;
    return records;
  }

  async list(): Promise<ArchiveEntry[]> {
    return this.scan().map((r) => r.entry);
  }

  async read(path: string): Promise<Uint8Array> {
    const r = this.scan().find((x) => x.entry.path === path);
    if (!r || r.entry.dir || r.entry.special) throw new Error(`${path} cannot be read from the archive.`);
    return this.bytes.subarray(r.offset, r.offset + r.entry.size);
  }
}

/** Run a tool and collect stdout; the error message is the last stderr line. */
function run(cmd: string, args: string[], maxBuffer = 1 << 30): Promise<Buffer> {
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

class SevenZipArchive implements Archive {
  constructor(
    private bin: string,
    private file: string,
    readonly format: string,
  ) {}
  async list() {
    return parse7zList((await run(this.bin, ["l", "-slt", "--", this.file])).toString("utf8"));
  }
  async read(path: string) {
    return run(this.bin, ["e", "-so", "-spd", "--", this.file, path]);
  }
}

class BsdtarArchive implements Archive {
  constructor(
    private file: string,
    readonly format: string,
  ) {}
  async list() {
    return parseBsdtarList((await run("bsdtar", ["-tvf", this.file])).toString("utf8"));
  }
  async read(path: string) {
    // bsdtar treats member names as patterns.
    const literal = path.replace(/([\\*?[\]])/g, "\\$1");
    return run("bsdtar", ["-xOf", this.file, "--", literal]);
  }
}

const NEED_TOOL =
  "Previewing .7z and .rar needs 7-Zip or bsdtar on the machine VS Code runs on. On Fedora: sudo dnf install 7zip (or bsdtar). On Ubuntu: sudo apt install 7zip (or libarchive-tools).";

export async function openArchive(
  ext: string,
  fsPath: string | undefined,
  readBytes: () => Promise<Uint8Array>,
): Promise<Archive> {
  if (ext === "7z" || ext === "rar") {
    if (!fsPath) throw new Error("7z and rar archives can only be previewed from a local or remote file system.");
    for (const bin of ["7z", "7zz", "7za"]) {
      if (await available(bin, ["i"])) return new SevenZipArchive(bin, fsPath, ext);
    }
    if (await available("bsdtar", ["--version"])) return new BsdtarArchive(fsPath, ext);
    throw new Error(NEED_TOOL);
  }
  const bytes = await readBytes();
  if (ext === "tar") return new TarArchive(bytes, "tar");
  if (ext === "tgz" || ext === "tar.gz") return new TarArchive(new Uint8Array(gunzipSync(bytes)), "tar.gz");
  return new ZipArchive(bytes);
}

/**
 * Split an entry path into safe path segments, or undefined if it would leave
 * the target folder (`..`, drive letters). Characters Windows rejects become `_`.
 */
export function safeSegments(entryPath: string): string[] | undefined {
  const out: string[] = [];
  for (const seg of entryPath.replace(/\\/g, "/").split("/")) {
    if (seg === "" || seg === ".") continue;
    if (seg === ".." || /^[a-zA-Z]:$/.test(seg)) return undefined;
    out.push(seg.replace(/[<>:"|?*\u0000-\u001f]/g, "_"));
  }
  return out.length ? out : undefined;
}
