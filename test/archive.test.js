// Host-side archive reading (src/preview/archive.ts): tar PAX names, batched zip
// reads for Extract, extract planning, safe names, text previews.
const test = require("node:test");
const assert = require("node:assert/strict");
const { zipSync, strToU8 } = require("fflate");
const { loadTs } = require("./helpers/bundle");

const {
  openArchive,
  parsePax,
  planExtract,
  retryingOpener,
  safeSegments,
  textPreview,
  writeEntries,
} = loadTs("src/preview/archive.ts");

const enc = new TextEncoder();

// ---------------------------------------------------------------- tar building

function tarHeader(name, size, type = "0") {
  const h = new Uint8Array(512);
  const put = (off, len, text) => h.set(enc.encode(text).subarray(0, len), off);
  put(0, 100, name);
  put(100, 8, "0000644\0");
  put(124, 12, size.toString(8).padStart(11, "0") + "\0");
  put(136, 12, (1700000000).toString(8).padStart(11, "0") + "\0");
  put(156, 1, type);
  put(257, 6, "ustar\0");
  put(263, 2, "00");
  return h;
}

function padded(bytes) {
  const out = new Uint8Array(Math.ceil(bytes.length / 512) * 512);
  out.set(bytes);
  return out;
}

/** One PAX record; its length prefix counts bytes, including the prefix itself. */
function paxRecord(key, value) {
  const body = enc.encode(` ${key}=${value}\n`).length;
  let len = body + 1;
  while (String(len).length + body !== len) len = String(len).length + body;
  return `${len} ${key}=${value}\n`;
}

function tar(members) {
  const parts = [];
  for (const m of members) {
    const data = typeof m.data === "string" ? enc.encode(m.data) : m.data || new Uint8Array();
    parts.push(tarHeader(m.name, data.length, m.type), padded(data));
  }
  parts.push(new Uint8Array(1024));
  const total = parts.reduce((n, p) => n + p.length, 0);
  const out = new Uint8Array(total);
  let off = 0;
  for (const p of parts) {
    out.set(p, off);
    off += p.length;
  }
  return out;
}

const open = (ext, bytes) => openArchive(ext, undefined, async () => bytes);

// ---------------------------------------------------------------- tar

test("PAX records are measured in bytes, so non-ASCII names keep their bounds", async () => {
  const longName = "日本語のファイル名がとても長い場合のテスト.txt";
  const pax = paxRecord("path", longName) + paxRecord("uname", "ユーザー") + paxRecord("mtime", "1700000000.5");
  const bytes = tar([
    { name: "PaxHeader/x", type: "x", data: pax },
    { name: "short-ascii-name.txt", data: "hello" },
    { name: "PaxHeader/y", type: "x", data: paxRecord("path", "docs/résumé-日本語.txt") },
    { name: "docs/resume.txt", data: "second" },
  ]);
  const a = await open("tar", bytes);
  const paths = (await a.list()).map((e) => e.path);
  assert.deepEqual(paths, [longName, "docs/résumé-日本語.txt"]);
  assert.equal(new TextDecoder().decode(await a.read(longName)), "hello");
  assert.deepEqual(safeSegments(longName), [longName]);
});

test("parsePax keeps the path and size records and stops at a malformed one", () => {
  const text = paxRecord("path", "ünï/cödé.txt") + paxRecord("size", "5") + "garbage";
  assert.deepEqual(parsePax(enc.encode(text)), { path: "ünï/cödé.txt", size: "5" });
  assert.deepEqual(parsePax(enc.encode("99 path=short\n")), {});
});

test("parsePax skips the records the listing does not use, whatever their keys", () => {
  const text = paxRecord("mtime", "1700000000.5") + paxRecord("linkpath", "elsewhere") + paxRecord("pathx", "no") + paxRecord("path", "a.txt") + paxRecord("SCHILY.xattr.user.k", "v");
  const out = parsePax(enc.encode(text));
  assert.deepEqual(Object.keys(out), ["path"]);
  assert.equal(out.path, "a.txt");
});

test("PAX headers in a row each set what they hold, and a later one wins", async () => {
  const bytes = tar([
    { name: "PaxHeader/1", type: "x", data: paxRecord("path", "first.txt") + paxRecord("mtime", "1") },
    { name: "PaxHeader/2", type: "x", data: paxRecord("size", "3") },
    { name: "PaxHeader/3", type: "x", data: paxRecord("path", "second.txt") },
    { name: "plain", data: "abc" },
  ]);
  const a = await open("tar", bytes);
  assert.deepEqual((await a.list()).map((e) => [e.path, e.size]), [["second.txt", 3]]);
});

test("a GNU long name or a PAX path is read up to 64 KB", async () => {
  const long = "d/".repeat(50000) + "f.txt";
  const bytes = tar([
    { name: "././@LongLink", type: "L", data: long },
    { name: "short", data: "x" },
    { name: "PaxHeader/p", type: "x", data: paxRecord("path", long) },
    { name: "other", data: "y" },
  ]);
  const a = await open("tar", bytes);
  const paths = (await a.list()).map((e) => e.path);
  assert.deepEqual(paths.map((p) => p.length), [65536, 65536]);
  assert.ok(long.startsWith(paths[0]) && long.startsWith(paths[1]));
});

test("a tar listing keeps 32 MB of names; the entries after are not listed, and a note says so", async () => {
  // 600 entries named by 64 KB GNU long names: 37.5 MB of names. 512 of them make 32 MB.
  const members = [];
  for (let i = 0; i < 600; i++) {
    members.push({ name: "././@LongLink", type: "L", data: String(i).padStart(6, "0") + "n".repeat(65536 - 6) }, { name: "f", data: "" });
  }
  const a = await open("tar", tar(members));
  const entries = await a.list();
  assert.equal(entries.length, 512);
  assert.equal(entries[511].path.slice(0, 6), "000511");
  assert.equal(a.note, "The entries after the first 512 are not listed: their names together pass 32 MB.");
  const small = await open("tar", tar([{ name: "a.txt", data: "a" }]));
  await small.list();
  assert.equal(small.note, undefined);
});

// ---------------------------------------------------------------- damaged tar headers

/** A tar header whose size field holds `field` as it is: text, or bytes for base-256. */
function rawHeader(name, field, type = "0") {
  const h = tarHeader(name, 0, type);
  h.fill(0, 124, 136);
  h.set(typeof field === "string" ? enc.encode(field) : field, 124);
  return h;
}

function joined(...parts) {
  const out = new Uint8Array(parts.reduce((n, p) => n + p.length, 0));
  let off = 0;
  for (const p of parts) {
    out.set(p, off);
    off += p.length;
  }
  return out;
}

/** A good entry, `bad`, then another good entry and the end blocks. */
const around = (...bad) => joined(tarHeader("a.txt", 2), padded(enc.encode("aa")), ...bad, tarHeader("c.txt", 2), padded(enc.encode("cc")), new Uint8Array(1024));

/** Lists `bytes` in a child process held to 96 MB and 10 s: a reader that never returns is stopped. */
function listInChild(bytes) {
  const { spawnSync } = require("child_process");
  const r = spawnSync(process.execPath, ["--max-old-space-size=96", require.resolve("./helpers/tar-list-child.js")], {
    input: Buffer.from(bytes).toString("base64"),
    timeout: 10_000,
    encoding: "utf8",
  });
  assert.equal(r.signal, null, `the listing did not end (${r.signal})`);
  assert.equal(r.status, 0, r.stderr);
  return JSON.parse(r.stdout);
}

test("a tar header with a negative size ends the listing at once (GNU long name, PAX header, file)", () => {
  for (const type of ["L", "x", "0"]) {
    // The scan's 1,024 bytes: one header whose size field is "-1000" (octal -512), then zeros.
    const bytes = joined(rawHeader("evil.txt", "-1000      ", type), new Uint8Array(512));
    assert.equal(bytes.length, 1024);
    const { entries, ms } = listInChild(bytes);
    assert.deepEqual(entries, [], type);
    assert.ok(ms < 2000, `${type}: ${ms} ms`);
  }
});

test("a GNU long name whose size leaves the file ends the listing at once", () => {
  // No NUL after it either: the name would be read up to the size, past the end of the bytes.
  const { entries, ms } = listInChild(joined(tarHeader("a.txt", 2), padded(enc.encode("aa")), rawHeader("././@LongLink", "77777777777", "L"), new Uint8Array(512).fill(0x78)));
  assert.deepEqual(entries.map((e) => e.path), ["a.txt"]);
  assert.ok(ms < 2000, `${ms} ms`);
});

test("a size field tar does not write ends the listing, with the entries before it", async () => {
  const fields = {
    sign: "+0000000002",
    "other digit": "00000000009",
    "trailing letter": "0000000002x",
    "negative base-256": Uint8Array.of(0xff, 0xff, 0xff, 0xff, 0xff, 0xff, 0xff, 0xff, 0xff, 0xff, 0xff, 0xfe),
    "base-256 past 2^88": Uint8Array.of(0x81, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 2),
    "base-256 past 2^53": Uint8Array.of(0x80, 0, 0, 0, 0x01, 0, 0, 0, 0, 0, 0, 1),
  };
  for (const [what, field] of Object.entries(fields)) {
    const a = await open("tar", around(rawHeader("b.txt", field), padded(enc.encode("bb"))));
    assert.deepEqual((await a.list()).map((e) => e.path), ["a.txt"], what);
  }
});

test("a modification time tar does not write is listed as none", async () => {
  const h = tarHeader("b.txt", 2);
  // Base-256 past 2^53, which a number here cannot hold exactly.
  h.set(Uint8Array.of(0x80, 0, 0, 0, 0x01, 0, 0, 0, 0, 0, 0, 1), 136);
  const a = await open("tar", around(h, padded(enc.encode("bb"))));
  assert.deepEqual((await a.list()).map((e) => [e.path, e.mtime]), [["a.txt", 1700000000000], ["b.txt", 0], ["c.txt", 1700000000000]]);
});

test("a base-256 size tar writes is read", async () => {
  const a = await open("tar", around(rawHeader("b.txt", Uint8Array.of(0x80, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 2)), padded(enc.encode("bb"))));
  assert.deepEqual((await a.list()).map((e) => [e.path, e.size]), [["a.txt", 2], ["b.txt", 2], ["c.txt", 2]]);
  assert.equal(new TextDecoder().decode(await a.read("b.txt")), "bb");
});

test("a PAX size that is not a whole number of bytes ends the listing, with the entries before it", async () => {
  for (const size of ["-5", "1e3", "abc", "Infinity", "2.5", "99999999999999999999"]) {
    const pax = enc.encode(paxRecord("size", size));
    const a = await open("tar", around(tarHeader("PaxHeader/b", pax.length, "x"), padded(pax), tarHeader("b.txt", 2), padded(enc.encode("bb"))));
    assert.deepEqual((await a.list()).map((e) => e.path), ["a.txt"], size);
  }
  // A PAX size in digits still gives the entry's size.
  const pax = enc.encode(paxRecord("size", "2"));
  const a = await open("tar", around(tarHeader("PaxHeader/b", pax.length, "x"), padded(pax), tarHeader("b.txt", 2), padded(enc.encode("bb"))));
  assert.deepEqual((await a.list()).map((e) => [e.path, e.size]), [["a.txt", 2], ["b.txt", 2], ["c.txt", 2]]);
});

test("an entry whose data leaves the file ends the listing, with the entries before it", async () => {
  const a = await open("tar", joined(tarHeader("a.txt", 2), padded(enc.encode("aa")), tarHeader("b.txt", 4096), new Uint8Array(512)));
  assert.deepEqual((await a.list()).map((e) => e.path), ["a.txt"]);
});

test("GNU long-link headers are not listed as entries", async () => {
  const bytes = tar([
    { name: "././@LongLink", type: "K", data: "a/very/long/link/target\0" },
    { name: "link", type: "2" },
    { name: "file.txt", data: "x" },
  ]);
  const paths = (await (await open("tar", bytes)).list()).map((e) => e.path);
  assert.deepEqual(paths, ["link", "file.txt"]);
});

// ---------------------------------------------------------------- zip

function bigZip(count) {
  const files = {};
  for (let i = 0; i < count; i++) files[`dir${i % 10}/file${i}.txt`] = strToU8(`content of ${i}`);
  return zipSync(files, { level: 1 });
}

test("readMany reads a 10,000-entry zip in batched passes, not one scan per entry", async () => {
  const a = await open("zip", bigZip(10000));
  const all = (await a.list()).map((e) => e.path);
  const got = [];
  let start = Date.now();
  await a.readMany(all, (path, data) => {
    got.push([path, data]);
  });
  const batched = Date.now() - start;
  assert.deepEqual(
    got.map(([p]) => p),
    all,
    "every entry arrives once, in archive order",
  );
  for (const [path, data] of got) {
    assert.equal(new TextDecoder().decode(data), `content of ${path.match(/file(\d+)/)[1]}`);
  }
  // Each read() walks the whole central directory. All 10,000 entries read in
  // batches must cost less than 200 single reads (measured: about 50 ms against 370 ms).
  start = Date.now();
  for (const path of all.slice(0, 200)) await a.read(path);
  const single200 = Date.now() - start;
  assert.ok(batched < single200, `readMany of 10,000 took ${batched} ms; 200 read() calls took ${single200} ms`);
});

test("readMany skips folders and missing names and stops when the callback returns false", async () => {
  const bytes = zipSync({ "a/": new Uint8Array(), "a/1.txt": strToU8("1"), "a/2.txt": strToU8("2"), "b.txt": strToU8("b") });
  const a = await open("zip", bytes);
  const got = [];
  await a.readMany(["a/", "a/1.txt", "nope", "b.txt", "a/2.txt"], (path) => {
    got.push(path);
  });
  assert.deepEqual(got, ["a/1.txt", "a/2.txt", "b.txt"]);
  const first = [];
  await a.readMany(["a/1.txt", "a/2.txt", "b.txt"], (path) => {
    first.push(path);
    return false;
  });
  assert.deepEqual(first, ["a/1.txt"]);
});

test("the listing is read once and entries are found by path", async () => {
  const a = await open("zip", bigZip(100));
  assert.equal(await a.list(), await a.list());
  assert.equal((await a.entry("dir3/file3.txt")).size, "content of 3".length);
  assert.equal(await a.entry("missing"), undefined);
});

/**
 * A zip in which every name in `names` appears twice: first `small`, then
 * `big`. Built from distinct names, then the second names are patched in the
 * local headers and the central directory (same length, so offsets hold).
 */
function zipWithRepeatedNames(names, small, big) {
  const files = {};
  names.forEach((name, i) => {
    files[name] = small(i);
    files[name.replace(/^./, "#")] = big(i);
  });
  const bytes = zipSync(files, { level: 6 });
  const text = Buffer.from(bytes).toString("latin1");
  let patched = text;
  for (const name of names) patched = patched.split(name.replace(/^./, "#")).join(name);
  return new Uint8Array(Buffer.from(patched, "latin1"));
}

test("a repeated zip name reads only its first copy, within its listed size", async () => {
  const names = ["a.png", "b.txt", "c.bin"];
  const bytes = zipWithRepeatedNames(
    names,
    (i) => strToU8(`small ${i}`),
    () => new Uint8Array(2 * 1024 * 1024),
  );
  const a = await open("zip", bytes);
  assert.equal((await a.list()).length, 6, "both copies are listed");
  for (const [i, name] of names.entries()) {
    const entry = await a.entry(name);
    assert.equal(entry.size, `small ${i}`.length, "entry() describes the first copy");
    const data = await a.read(name);
    assert.equal(data.length, entry.size, "read() returns the copy entry() describes");
    assert.equal(new TextDecoder().decode(data), `small ${i}`);
  }
  const got = [];
  await a.readMany(names, (path, data) => {
    got.push([path, data.length]);
  });
  assert.deepEqual(got, names.map((n, i) => [n, `small ${i}`.length]), "readMany inflates no 2 MB copy");
});

test("zip folder entries written with a backslash are folders", async () => {
  const bytes = zipSync({ "folder\\": new Uint8Array(), "folder\\b.txt": strToU8("b") });
  const entries = await (await open("zip", bytes)).list();
  assert.deepEqual(entries.map((e) => [e.path, e.dir]), [["folder\\", true], ["folder\\b.txt", false]]);
  // Extract would otherwise write a file called "folder" and then fail on "folder/b.txt".
  assert.deepEqual(planExtract(entries, undefined, false).jobs.map((j) => j.segments), [["folder", "b.txt"]]);
});

test("extract keeps going after a file that cannot be written and reports it", async () => {
  const a = await open("zip", zipSync({ "1.txt": strToU8("1"), "2.txt": strToU8("2"), "3.txt": strToU8("3") }));
  const written = [];
  const result = await writeEntries(a, ["1.txt", "2.txt", "3.txt"], async (path) => {
    if (path === "2.txt") throw new Error("ENAMETOOLONG: name too long");
    written.push(path);
  });
  assert.deepEqual(written, ["1.txt", "3.txt"]);
  assert.deepEqual(result, { written: 2, tooLarge: 0, tooLargeNames: [], failed: 1, firstError: "ENAMETOOLONG: name too long" });
  // Cancelling stops before the next file.
  let n = 0;
  const cancelled = await writeEntries(a, ["1.txt", "2.txt", "3.txt"], async () => void n++, () => n >= 1);
  assert.equal(cancelled.written, 1);
});

// ---------------------------------------------------------------- 7z

const fs = require("fs");
const os = require("os");
const path = require("path");
const { execFileSync } = require("child_process");

function find7z() {
  for (const bin of ["7z", "7zz", "7za"]) {
    try {
      execFileSync(bin, ["i"], { stdio: "ignore" });
      return bin;
    } catch {}
  }
  return undefined;
}
const sevenZip = process.platform === "win32" ? undefined : find7z();

/**
 * Pack 60 small files (some with wildcard characters in the name) and put a
 * logging `7z` in front of the real one. With `corrupt`, the wrapper appends a
 * byte to the output of every multi-entry extract, as a repeated name would.
 */
async function sevenZipFixture(dir, corrupt) {
  const src = path.join(dir, "src");
  fs.mkdirSync(path.join(src, "d"), { recursive: true });
  const names = [];
  for (let i = 0; i < 60; i++) {
    const name = i % 3 ? `d/f${i}.txt` : `f${i}*?.txt`;
    fs.writeFileSync(path.join(src, name), "x".repeat(i));
    names.push(name);
  }
  const archive = path.join(dir, "t.7z");
  execFileSync(sevenZip, ["a", "-bd", archive, "."], { cwd: src, stdio: "ignore" });
  const bin = path.join(dir, "bin");
  const log = path.join(dir, "calls.log");
  fs.mkdirSync(bin);
  const real = execFileSync("sh", ["-c", `command -v ${sevenZip}`]).toString().trim();
  const run = corrupt
    ? `if [ "$1" = e ] && [ $# -gt 6 ]; then '${real}' "$@"; printf X; else exec '${real}' "$@"; fi`
    : `exec '${real}' "$@"`;
  fs.writeFileSync(path.join(bin, "7z"), `#!/bin/sh\necho "$1 $#" >> '${log}'\n${run}\n`, { mode: 0o755 });
  process.env.PATH = `${bin}${path.delimiter}${process.env.PATH}`;
  const a = await openArchive("7z", archive, async () => new Uint8Array());
  const files = (await a.list()).filter((e) => !e.dir).map((e) => e.path);
  fs.writeFileSync(log, "");
  return { a, names, files, calls: () => fs.readFileSync(log, "utf8").trim().split("\n") };
}

async function readAll(a, files) {
  const got = new Map();
  await a.readMany(files, (p, data) => {
    got.set(p, Buffer.from(data).toString());
  });
  return got;
}

test("7z readMany falls back to one read per entry when a batch's output does not add up", { skip: !sevenZip && "7-Zip is not installed" }, async () => {
  const dir = fs.mkdtempSync(path.join(os.tmpdir(), "sve-7z-"));
  const oldPath = process.env.PATH;
  try {
    const { a, names, files, calls } = await sevenZipFixture(dir, true);
    const got = await readAll(a, files);
    assert.equal(got.size, 60);
    for (const name of names) assert.equal(got.get(name), "x".repeat(Number(name.match(/f(\d+)/)[1])), name);
    const log = calls();
    assert.equal(log.length, 61, "one batch, then 60 single reads");
    assert.ok(log.slice(1).every((line) => line === "e 6"));
  } finally {
    process.env.PATH = oldPath;
    fs.rmSync(dir, { recursive: true, force: true });
  }
});

test("7z readMany runs one 7-Zip process per batch, not one per entry", { skip: !sevenZip && "7-Zip is not installed" }, async () => {
  const dir = fs.mkdtempSync(path.join(os.tmpdir(), "sve-7z-"));
  const oldPath = process.env.PATH;
  try {
    const { a, names, files, calls } = await sevenZipFixture(dir, false);
    assert.equal(files.length, 60);
    const got = await readAll(a, files);
    assert.equal(got.size, 60);
    for (const name of names) assert.equal(got.get(name), "x".repeat(Number(name.match(/f(\d+)/)[1])), name);
    assert.deepEqual(calls(), ["e 65"], "one extract process for 60 small files");
  } finally {
    process.env.PATH = oldPath;
    fs.rmSync(dir, { recursive: true, force: true });
  }
});

test("7z and rar Extract skips an entry over 512 MB and reads the rest, as for a zip", { skip: process.platform === "win32" && "the stand-in 7-Zip is a shell script" }, async () => {
  // A stand-in 7z: lists a small file and one of 600 MB, and gives the small one's bytes.
  const dir = fs.mkdtempSync(path.join(os.tmpdir(), "sve-7z-big-"));
  const oldPath = process.env.PATH;
  try {
    const bin = path.join(dir, "bin");
    fs.mkdirSync(bin);
    const log = path.join(dir, "calls.log");
    const listing = ["Path = t.7z", "Type = 7z", "", "----------", "Path = a.txt", "Size = 3", "Packed Size = 3", "", "Path = big.bin", "Size = 629145600", "Packed Size = 10", ""].join("\n");
    fs.writeFileSync(path.join(dir, "listing.txt"), listing);
    fs.writeFileSync(
      path.join(bin, "7z"),
      `#!/bin/sh\necho "$*" >> '${log}'\ncase "$1" in\n  i) exit 0 ;;\n  l) cat '${path.join(dir, "listing.txt")}' ;;\n  e) printf abc ;;\nesac\n`,
      { mode: 0o755 },
    );
    process.env.PATH = `${bin}${path.delimiter}${oldPath}`;
    const a = await openArchive("7z", path.join(dir, "t.7z"), async () => new Uint8Array());
    const written = {};
    const result = await writeEntries(a, ["a.txt", "big.bin"], async (p, data) => void (written[p] = Buffer.from(data).toString()));
    assert.deepEqual(written, { "a.txt": "abc" });
    assert.deepEqual(result, { written: 1, tooLarge: 1, tooLargeNames: ["big.bin"], failed: 0 });
    assert.ok(!fs.readFileSync(log, "utf8").includes("big.bin"), "the large entry is never read");
  } finally {
    process.env.PATH = oldPath;
    fs.rmSync(dir, { recursive: true, force: true });
  }
});

/**
 * A stand-in 7z on PATH for `fn`: lists a.txt and b.bin, 3 bytes each, and gives "abc" for
 * a.txt and `bBytes` bytes for b.bin (more than listed: its listing was wrong). Each call's
 * maxBuffer is recorded.
 */
async function withStandIn7z(bBytes, fn, { banner = false } = {}) {
  const dir = fs.mkdtempSync(path.join(os.tmpdir(), "sve-7z-cap-"));
  const oldPath = process.env.PATH;
  const cp = require("child_process");
  const execFile = cp.execFile;
  const caps = [];
  try {
    const bin = path.join(dir, "bin");
    fs.mkdirSync(bin);
    const listing = ["Path = t.7z", "Type = 7z", "", "----------", "Path = a.txt", "Size = 3", "Packed Size = 3", "", "Path = b.bin", "Size = 3", "Packed Size = 3", "", "Path = e.txt", "Size = 0", "Packed Size = 0", ""].join("\n");
    fs.writeFileSync(path.join(dir, "listing.txt"), listing);
    const script = [
      "#!/bin/sh",
      'case "$1" in',
      "  i) exit 0 ;;",
      `  l) cat '${path.join(dir, "listing.txt")}' ;;`,
      // 7-Zip prints a banner on stderr (about 150 bytes), which Node counts against maxBuffer too.
      `  e) ${banner ? "printf '%0200d' 0 >&2; " : ""}for a in "$@"; do case "$a" in a.txt) printf abc ;; b.bin) head -c ${bBytes} /dev/zero ;; esac; done ;;`,
      "esac",
      "",
    ].join("\n");
    fs.writeFileSync(path.join(bin, "7z"), script, { mode: 0o755 });
    process.env.PATH = `${bin}${path.delimiter}${oldPath}`;
    cp.execFile = (cmd, args, opts, cb) => {
      if (args[0] === "e") caps.push(opts.maxBuffer);
      return execFile(cmd, args, opts, cb);
    };
    return await fn(path.join(dir, "t.7z"), caps);
  } finally {
    cp.execFile = execFile;
    process.env.PATH = oldPath;
    fs.rmSync(dir, { recursive: true, force: true });
  }
}

const standIn = { skip: process.platform === "win32" && "the stand-in 7-Zip is a shell script" };

test("Open and the preview read a .7z entry held to the per-entry limit, and the listing to 128 MB", standIn, async () => {
  await withStandIn7z(3, async (file, caps) => {
    const cp = require("child_process");
    const execFile = cp.execFile;
    const lists = [];
    cp.execFile = (cmd, args, opts, cb) => {
      if (args[0] === "l") lists.push(opts.maxBuffer);
      return execFile(cmd, args, opts, cb);
    };
    try {
      const a = await openArchive("7z", file, async () => new Uint8Array());
      assert.equal((await a.list()).length, 3);
      assert.equal(Buffer.from(await a.read("a.txt")).toString(), "abc");
      assert.deepEqual(caps, [512 * 1024 * 1024]);
      assert.deepEqual(lists, [128 * 1024 * 1024]);
    } finally {
      cp.execFile = execFile;
    }
  });
  // An entry that gives more than the limit (its listed size was wrong) fails to read, and says why.
  await withStandIn7z(5000, async (file) => {
    const a = await openArchive("7z", file, async () => new Uint8Array(), { entryBytes: 4096, totalBytes: 1 << 20 });
    await assert.rejects(a.read("b.bin"), /^Error: b\.bin unpacks to more than .* MB, too large to read here\.$/);
  });
});

test("Extract from a .7z holds each 7-Zip process, a batch too, to the most one file may take", standIn, async () => {
  await withStandIn7z(3, async (file, caps) => {
    const a = await openArchive("7z", file, async () => new Uint8Array());
    const written = {};
    const result = await writeEntries(a, ["a.txt", "b.bin"], async (p, data) => void (written[p] = data.length));
    assert.deepEqual(written, { "a.txt": 3, "b.bin": 3 });
    assert.equal(result.written, 2);
    assert.ok(caps.length >= 1, "7-Zip was run");
    for (const cap of caps) assert.ok(cap <= 512 * 1024 * 1024, `a 7-Zip process may give ${cap} bytes`);
  });
});

test("Extract from a .7z reads a batch of empty and tiny files in one 7-Zip process, though 7-Zip writes a banner on stderr", standIn, async () => {
  await withStandIn7z(
    3,
    async (file, caps) => {
      const a = await openArchive("7z", file, async () => new Uint8Array());
      const written = {};
      const result = await writeEntries(a, ["a.txt", "b.bin", "e.txt"], async (p, data) => void (written[p] = data.length));
      assert.deepEqual(written, { "a.txt": 3, "b.bin": 3, "e.txt": 0 });
      assert.equal(result.written, 3);
      assert.equal(caps.length, 1, `7-Zip processes: ${caps.length}`);
      assert.ok(caps[0] <= 512 * 1024 * 1024);
    },
    { banner: true },
  );
});

test("Extract from a .7z skips a file found larger than the limit while it is read, reports it, and writes the rest", standIn, async () => {
  await withStandIn7z(64, async (file) => {
    const a = await openArchive("7z", file, async () => new Uint8Array(), { entryBytes: 16, totalBytes: 1024 });
    const written = {};
    const result = await writeEntries(a, ["a.txt", "b.bin"], async (p, data) => void (written[p] = Buffer.from(data).toString()));
    assert.deepEqual(written, { "a.txt": "abc" });
    assert.deepEqual(result, { written: 1, tooLarge: 1, tooLargeNames: ["b.bin"], failed: 0 });
  });
});

// ---------------------------------------------------------------- extract planning

test("folder selections extract zips with backslash paths and tars with absolute paths", () => {
  // The webview sends the raw path of every file under the selected folder.
  const zipEntries = [
    { path: "folder\\a.txt", size: 1, dir: false },
    { path: "folder\\b.txt", size: 1, dir: false },
    { path: "other.txt", size: 1, dir: false },
  ];
  const plan = planExtract(zipEntries, ["folder\\a.txt", "folder\\b.txt"], false);
  assert.deepEqual(
    plan.jobs.map((j) => j.segments),
    [
      ["folder", "a.txt"],
      ["folder", "b.txt"],
    ],
  );
  const tarEntries = [
    { path: "/etc/x.conf", size: 1, dir: false },
    { path: "./etc/y.conf", size: 1, dir: false },
  ];
  // A folder path ending in "/" also matches, after normalizing both sides.
  assert.equal(planExtract(tarEntries, ["etc/"], false).jobs.length, 2);
  assert.equal(planExtract(tarEntries, ["/etc/x.conf"], false).jobs.length, 1);
  // No selection means everything.
  assert.equal(planExtract(zipEntries, undefined, false).jobs.length, 3);
});

test("extract planning counts unsafe paths and, on case-folding disks, duplicate names", () => {
  const entries = [
    { path: "Readme.txt", size: 1, dir: false },
    { path: "README.TXT", size: 1, dir: false },
    { path: "../evil", size: 1, dir: false },
    { path: "link", size: 0, dir: false, special: "symbolic link" },
    { path: "d/", size: 0, dir: true },
  ];
  const folded = planExtract(entries, undefined, true);
  assert.deepEqual(folded.jobs.map((j) => j.entry.path), ["Readme.txt"]);
  assert.equal(folded.duplicates, 1);
  assert.equal(folded.unsafe, 1);
  const exact = planExtract(entries, undefined, false);
  assert.equal(exact.jobs.length, 2);
  assert.equal(exact.duplicates, 0);
});

test("safeSegments renames Windows device names and trailing dots and spaces", () => {
  assert.deepEqual(safeSegments("CON"), ["_CON"]);
  assert.deepEqual(safeSegments("dir/aux.txt"), ["dir", "_aux.txt"]);
  assert.deepEqual(safeSegments("nul.tar.gz"), ["_nul.tar.gz"]);
  assert.deepEqual(safeSegments("com1"), ["_com1"]);
  assert.deepEqual(safeSegments("console.log"), ["console.log"]);
  assert.deepEqual(safeSegments("trail. "), ["trail__"]);
  assert.deepEqual(safeSegments("a:b.txt"), ["a_b.txt"]);
  assert.deepEqual(safeSegments("folder\\inner\\a.txt"), ["folder", "inner", "a.txt"]);
  assert.equal(safeSegments("..\\..\\evil"), undefined);
  assert.equal(safeSegments("C:\\x"), undefined);
});

// ---------------------------------------------------------------- text preview

test("text previews cut at a character boundary, for 3-byte characters too", () => {
  const MAX = 2 * 1024 * 1024;
  for (const ch of ["a", "é", "日", "😀"]) {
    const bytes = enc.encode(ch.repeat(Math.ceil((2.5 * 1024 * 1024) / enc.encode(ch).length)));
    const text = textPreview(bytes, MAX);
    assert.notEqual(text, undefined, `${ch} text was taken for binary`);
    assert.ok(enc.encode(text).length <= MAX && enc.encode(text).length > MAX - 4);
  }
  assert.equal(textPreview(new Uint8Array([0x41, 0, 0x42]), MAX), undefined);
  assert.equal(textPreview(new Uint8Array([0xff, 0xfe, 0x41]), MAX), undefined);
});

// ---------------------------------------------------------------- reopening

test("a failed open is not remembered, and reset opens again", async () => {
  let calls = 0;
  let fail = true;
  const opener = retryingOpener(async () => {
    calls++;
    if (fail) throw new Error("7-Zip is not installed");
    return calls;
  });
  await assert.rejects(opener.get(), /7-Zip/);
  fail = false;
  assert.equal(await opener.get(), 2);
  assert.equal(await opener.get(), 2, "a success is kept");
  opener.reset();
  assert.equal(await opener.get(), 3);
});

test("a late failure of an older open does not clear a newer one", async () => {
  let rejectOld;
  let n = 0;
  const opener = retryingOpener(() => {
    n++;
    return n === 1 ? new Promise((_, reject) => (rejectOld = reject)) : Promise.resolve("new");
  });
  const old = opener.get();
  opener.reset();
  assert.equal(await opener.get(), "new");
  rejectOld(new Error("old"));
  await assert.rejects(old);
  assert.equal(await opener.get(), "new");
  assert.equal(n, 2);
});

/** A zip holding the given entries, with "__proto_X" renamed to "__proto__" in its headers (fflate cannot write that name). */
function zipWithProtoNames(entries) {
  const bytes = Buffer.from(zipSync(entries, { level: 1 }));
  const from = Buffer.from("__proto_X");
  for (let at = bytes.indexOf(from); at >= 0; at = bytes.indexOf(from, at + 1)) bytes.write("__proto__", at, "latin1");
  return new Uint8Array(bytes);
}

test("zip entries named like Object.prototype members read as themselves, and missing ones as missing", async () => {
  const names = ["constructor", "toString", "hasOwnProperty", "__proto__"];
  const bytes = zipWithProtoNames({ constructor: strToU8("c"), toString: strToU8("t"), hasOwnProperty: strToU8("h"), __proto_X: strToU8("p"), "x.txt": strToU8("x") });
  const a = await open("zip", bytes);
  assert.deepEqual((await a.list()).map((e) => e.path), [...names, "x.txt"]);
  for (const name of names) assert.equal(new TextDecoder().decode(await a.read(name)), name[0] === "_" ? "p" : name[0]);
  const got = [];
  await a.readMany([...names, "x.txt"], (path, data) => {
    got.push([path, new TextDecoder().decode(data)]);
  });
  assert.deepEqual(got, [["constructor", "c"], ["toString", "t"], ["hasOwnProperty", "h"], ["__proto__", "p"], ["x.txt", "x"]]);

  const plain = await open("zip", zipSync({ "x.txt": strToU8("x") }));
  for (const name of names) await assert.rejects(plain.read(name), /is not in the archive/, name);
});

/** zipWithProtoNames, then "N00" renamed to "100": an integer key would sort first in the object. */
function zipWithProtoAnd100(entries) {
  const bytes = Buffer.from(zipWithProtoNames(entries));
  for (let at = bytes.indexOf("N00"); at >= 0; at = bytes.indexOf("N00", at + 1)) bytes.write("100", at, "latin1");
  return new Uint8Array(bytes);
}

test("entries after a __proto__ entry in one batch are read, including length and integer names", async () => {
  // fflate stores "__proto__" as the result's prototype, a Uint8Array. Later
  // names in the same pass then hit its getters (length) or its indices ("100").
  const small = await open("zip", zipWithProtoAnd100({ __proto_X: strToU8("pppp"), N00: strToU8("h"), "x.txt": strToU8("x") }));
  const seen = [];
  const counts = await writeEntries(small, ["__proto__", "100", "x.txt"], async (path) => void seen.push(path));
  assert.deepEqual(seen.sort(), ["100", "__proto__", "x.txt"]);
  assert.deepEqual(counts, { written: 3, tooLarge: 0, tooLargeNames: [], failed: 0 });

  const bytes = zipWithProtoAnd100({
    __proto_X: strToU8("pppp"),
    length: strToU8("L"),
    byteLength: strToU8("B"),
    buffer: strToU8("F"),
    N00: strToU8("h"),
    "x.txt": strToU8("x"),
  });
  const a = await open("zip", bytes);
  assert.deepEqual((await a.list()).map((e) => e.path), ["__proto__", "length", "byteLength", "buffer", "100", "x.txt"]);
  const names = (await a.list()).map((e) => e.path);
  const written = [];
  const result = await writeEntries(a, names, async (path, data) => {
    written.push([path, new TextDecoder().decode(data)]);
  });
  assert.deepEqual(result, { written: names.length, tooLarge: 0, tooLargeNames: [], failed: 0 });
  assert.deepEqual(
    written.sort(),
    [["100", "h"], ["__proto__", "pppp"], ["buffer", "F"], ["byteLength", "B"], ["length", "L"], ["x.txt", "x"]],
  );
});

test("Open and the preview read a .rar entry through bsdtar held to the per-entry limit", standIn, async () => {
  // A stand-in bsdtar alone on PATH (no 7-Zip): lists a.txt and b.bin, 3 bytes each, and gives
  // "abc" for a.txt and 5,000 bytes for b.bin (its listing was wrong).
  const dir = fs.mkdtempSync(path.join(os.tmpdir(), "sve-bsdtar-"));
  const oldPath = process.env.PATH;
  try {
    const bin = path.join(dir, "bin");
    fs.mkdirSync(bin);
    const listing = ["-rw-r--r--  0 u      g           3 Jan  1 00:00 a.txt", "-rw-r--r--  0 u      g           3 Jan  1 00:00 b.bin", ""].join("\n");
    fs.writeFileSync(path.join(dir, "listing.txt"), listing);
    const head = ["/usr/bin/head", "/bin/head", "/usr/sbin/head"].find((p) => fs.existsSync(p));
    const script = [
      "#!/bin/sh",
      'case "$1" in',
      "  --version) exit 0 ;;",
      `  -tvf) cat '${path.join(dir, "listing.txt")}' ;;`,
      `  -xOf) for a in "$@"; do case "$a" in a.txt) printf abc ;; b.bin) ${head} -c 5000 /dev/zero ;; esac; done ;;`,
      "esac",
      "",
    ].join("\n");
    fs.writeFileSync(path.join(bin, "bsdtar"), script, { mode: 0o755 });
    fs.writeFileSync(path.join(bin, "cat"), `#!/bin/sh\nexec ${["/usr/bin/cat", "/bin/cat"].find((p) => fs.existsSync(p))} "$@"\n`, { mode: 0o755 });
    process.env.PATH = bin;
    const a = await openArchive("rar", path.join(dir, "t.rar"), async () => new Uint8Array(), { entryBytes: 4096, totalBytes: 1 << 20 });
    assert.deepEqual((await a.list()).map((e) => e.path), ["a.txt", "b.bin"]);
    assert.equal(Buffer.from(await a.read("a.txt")).toString(), "abc");
    await assert.rejects(a.read("b.bin"), /^Error: b\.bin unpacks to more than .* MB, too large to read here\.$/);
  } finally {
    process.env.PATH = oldPath;
    fs.rmSync(dir, { recursive: true, force: true });
  }
});
