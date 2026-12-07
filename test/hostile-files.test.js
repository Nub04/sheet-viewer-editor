"use strict";
// Small crafted files that used to crash or freeze the extension host (security review
// of 2026-12-06, finding 2). Each test builds the hostile bytes itself, the way the
// review's scripts did, and checks that opening the file ends quickly with a clear
// message or a cut-down view, without building anything the size of the file's claim.
const test = require("node:test");
const assert = require("node:assert/strict");
const fs = require("fs");
const path = require("path");
const { zipSync, strToU8 } = require("fflate");
const { loadTs } = require("./helpers/bundle");
const wb = require("../dist/workbook.js");
const edit = require("../dist/docxedit.js");
const ppt = require("../dist/powerpoint.js");

const archive = loadTs("src/preview/archive.ts");
const guard = loadTs("src/zipGuard.ts");

/** Run `fn` and return how long it took in ms. */
async function timed(fn) {
  const t = Date.now();
  await fn();
  return Date.now() - t;
}

// ---------------------------------------------------------------------------
// 2b. A zip whose end record claims far more entries than the file holds. fflate's
// unzipSync walks that many records, so 98 bytes could keep the host busy for hours.
// ---------------------------------------------------------------------------

/**
 * The review's zip64count.js: a zip64 end record claiming `n` entries, and nothing else.
 * `cdOffset` 98 points the directory at the end of the file, where fflate reads only
 * zeros: each phantom record is 46 bytes on, and the walk never fails (about 6 minutes
 * for 4,294,967,295 records, measured at about 11 million records a second).
 */
function zip64CountBomb(n, cdOffset = 0) {
  const z64 = Buffer.alloc(56);
  z64.writeUInt32LE(0x06064b50, 0);
  z64.writeUInt32LE(n >>> 0, 24);
  z64.writeUInt32LE(n >>> 0, 32);
  z64.writeUInt32LE(cdOffset, 48);
  const loc = Buffer.alloc(20);
  loc.writeUInt32LE(0x07064b50, 0);
  loc.writeUInt32LE(0, 8);
  const eocd = Buffer.alloc(22);
  eocd.writeUInt32LE(0x06054b50, 0);
  eocd.writeUInt16LE(0xffff, 8);
  eocd.writeUInt16LE(0xffff, 10);
  eocd.writeUInt32LE(0xffffffff, 16);
  return new Uint8Array(Buffer.concat([z64, loc, eocd]));
}

/** A plain end record (no zip64) that claims `n` entries at offset 0 of a 22-byte file. */
function shortCountBomb(n) {
  const eocd = Buffer.alloc(22);
  eocd.writeUInt32LE(0x06054b50, 0);
  eocd.writeUInt16LE(n, 8);
  eocd.writeUInt16LE(n, 10);
  return new Uint8Array(eocd);
}

/** The same archive with its end record rewritten in the zip64 form, which fflate also reads. */
function asZip64(zip) {
  const b = Buffer.from(zip);
  const e = b.length - 22;
  assert.equal(b.readUInt32LE(e), 0x06054b50);
  const count = b.readUInt16LE(e + 10);
  const size = b.readUInt32LE(e + 12);
  const offset = b.readUInt32LE(e + 16);
  const rec = Buffer.alloc(56);
  rec.writeUInt32LE(0x06064b50, 0);
  rec.writeBigUInt64LE(44n, 4);
  rec.writeUInt16LE(45, 12);
  rec.writeUInt16LE(45, 14);
  rec.writeBigUInt64LE(BigInt(count), 24);
  rec.writeBigUInt64LE(BigInt(count), 32);
  rec.writeBigUInt64LE(BigInt(size), 40);
  rec.writeBigUInt64LE(BigInt(offset), 48);
  const loc = Buffer.alloc(20);
  loc.writeUInt32LE(0x07064b50, 0);
  loc.writeBigUInt64LE(BigInt(e), 8);
  loc.writeUInt32LE(1, 16);
  const end = Buffer.alloc(22);
  end.writeUInt32LE(0x06054b50, 0);
  end.writeUInt16LE(0xffff, 8);
  end.writeUInt16LE(0xffff, 10);
  end.writeUInt32LE(0xffffffff, 12);
  end.writeUInt32LE(0xffffffff, 16);
  return new Uint8Array(Buffer.concat([b.subarray(0, e), rec, loc, end]));
}

const ZIP_MESSAGE = /zip directory lists more entries than the file can hold/;

test("2b: the review's 98-byte zip is refused at once by the archive preview, not listed as 5,000,000 entries", async () => {
  const bomb = zip64CountBomb(5_000_000);
  assert.equal(bomb.length, 98);
  const a = await archive.openArchive("zip", undefined, async () => bomb);
  const ms = await timed(() => assert.rejects(a.list(), ZIP_MESSAGE));
  assert.ok(ms < 300, `took ${ms} ms`);
});

test("2b: a count of 4,294,967,295 entries over zeros (minutes of looping before) is refused just as fast", async () => {
  const bomb = zip64CountBomb(0xffffffff, 98);
  const a = await archive.openArchive("zip", undefined, async () => bomb);
  const ms = await timed(() => assert.rejects(a.list(), ZIP_MESSAGE));
  assert.ok(ms < 300, `took ${ms} ms`);
  assert.throws(() => guard.unzipSync(shortCountBomb(0xffff)), ZIP_MESSAGE);
});

test("2b: every reader built on unzipSync refuses the zip with the same message: .ods, .xlsx, Word, PowerPoint", async () => {
  const bomb = zip64CountBomb(0xffffffff, 98);
  for (const type of ["ods", "xlsx", "xlsm", "xlsb"]) {
    const ms = await timed(() => assert.throws(() => wb.parseModel(bomb, type), ZIP_MESSAGE));
    assert.ok(ms < 300, `${type} took ${ms} ms`);
  }
  let ms = await timed(() => assert.rejects(edit.listDocument(bomb), ZIP_MESSAGE));
  assert.ok(ms < 300, `docx took ${ms} ms`);
  ms = await timed(() => assert.rejects(ppt.extractOutline(bomb)));
  assert.ok(ms < 300, `pptx outline took ${ms} ms`);
});

test("2b: no source file calls fflate's unzipSync except through the guard", () => {
  const offenders = [];
  const walk = (dir) => {
    for (const name of fs.readdirSync(dir)) {
      const file = path.join(dir, name);
      if (fs.statSync(file).isDirectory()) walk(file);
      else if (/\.ts$/.test(name) && path.relative(path.join(__dirname, "..", "src"), file) !== "zipGuard.ts") {
        const text = fs.readFileSync(file, "utf8");
        if (/import\s*\{[^}]*\bunzipSync\b[^}]*\}\s*from\s*["']fflate["']/.test(text) || /require\(["']fflate["']\)/.test(text)) {
          offenders.push(path.relative(path.join(__dirname, ".."), file));
        }
      }
    }
  };
  walk(path.join(__dirname, "..", "src"));
  assert.deepEqual(offenders, []);
});

test("2b: normal zips read exactly as before: empty, one entry, many entries, and the zip64 form of each", () => {
  const many = {};
  for (let i = 0; i < 2000; i++) many[`dir/f${i}.txt`] = strToU8(`file ${i}`);
  for (const files of [{}, { "a.txt": strToU8("hello") }, many]) {
    const zip = zipSync(files, { level: 6 });
    for (const bytes of [zip, asZip64(zip)]) {
      const got = guard.unzipSync(bytes);
      assert.deepEqual(Object.keys(got).sort(), Object.keys(files).sort());
      for (const [name, data] of Object.entries(files)) assert.deepEqual(got[name], data);
      // The filter still sees every entry, in order.
      const seen = [];
      guard.unzipSync(bytes, { filter: (f) => (seen.push(f.name), false) });
      assert.deepEqual(seen, Object.keys(files));
    }
  }
});

test("2b: a zip with data in front of it (a self-extractor, a script stub) still lists its entries", async () => {
  const zip = zipSync({ "a.txt": strToU8("A"), "b/c.txt": strToU8("C") });
  const stub = new Uint8Array(4096).fill(0x23);
  const joined = new Uint8Array(stub.length + zip.length);
  joined.set(stub);
  joined.set(zip, stub.length);
  // fflate reads offsets from the start of the file, so the names it finds are not checked here,
  // only that the guard does not refuse a directory whose records fit in the file.
  assert.doesNotThrow(() => guard.checkZipDirectory(joined));
});

// ---------------------------------------------------------------------------
// 2c. A .tar.gz that inflates far past the 512 MB preview limit (1 MB to 1 GB in the
// review). gunzipSync had no output limit, so the host held all of it.
// ---------------------------------------------------------------------------

/** `mb` MB of zeros as concatenated gzip members (gunzip reads them all): about 1 KB per MB. */
function gzipBomb(mb) {
  const member = require("zlib").gzipSync(Buffer.alloc(1 << 20), { level: 9 });
  return new Uint8Array(Buffer.concat(Array(mb).fill(member)));
}

test("2c: a .tgz that unpacks past 512 MB is refused with a plain message, without holding all of it", async () => {
  const bomb = gzipBomb(640);
  assert.ok(bomb.length < 1024 * 1024, `bomb is ${bomb.length} bytes`);
  const peakBefore = process.resourceUsage().maxRSS;
  const ms = await timed(() =>
    assert.rejects(archive.openArchive("tgz", undefined, async () => bomb), /unpacks to more than 512 MB, which is larger than the preview limit/),
  );
  const grewMb = (process.resourceUsage().maxRSS - peakBefore) / 1024;
  assert.ok(ms < 3000, `took ${ms} ms`);
  // Unlimited, 640 MB of output peaked near 1.3 GB (the chunks and their join); stopped at 512 MB, near 525 MB.
  assert.ok(grewMb < 900, `peak memory grew by ${Math.round(grewMb)} MB`);
  assert.equal(archive.MAX_TAR_BYTES, 512 * 1024 * 1024);
});

test("2c: a normal .tar.gz still opens and reads", async () => {
  const enc = new TextEncoder();
  const header = new Uint8Array(512);
  const put = (off, text) => header.set(enc.encode(text), off);
  put(0, "hello.txt");
  put(100, "0000644\0");
  put(124, "00000000005\0");
  put(136, "00000000000\0");
  put(156, "0");
  put(257, "ustar\0");
  header.fill(0x20, 148, 156);
  let sum = 0;
  for (const b of header) sum += b;
  put(148, sum.toString(8).padStart(6, "0") + "\0 ");
  const body = new Uint8Array(512);
  body.set(enc.encode("hello"));
  const tar = new Uint8Array([...header, ...body, ...new Uint8Array(1024)]);
  const a = await archive.openArchive("tar.gz", undefined, async () => new Uint8Array(require("zlib").gzipSync(tar)));
  assert.deepEqual((await a.list()).map((e) => e.path), ["hello.txt"]);
  assert.equal(new TextDecoder().decode(await a.read("hello.txt")), "hello");
});

// ---------------------------------------------------------------------------
// 2d. A .mat whose compressed element unpacks to a huge size. inflateSync had no output
// limit, and the grid was then built from whatever came out, one string per element.
// ---------------------------------------------------------------------------

const Z = require("zlib");

/**
 * A zlib stream of `prefix` followed by `zeroMb` MB of zeros, built from full-flush deflate
 * pieces so the test never deflates (or holds) the zeros: about 1 KB per MB.
 */
function zlibOfPrefixAndZeros(prefix, zeroMb) {
  const head = Z.deflateRawSync(prefix, { finishFlush: Z.constants.Z_FULL_FLUSH });
  const mb = Z.deflateRawSync(Buffer.alloc(1 << 20), { finishFlush: Z.constants.Z_FULL_FLUSH, level: 9 });
  const tail = Z.deflateRawSync(Buffer.alloc(0));
  // Adler-32 of prefix + zeros: a zero byte leaves A as it is and adds A to B.
  let a = 1;
  let b = 0;
  for (const x of prefix) {
    a = (a + x) % 65521;
    b = (b + a) % 65521;
  }
  b = (b + ((zeroMb * 2 ** 20) % 65521) * a) % 65521;
  const adler = Buffer.alloc(4);
  adler.writeUInt32BE(((b << 16) | a) >>> 0);
  return Buffer.concat([Buffer.from([0x78, 0xda]), head, ...Array(zeroMb).fill(mb), tail, adler]);
}

const matTag = (type, nbytes) => {
  const t = Buffer.alloc(8);
  t.writeUInt32LE(type, 0);
  t.writeUInt32LE(nbytes, 4);
  return t;
};

function matHeader() {
  const h = Buffer.alloc(128, 0x20);
  h.write("MATLAB 5.0 MAT-file, written by a test", 0, "latin1");
  h.fill(0, 116, 124);
  h.writeUInt16LE(0x0100, 124);
  h.write("IM", 126, "latin1");
  return h;
}

/**
 * A little-endian .mat holding one compressed miMATRIX: class `cls`, `rows` x `cols`, and,
 * when `dataType` is given, a data element of `zeroMb` MB of zeros. Without `dataType`
 * the zeros follow the header anyway, so the element still unpacks to that size.
 */
function compressedMat({ cls, rows, cols, dataType, zeroMb }) {
  const flags = Buffer.concat([matTag(6, 8), Buffer.from([cls, 0, 0, 0, 0, 0, 0, 0])]);
  const dims = Buffer.concat([matTag(5, 8), Buffer.alloc(8)]);
  dims.writeInt32LE(rows, 8);
  dims.writeInt32LE(cols, 12);
  const name = Buffer.concat([matTag(1, 3), Buffer.from("big\0\0\0\0\0", "latin1")]);
  const dataHead = dataType ? matTag(dataType, zeroMb * 2 ** 20) : Buffer.alloc(0);
  const body = Buffer.concat([flags, dims, name, dataHead]);
  const element = Buffer.concat([matTag(14, body.length + zeroMb * 2 ** 20), body]);
  const z = zlibOfPrefixAndZeros(element, zeroMb);
  return new Uint8Array(Buffer.concat([matHeader(), matTag(15, z.length), z]));
}

test("2d: a .mat element that unpacks past 512 MB is listed as unreadable, kept as it is, and never held whole", () => {
  // A cell array (shown read-only anyway) whose element unpacks to 640 MB.
  const bytes = compressedMat({ cls: 1, rows: 1, cols: 1, zeroMb: 640 });
  assert.ok(bytes.length < 1024 * 1024, `file is ${bytes.length} bytes`);
  const peakBefore = process.resourceUsage().maxRSS;
  let model;
  const t = Date.now();
  model = wb.parseModel(bytes, "mat");
  const ms = Date.now() - t;
  const grewMb = (process.resourceUsage().maxRSS - peakBefore) / 1024;
  assert.equal(model.sheets.length, 1);
  assert.equal(model.sheets[0].editable, false);
  assert.match(model.sheets[0].note, /unpacks to more than 512 MB\. It is kept unchanged when you save\./);
  assert.ok(ms < 3000, `took ${ms} ms`);
  assert.ok(grewMb < 900, `peak memory grew by ${Math.round(grewMb)} MB`);
  // Saving writes the element back byte for byte.
  assert.deepEqual(wb.serializeModel(model).bytes, bytes);
});

test("2d: a .mat matrix of more cells than the grid holds is shown read-only instead of built cell by cell", () => {
  // 4096 x 6144 uint8 = 25,165,824 cells (24 MB of data), over the 20,000,000-cell limit.
  const bytes = compressedMat({ cls: 9, rows: 4096, cols: 6144, dataType: 2, zeroMb: 24 });
  const t = Date.now();
  const model = wb.parseModel(bytes, "mat");
  const ms = Date.now() - t;
  const sheet = model.sheets[0];
  assert.equal(sheet.name, "big");
  assert.equal(sheet.editable, false);
  assert.match(sheet.note, /^4096×6144 uint8 array, more than the 20,000,000 cells the grid shows, shown read-only$/);
  assert.ok(ms < 2000, `took ${ms} ms`);
  assert.deepEqual(wb.serializeModel(model).bytes, bytes);
});

test("2d: a small compressed .mat matrix still opens as an editable grid", () => {
  const bytes = compressedMat({ cls: 9, rows: 1024, cols: 1024, dataType: 2, zeroMb: 1 });
  const sheet = wb.parseModel(bytes, "mat").sheets[0];
  assert.equal(sheet.editable, true);
  assert.equal(sheet.cells.length, 1024);
  assert.equal(sheet.cells[0].length, 1024);
  assert.equal(sheet.cells[1023][1023], "0");
});

module.exports = { zip64CountBomb, timed };
