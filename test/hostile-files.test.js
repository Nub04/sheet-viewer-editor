"use strict";
// Small crafted files that used to crash or freeze the extension host (security review
// of 2026-12-06, finding 2). Each test builds the hostile bytes itself, the way the
// review's scripts did, and checks that opening the file ends quickly with a clear
// message or a cut-down view, without building anything the size of the file's claim.
const test = require("node:test");
const assert = require("node:assert/strict");
const fs = require("fs");
const path = require("path");
const { zipSync, unzipSync, strToU8, strFromU8 } = require("fflate");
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

const repo = path.join(__dirname, "..");
const childTmp = fs.mkdtempSync(path.join(require("os").tmpdir(), "sve-hostile-"));
test.after(() => fs.rmSync(childTmp, { recursive: true, force: true }));

/**
 * Runs `run` (the body of an async function that sees `bytes`, and whatever `setup` defined)
 * in a new Node process, and gives what it returned or threw, how long it took and how far
 * that process's peak memory rose while it ran. Peak memory is one high-water mark per
 * process, so in this one it would be shared with every test before. On Linux the child
 * reads VmHWM, the peak of its own memory: getrusage's maxRSS keeps the parent's peak
 * across exec, which hid a 160 MB rise behind an earlier 600 MB one.
 */
function inFreshProcess(bytes, setup, run) {
  const input = path.join(childTmp, `input-${process.hrtime.bigint()}`);
  fs.writeFileSync(input, bytes);
  const script = `
const fs = require("fs");
const { loadTs } = require(${JSON.stringify(path.join(__dirname, "helpers", "bundle.js"))});
${setup}
const bytes = new Uint8Array(fs.readFileSync(${JSON.stringify(input)}));
const peakKb = () => {
  try {
    const m = /VmHWM:\\s+(\\d+) kB/.exec(fs.readFileSync("/proc/self/status", "utf8"));
    if (m) return Number(m[1]);
  } catch {}
  return process.resourceUsage().maxRSS;
};
(async () => {
  const before = peakKb();
  const t = Date.now();
  let result, error;
  try { result = await (async () => { ${run} })(); } catch (e) { error = e instanceof Error ? e.message : String(e); }
  const ms = Date.now() - t;
  process.stdout.write(JSON.stringify({ result, error, ms, grewMb: (peakKb() - before) / 1024 }));
})();`;
  try {
    return JSON.parse(require("child_process").execFileSync(process.execPath, ["-e", script], { cwd: repo, encoding: "utf8", timeout: 120000 }));
  } finally {
    fs.rmSync(input, { force: true });
  }
}
const WORKBOOK = `const wb = require(${JSON.stringify(path.join(repo, "dist", "workbook.js"))});`;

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
  const { error, ms, grewMb } = inFreshProcess(
    bomb,
    'const archive = loadTs("src/preview/archive.ts");',
    'await archive.openArchive("tgz", undefined, async () => bytes); return "opened";',
  );
  assert.match(error ?? "", /unpacks to more than 512 MB, which is larger than the preview limit/);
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
  const { error, ms, grewMb } = inFreshProcess(bytes, WORKBOOK, 'wb.parseModel(bytes, "mat");');
  assert.equal(error, undefined);
  const model = wb.parseModel(bytes, "mat");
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

// ---------------------------------------------------------------------------
// 2e. Shared formulas. Every shared-formula master was tokenized at open, with no length
// limit, and the quoted-sheet-name part of the tokenizer was quadratic on a run of
// apostrophes (357 ms at 40,000 characters, minutes at 1,000,000).
// ---------------------------------------------------------------------------

const formulaText = loadTs("src/sheet/formulaText.ts");

/** A one-sheet .xlsx whose sheet XML is `sheetData`. */
function xlsxWith(sheetData) {
  const head = '<?xml version="1.0"?>';
  const pkgRels = "http://schemas.openxmlformats.org/package/2006/relationships";
  const rel = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
  return zipSync({
    "[Content_Types].xml": strToU8(
      `${head}<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/></Types>`,
    ),
    "_rels/.rels": strToU8(`${head}<Relationships xmlns="${pkgRels}"><Relationship Id="rId1" Type="${rel}/officeDocument" Target="xl/workbook.xml"/></Relationships>`),
    "xl/workbook.xml": strToU8(
      `${head}<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="${rel}"><sheets><sheet name="S" sheetId="1" r:id="rId1"/></sheets></workbook>`,
    ),
    "xl/_rels/workbook.xml.rels": strToU8(`${head}<Relationships xmlns="${pkgRels}"><Relationship Id="rId1" Type="${rel}/worksheet" Target="worksheets/sheet1.xml"/></Relationships>`),
    "xl/worksheets/sheet1.xml": strToU8(`${head}<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">${sheetData}</worksheet>`),
  });
}

const xmlEscape = (t) => t.replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/"/g, "&quot;");

/** A master formula in A1 shared down to A2. */
const sharedPair = (formula) =>
  `<sheetData><row r="1"><c r="A1" t="str"><f t="shared" ref="A1:A2" si="0">${xmlEscape(formula)}</f><v>v</v></c></row>` +
  `<row r="2"><c r="A2" t="str"><f t="shared" si="0"/><v>v</v></c></row></sheetData>`;

test("2e: moving a formula of 200,000 apostrophes takes linear time, not minutes", () => {
  const t = Date.now();
  assert.equal(wb.shiftFormula("'".repeat(200_000), 1, 0).length, 200_000);
  const took = Date.now() - t;
  assert.ok(took < 500, `took ${took} ms`);
  const t2 = Date.now();
  assert.equal(formulaText.tokenizeFormula("'".repeat(1_000_000)).length, 1_000_000);
  assert.ok(Date.now() - t2 < 3000, `1,000,000 apostrophes took ${Date.now() - t2} ms`);
});

test("2e: the review's sheet, a shared-formula master of 200,000 apostrophes, opens at once", () => {
  const bytes = xlsxWith(sharedPair("'".repeat(200_000)));
  const t = Date.now();
  const model = wb.parseModel(bytes, "xlsx");
  const took = Date.now() - t;
  assert.equal(model.sheets[0].cells[1][0].length, 200_001);
  assert.ok(took < 1000, `took ${took} ms`);
});

test("2e: a master longer than Excel's 8,192 characters is not read for its dependents; a real one still is", () => {
  // SheetJS also moves "B1" inside the string literal; the sheet's own reader does not.
  const short = `"B1"&B1&"${"x".repeat(10)}"`;
  assert.ok(short.length <= formulaText.MAX_FORMULA_CHARS);
  assert.equal(wb.parseModel(xlsxWith(sharedPair(short)), "xlsx").sheets[0].cells[1][0], `="B1"&B2&"${"x".repeat(10)}"`);
  const long = `"B1"&B1&"${"x".repeat(9000)}"`;
  assert.ok(long.length > formulaText.MAX_FORMULA_CHARS);
  // Not tokenized: the dependent keeps the text SheetJS gave it.
  const got = wb.parseModel(xlsxWith(sharedPair(long)), "xlsx").sheets[0].cells[1][0];
  assert.equal(got.slice(0, 12), '="B2"&B2&"xx');
  assert.equal(got, `="B2"&B2&"${"x".repeat(9000)}"`, "the rest of the text is as SheetJS gave it");
});

// The tokenizer's pattern before the fix, kept here to show the fix reads every formula the same.
const OLD_KINDS = [
  ["text", String.raw`"(?:[^"]|"")*"`],
  ["struct", String.raw`\[[^[\]]*\]`],
  ["error", String.raw`#(?:NULL!|DIV\/0!|VALUE!|REF!|NAME\?|NUM!|N\/A|GETTING_DATA|SPILL!|CALC!|FIELD!|BLOCKED!|CONNECT!|BUSY!|UNKNOWN!|EXTERNAL!|PYTHON!)`],
  ["sheet", String.raw`'(?:[^']|'')*'!|[\p{L}_][\p{L}\p{N}_.]*!`],
  ["cell", String.raw`\$?[A-Za-z]{1,3}\$?\d+(?![\p{L}\p{N}_.(!\[])`],
  ["func", String.raw`\$?[\p{L}_\\][\p{L}\p{N}_.\\]*\(`],
  ["name", String.raw`\$?[\p{L}_\\][\p{L}\p{N}_.?\\]*`],
  ["number", String.raw`\$?\d+(?:\.\d*)?(?:[Ee][+-]?\d+)?|\.\d+(?:[Ee][+-]?\d+)?`],
  ["space", String.raw`\s+`],
  ["char", String.raw`[\s\S]`],
];
const OLD_TOKEN = new RegExp(OLD_KINDS.map(([, re]) => `(${re})`).join("|"), "giu");
function oldTokenize(formula) {
  const out = [];
  for (const m of formula.matchAll(OLD_TOKEN)) {
    let k = 1;
    while (m[k] === undefined) k++;
    out.push({ kind: OLD_KINDS[k - 1][0], text: m[0] });
  }
  return out;
}

test("2e: the tokenizer reads every formula exactly as the old pattern did", () => {
  const fixed = [
    "'Sheet 1'!A1",
    "'It''s'!B2+'a''b'!C3",
    "''!A1",
    "'''!",
    "''''!",
    "'a'!'b'!",
    "'x'y'!",
    "SUM('My Sheet'!A1:B2)&\"'\"&'Q'!$A$1",
    "'unclosed",
    "'!",
    "'",
    "''",
    "\"a\"\"b\"&'s'!A1",
    "'é😀'!A1",
    "'\ud800'!A1",
    "[Table1[Col]]&'[x]'!A1",
    "'a'''!A1",
    "' '' '' ''!",
  ];
  for (const f of fixed) assert.deepEqual(formulaText.tokenizeFormula(f), oldTokenize(f), JSON.stringify(f));
  // Random formulas over the characters each part of the pattern cares about.
  const alphabet = ["'", "'", "'", "!", "!", '"', "[", "]", "a", "B", "x", "1", "9", "$", " ", "(", "#", ".", "_", "\\", "?", "é", "😀", "\n", ":", "+", "-", "E"];
  let seed = 12345;
  const rand = (n) => {
    seed = (seed * 1103515245 + 12345) % 2147483648;
    return seed % n;
  };
  for (let i = 0; i < 20000; i++) {
    let f = "";
    const len = rand(24);
    for (let j = 0; j < len; j++) f += alphabet[rand(alphabet.length)];
    assert.deepEqual(formulaText.tokenizeFormula(f), oldTokenize(f), JSON.stringify(f));
  }
});

// ---------------------------------------------------------------------------
// 2a. Sheet size. The grid was built from the used range a sheet states: the review's
// 1.4 KB .xlsx, whose <dimension> claims A1:XFD1048576, asked for 17 billion cells.
// ---------------------------------------------------------------------------

const { MAX_SHEET_CELLS } = loadTs("src/sheet/limits.ts");
const sheetEditor = require("./helpers/sheet-provider.js");
test.after(sheetEditor.cleanup);

const gridCells = (sheet) => sheet.cells.reduce((n, row) => n + row.length, 0);
const inline = (ref, text) => `<c r="${ref}" t="inlineStr"><is><t>${text}</t></is></c>`;
/** The review's sheet, with the real cells given as [row number, cell XML] pairs. */
const wholeSheet = (rows = []) => `<dimension ref="A1:XFD1048576"/><sheetData>${rows.map(([r, xml]) => `<row r="${r}">${xml}</row>`).join("")}</sheetData>`;
/** A1 and XFD1048576: real cells in both corners, so the cells there are span the whole sheet. */
const cornerCells = () => xlsxWith(wholeSheet([[1, inline("A1", "first")], [1048576, inline("XFD1048576", "last")]]));
const SHOWN_ROWS = Math.floor(MAX_SHEET_CELLS / 16384);
const NOTICE = /^This sheet is too large to edit here: only the first 1,220 of 1,048,576 rows are shown, because the grid holds at most 20,000,000 cells\. The workbook is read-only, so the rows not shown stay in the file\.$/;
const READ_ONLY = /^This workbook is read-only: its sheet "S" is too large to edit here\. Only part of it is shown, and a save would drop the rest\.$/;
const REFUSED = /^Sheet Editor cannot save this workbook: the sheet "S" is larger than the grid holds and only part of it is shown, so a save would drop the rest\. The file was left unchanged\.$/;

test("2a: the review's .xlsx, 1.4 KB that claims all 17 billion cells and holds none, opens at once as an empty sheet", () => {
  const bytes = xlsxWith(wholeSheet());
  assert.ok(bytes.length < 2000, `${bytes.length} bytes`);
  const { error, ms, grewMb } = inFreshProcess(bytes, WORKBOOK, 'wb.parseModel(bytes, "xlsx");');
  assert.equal(error, undefined);
  assert.ok(ms < 2000, `took ${ms} ms`);
  assert.ok(grewMb < 200, `peak memory grew by ${Math.round(grewMb)} MB`);
  const model = wb.parseModel(bytes, "xlsx");
  const sheet = model.sheets[0];
  assert.equal(gridCells(sheet), 0);
  // No cell is left out, so there is no notice, and it saves.
  assert.equal(sheet.truncated, undefined);
  wb.serializeModel(model);
});

test("2a: a dimension far past the cells a sheet holds shows exactly those cells, and saves as before", () => {
  const bytes = xlsxWith(wholeSheet([[1, inline("A1", "a") + inline("C1", "c")], [3, inline("B3", "b")]]));
  const model = wb.parseModel(bytes, "xlsx");
  const sheet = model.sheets[0];
  assert.deepEqual(sheet.cells, [["a", "", "c"], ["", "", ""], ["", "b", ""]]);
  assert.equal(sheet.truncated, undefined);
  sheet.cells[1][1] = "new";
  const saved = wb.parseModel(wb.serializeModel(model).bytes, "xlsx");
  assert.deepEqual(saved.sheets[0].cells, [["a", "", "c"], ["", "new", ""], ["", "b", ""]]);
});

test("2a: real cells at A1 and XFD1048576 open truncated, with a notice, in bounded time and memory", () => {
  const { result, ms, grewMb } = inFreshProcess(cornerCells(), WORKBOOK, 'const m = wb.parseModel(bytes, "xlsx"); return m.sheets[0].cells.length;');
  assert.equal(result, SHOWN_ROWS);
  // Measured: under 200 ms, and peak memory about 165 MB above the start, nearly all of it
  // the grid's 20,000,000 cells. Before the fix it ran out of memory.
  assert.ok(ms < 5000, `took ${ms} ms`);
  assert.ok(grewMb < 600, `peak memory grew by ${Math.round(grewMb)} MB`);
  const model = wb.parseModel(cornerCells(), "xlsx");
  const sheet = model.sheets[0];
  assert.ok(gridCells(sheet) <= MAX_SHEET_CELLS);
  assert.equal(sheet.cells.length, SHOWN_ROWS);
  assert.equal(sheet.cells[0].length, 16384);
  assert.equal(sheet.cells[0][0], "first");
  assert.match(sheet.truncated, NOTICE);
});

test("2a: a truncated sheet is never saved, saved as another format or backed up as a save", () => {
  const model = wb.parseModel(cornerCells(), "xlsx");
  model.sheets[0].cells[0][1] = "edited";
  assert.throws(() => wb.serializeModel(model), { message: REFUSED });
  assert.throws(() => wb.serializeModel(wb.retarget(model, "ods")), { message: REFUSED });
  assert.throws(() => wb.serializeModel(wb.retarget(model, "csv", 0)), { message: REFUSED });
  // An .xlsx backup holds the original package: restored, the sheet is truncated again and still refused.
  const restored = wb.parseModel(wb.backupBytes(model), "xlsx");
  assert.equal(restored.sheets[0].cells[0][1], "edited");
  assert.match(restored.sheets[0].truncated, NOTICE);
  assert.throws(() => wb.serializeModel(restored), { message: REFUSED });
});

test("2a: a workbook with a truncated sheet is read-only, and one without is not", () => {
  assert.match(wb.readOnlyReason(wb.parseModel(cornerCells(), "xlsx")), READ_ONLY);
  assert.equal(wb.readOnlyReason(wb.parseModel(xlsxWith(wholeSheet([[1, inline("A1", "a")]])), "xlsx")), undefined);
});

test("2a, fix round 1 item 5: in the editor a workbook with a truncated sheet is read-only: it says why, no message the webview sends edits it, and Save leaves the file as it was", async () => {
  sheetEditor.resetFake();
  const bytes = cornerCells();
  const s = await sheetEditor.open(bytes, "big.xlsx");
  assert.ok(
    sheetEditor.fake.warnings.some((w) => !w.modal && w.message.startsWith('"') && /This sheet is too large to edit here: only the first 1,220 of 1,048,576 rows are shown/.test(w.message)),
    JSON.stringify(sheetEditor.fake.warnings.map((w) => w.message)),
  );
  await s.send({ type: "ready" });
  const init = s.posts.filter((m) => m.type === "init").pop();
  assert.match(init.sheets[0].truncated, NOTICE);
  assert.match(init.readOnly, READ_ONLY);
  // Every message the webview posts that would change the workbook, as it sends them.
  for (const msg of [
    { type: "editCell", sheet: 0, row: 0, col: 1, value: "edited" },
    { type: "paste", sheet: 0, row: 0, col: 0, values: [["p", "q"]] },
    { type: "structural", sheet: 0, op: "addRow", index: 0 },
    { type: "structural", sheet: 0, op: "addCol", index: 0 },
    { type: "structural", sheet: 0, op: "delRow", index: 0 },
    { type: "structural", sheet: 0, op: "delCol", index: 0 },
  ]) {
    await s.send(msg);
  }
  assert.equal(s.edits.length, 0, "no edit reached VS Code, so the editor never turns dirty and auto save never runs");
  const sheet = s.doc.model.sheets[0];
  assert.equal(sheet.cells.length, SHOWN_ROWS);
  assert.equal(sheet.cells[0][0], "first");
  assert.equal(sheet.cells[0][1], "");
  // The messages that change nothing still work.
  await s.send({ type: "activeSheet", sheet: 0 });
  assert.equal(s.doc.activeSheet, 0);
  const inits = s.posts.filter((m) => m.type === "init").length;
  await s.send({ type: "ready" });
  assert.equal(s.posts.filter((m) => m.type === "init").length, inits + 1);
  // The save block stays behind it: a save that reaches the document anyway is refused.
  await assert.rejects(s.save(), { message: REFUSED });
  assert.deepEqual(new Uint8Array(fs.readFileSync(s.file)), bytes);
  s.close();
});

test("2a, fix round 1 item 5: a workbook with no truncated sheet still takes edits in the editor", async () => {
  const s = await sheetEditor.open(xlsxWith(wholeSheet([[1, inline("A1", "a")]])), "small.xlsx");
  await s.send({ type: "ready" });
  assert.equal(s.posts.filter((m) => m.type === "init").pop().readOnly, undefined);
  await s.edit(0, 0, 0, "b");
  assert.equal(s.edits.length, 1);
  assert.equal(s.doc.model.sheets[0].cells[0][0], "b");
  s.close();
});

// ---------------------------------------------------------------------------
// Fix round 1, item 4. SheetJS copies a shared formula's master text, shifted, into every
// cell the formula covers while it reads a workbook. One long master shared to many cells
// made a 226 KB file cost 644 MB. Such a workbook is now refused before SheetJS reads it.

const shared = loadTs("src/sheet/sharedFormulas.ts");
const SHARED_REFUSED = /^Sheet Editor cannot open this workbook: its shared formulas would expand to more than 64,000,000 characters of formula text/;
const ZIP_TWO_WAYS = /^This file is damaged: zip readers would find different parts in it\.$/;
const sharedDep = (r) => `<c r="A${r}" t="str"><f t="shared" si="0"/><v>v</v></c>`;
/** Sheet XML: `master` in A1, shared to rows first .. first + count - 1, each cell given by `dependent(r)`. */
function sharedSheet(count, master, dependent = sharedDep, first = 2) {
  const out = [`<row r="1"><c r="A1" t="str"><f t="shared" ref="A1:A${first + count - 1}" si="0">${xmlEscape(master)}</f><v>v</v></c></row>`];
  for (let r = first; r < first + count; r++) out.push(`<row r="${r}">${dependent(r)}</row>`);
  return `<sheetData>${out.join("")}</sheetData>`;
}
/** A master of `length` characters that is all text but one reference. */
const textMaster = (length) => `"${"x".repeat(length - 5)}"&B1`;
/** A master of about `length` characters that is all references ("B1+B1+..."). */
const refsMaster = (length) => Array.from({ length: Math.floor((length + 1) / 3) }, () => "B1").join("+");

test("item 4: the 226 KB workbook whose shared formula SheetJS expanded to 450 million characters (644 MB) is refused before it is read", () => {
  const bytes = xlsxWith(sharedSheet(49999, textMaster(9006)));
  assert.ok(bytes.length < 240 * 1024, `${bytes.length} bytes`);
  const { error, ms, grewMb } = inFreshProcess(bytes, WORKBOOK, 'wb.parseModel(bytes, "xlsx");');
  // Before the fix it opened, after 1.15 s and a 644 MB peak (689 MB in a later run).
  assert.match(error ?? "(opened)", SHARED_REFUSED);
  assert.ok(ms < 1000, `took ${ms} ms`);
  assert.ok(grewMb < 100, `peak memory grew by ${Math.round(grewMb)} MB`);
});

test("item 4: references count at the most a shift can make them, so a short master of references far down is refused too", () => {
  // 8,000 characters, 2,667 references, 3,000 dependents in the last rows: 24 million characters
  // of master text, but each B1 becomes B1048574 and so on. Measured before the fix: 4.4 s and
  // about 520 MB for this one; at 64 million characters of master text, 11.7 s and 1,383 MB.
  const bytes = xlsxWith(sharedSheet(3000, refsMaster(8000), sharedDep, 1048577 - 3000));
  const { error, ms, grewMb } = inFreshProcess(bytes, WORKBOOK, 'wb.parseModel(bytes, "xlsx");');
  assert.match(error ?? "(opened)", SHARED_REFUSED);
  assert.ok(ms < 1000, `took ${ms} ms`);
  assert.ok(grewMb < 100, `peak memory grew by ${Math.round(grewMb)} MB`);
});

test("item 4: the count follows what SheetJS expands: every dependent form, every master form", () => {
  const count = (xml) => shared.sharedFormulaChars(xml);
  const master = (text, attrs = 't="shared" ref="A1:A9" si="0"') => `<c r="A1"><f ${attrs}>${text}</f></c>`;
  const M = "SUM(1,2)"; // no references: 8 characters each time
  // Dependents SheetJS 0.20.3 expands (each checked against XLSX.read): self-closing with
  // t="shared", an empty element with it, self-closing without t (by its si alone), single
  // quotes, and a cell without an r attribute.
  for (const dep of ['<c r="A2"><f t="shared" si="0"/></c>', '<c r="A2"><f t="shared" si="0"></f></c>', '<c r="A2"><f si="0"/></c>', "<c r='A2'><f t='shared' si='0'/></c>", '<c><f t="shared" si="0"/></c>']) {
    assert.equal(count(master(M) + dep + dep + dep), 3 * 8, dep);
  }
  // Counted too, though SheetJS does not expand them: a prefixed element, an empty one without t.
  for (const dep of ['<x:c r="A2"><x:f t="shared" si="0"/></x:c>', '<c r="A2"><f si="0"></f></c>']) {
    assert.equal(count(master(M) + dep), 8, dep);
  }
  // A master needs text and t="shared" in double quotes (SheetJS's test); ref is not needed. The longest master
  // of an si counts for each of its dependents, whatever the order.
  const dep = '<c r="A2"><f t="shared" si="0"/></c>';
  assert.equal(count(master(M, 't="shared" si="0"') + dep), 8);
  assert.equal(count(master(M, 'si="0"') + dep), 0);
  assert.equal(count(master(M, "t='shared' si='0'") + dep), 0);
  assert.equal(count(dep + master(M) + master("SUM(1,2,3,4)") + dep), 2 * 12);
  // Each si has its own master; a dependent of an si with no master costs nothing.
  assert.equal(count(master(M) + master("SUM(1)", 't="shared" ref="B1:B9" si="1"') + dep + '<c r="B2"><f t="shared" si="1"/></c>' + '<c r="C2"><f t="shared" si="7"/></c>'), 8 + 6);
  // Each reference counts 9 more characters: a shift can take A1 to AVLG2097152.
  assert.equal(count(master("A1+$B$2") + dep), 7 + 2 * 9);
  // Entities and _xHHHH_ escapes are decoded as SheetJS decodes them before it shifts.
  // "&#65;1+_x0041_1" reads as A1+A1: 5 characters and two references, at least.
  assert.ok(count(master("&#65;1+_x0041_1") + dep) >= 5 + 2 * 9);
  // A master in CDATA counts its whole text.
  assert.equal(count(master("<![CDATA[SUM(1,2)]]>") + dep), "<![CDATA[SUM(1,2)]]>".length);
});

test("item 4: the count takes linear time, even for formula elements that never close", async () => {
  const xml = '<c r="A1"><f t="shared" si="0">'.repeat(100000) + '<f t="shared" si="0"/>'.repeat(100000);
  const ms = await timed(() => shared.sharedFormulaChars(xml));
  assert.ok(ms < 1000, `took ${ms} ms`);
});

test("item 4: SheetJS's other dependent forms, sheets under other names and several sheets add up to the same refusal", () => {
  const over = 7200; // dependents of a 9,006-character master: 64.9 million characters
  // Dependents without t="shared".
  assert.throws(() => wb.parseModel(xlsxWith(sharedSheet(over, textMaster(9006), (r) => `<c r="A${r}" t="str"><f si="0"/><v>v</v></c>`)), "xlsx"), { message: SHARED_REFUSED });
  // The sheet stored under a name that is not a sheet's: SheetJS reads it through the workbook's relationships.
  const parts = unzipSync(xlsxWith(sharedSheet(over, textMaster(9006))));
  parts["xl/data/table.dat"] = parts["xl/worksheets/sheet1.xml"];
  delete parts["xl/worksheets/sheet1.xml"];
  parts["xl/_rels/workbook.xml.rels"] = strToU8(strFromU8(parts["xl/_rels/workbook.xml.rels"]).replace("worksheets/sheet1.xml", "data/table.dat"));
  assert.throws(() => wb.parseModel(zipSync(parts), "xlsx"), { message: SHARED_REFUSED });
  // Two sheets of 36 million characters each.
  const two = unzipSync(xlsxWith(sharedSheet(4000, textMaster(9006))));
  two["xl/worksheets/sheet2.xml"] = two["xl/worksheets/sheet1.xml"];
  two["xl/workbook.xml"] = strToU8(strFromU8(two["xl/workbook.xml"]).replace("</sheets>", '<sheet name="T" sheetId="2" r:id="rId2"/></sheets>'));
  two["xl/_rels/workbook.xml.rels"] = strToU8(
    strFromU8(two["xl/_rels/workbook.xml.rels"]).replace("</Relationships>", '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet2.xml"/></Relationships>'),
  );
  assert.throws(() => wb.parseModel(zipSync(two), "xlsx"), { message: SHARED_REFUSED });
  // The same in an .xlsm.
  assert.throws(() => wb.parseModel(xlsxWith(sharedSheet(over, textMaster(9006))), "xlsm"), { message: SHARED_REFUSED });
});

test("item 4: a part whose declared size is not its real size, or over 512 MB, is refused before it is read", () => {
  const bytes = new Uint8Array(xlsxWith(sharedSheet(10, "SUM(1)")));
  const name = strToU8("xl/worksheets/sheet1.xml");
  const view = new DataView(bytes.buffer);
  const record = () => {
    for (let i = 0; i + 46 + name.length <= bytes.length; i++) {
      if (view.getUint32(i, true) === 0x02014b50 && view.getUint16(i + 28, true) === name.length && name.every((b, k) => bytes[i + 46 + k] === b)) return i;
    }
    throw new Error("no record");
  };
  const at = record();
  const local = view.getUint32(at + 42, true);
  const real = view.getUint32(at + 24, true);
  // The size in the directory record, and in the local header unless `directoryOnly`.
  const declare = (size, directoryOnly = false) => {
    view.setUint32(at + 24, size, true);
    if (!directoryOnly) view.setUint32(local + 22, size, true);
  };
  // Declared smaller than its data: fflate would cut it there and miss the dependents after.
  declare(real - 40);
  assert.throws(() => wb.parseModel(bytes, "xlsx"), { message: /^This file is damaged: one of its parts does not hold the size its zip entry declares\.$/ });
  declare(600 * 1024 * 1024);
  assert.throws(() => wb.parseModel(bytes, "xlsx"), { message: /^Sheet Editor cannot open this workbook: one of its parts unpacks to more than 512 MB\.$/ });
  // In the directory record only: SheetJS would cut the part at the local header's size instead.
  declare(real);
  declare(real - 40, true);
  assert.throws(() => wb.parseModel(bytes, "xlsx"), { message: ZIP_TWO_WAYS });
});

test("item 4: ordinary workbooks with shared formulas open as before", () => {
  // 2,000 rows of one shared formula: the dependents read as SheetJS gives them.
  const model = wb.parseModel(xlsxWith(sharedSheet(1999, "B1*2+C1", (r) => `<c r="A${r}"><f t="shared" si="0"/><v>1</v></c>`)), "xlsx");
  const cells = model.sheets[0].cells;
  assert.equal(cells.length, 2000);
  assert.equal(cells[1][0], "=B2*2+C2");
  assert.equal(cells[1999][0], "=B2000*2+C2000");
  // Just under the limit, with the costliest kind of master (references, far down), it opens.
  const per = 8000 + 9 * 2667;
  const under = Math.floor(64_000_000 / per);
  assert.ok(shared.sharedFormulaChars(sharedSheet(under, refsMaster(8000), sharedDep, 1048577 - under)) <= 64_000_000);
  const { error, ms, grewMb } = inFreshProcess(xlsxWith(sharedSheet(under, refsMaster(8000), sharedDep, 1048577 - under)), WORKBOOK, 'return wb.parseModel(bytes, "xlsx").sheets[0].cells.length;');
  assert.equal(error, undefined);
  // Measured: see the comment on MAX_SHARED_FORMULA_CHARS.
  assert.ok(ms < 10000, `took ${ms} ms`);
  assert.ok(grewMb < 700, `peak memory grew by ${Math.round(grewMb)} MB`);
});

// ---------------------------------------------------------------------------
// Fix round 1, item 4, the zip. The scan reads the zip as fflate does, but SheetJS has its own
// zip reader: it takes the last end record signature down to the file's last 4 bytes, ignores
// zip64 records, and reads each entry's method, and a stored entry's size, from its local
// header. A workbook those two read differently is refused, so the scan sees what SheetJS reads.

const { rawEntries, endRecord, zip64Tail, extraField, u64s, writeZip } = require("./helpers/zip-writer.js");
const REFUSED_ANY = new RegExp(`${SHARED_REFUSED.source}|${ZIP_TWO_WAYS.source}`);
const SHEET_PART = "xl/worksheets/sheet1.xml";
const hostileParts = () => unzipSync(xlsxWith(sharedSheet(49999, textMaster(9006))));
const cleanParts = () => unzipSync(xlsxWith(wholeSheet([[1, inline("A1", "a")]])));
/** Deflated entries for `parts`; `change[name](raw, data)` gives the fields to replace. */
function entriesOf(parts, change = {}) {
  return Object.entries(parts).map(([name, raw]) => {
    const data = Z.deflateRawSync(raw);
    return { name, data, method: 8, local: [data.length, raw.length], cd: [data.length, raw.length], ...(change[name]?.(Buffer.from(raw), data) ?? {}) };
  });
}
const zipOf = (entries, comment) => {
  const z = rawEntries(entries);
  return Buffer.concat([z.body, endRecord(z, comment)]);
};
/** `zip` (from rawEntries) placed `delta` bytes into a file: each local header offset moved. */
function moved(zip, delta) {
  const body = Buffer.from(zip.body);
  for (let o = zip.cdOff, i = 0; i < zip.count; i++) {
    body.writeUInt32LE(body.readUInt32LE(o + 42) + delta, o + 42);
    o += 46 + body.readUInt16LE(o + 28) + body.readUInt16LE(o + 30) + body.readUInt16LE(o + 32);
  }
  return { ...zip, body, cdOff: zip.cdOff + delta };
}
/** A signed data descriptor. */
function descriptor(compressed, original) {
  const d = Buffer.alloc(16);
  d.writeUInt32LE(0x08074b50, 0);
  d.writeUInt32LE(compressed, 8);
  d.writeUInt32LE(original, 12);
  return d;
}
function refusedFresh(bytes, what) {
  const { error, ms, grewMb } = inFreshProcess(bytes, WORKBOOK, 'wb.parseModel(bytes, "xlsx");');
  assert.match(error ?? "(opened)", REFUSED_ANY, what);
  assert.ok(ms < 1000, `${what}: took ${ms} ms`);
  assert.ok(grewMb < 100, `${what}: peak memory grew by ${Math.round(grewMb)} MB`);
}

test("item 4, zip: two directories, the hostile sheet behind the 32-bit end record and a clean one behind a zip64 locator, is refused in either order", () => {
  const twoDirectories = (first, second) => {
    const a = rawEntries(entriesOf(first));
    const b = moved(rawEntries(entriesOf(second)), a.body.length);
    return Buffer.concat([a.body, b.body, zip64Tail(b, a.body.length + b.body.length), endRecord(a)]);
  };
  // fflate follows the locator and reads the clean one; SheetJS ignores it and reads the other.
  refusedFresh(twoDirectories(hostileParts(), cleanParts()), "hostile behind the end record");
  refusedFresh(twoDirectories(cleanParts(), hostileParts()), "hostile behind the zip64 locator");
});

test("item 4, zip: an end record signature in the last bytes of the comment, which only SheetJS finds, is refused", () => {
  const a = rawEntries(entriesOf(hostileParts()));
  const b = moved(rawEntries(entriesOf(cleanParts())), a.body.length);
  // The 20 bytes of an end record that SheetJS reads (never the comment length), as the comment.
  refusedFresh(Buffer.concat([a.body, b.body, endRecord(b, endRecord(a).subarray(0, 20))]), "end record in the comment");
});

test("item 4, zip: a sheet the directory calls stored but its local header deflated is refused", () => {
  // fflate reads the compressed bytes as they are; SheetJS inflates them. The signed data
  // descriptor repeats the directory's sizes, so SheetJS finds nothing to complain about.
  const bytes = zipOf(
    entriesOf(hostileParts(), {
      [SHEET_PART]: (raw, data) => ({ flags: 8, cdMethod: 0, local: [0, 0], cd: [data.length, data.length], after: descriptor(data.length, data.length) }),
    }),
  );
  refusedFresh(bytes, "stored in the directory, deflated in the local header");
});

test("item 4, zip: a stored sheet whose local header, or a zip64 field fflate skips, gives SheetJS more bytes than the directory gives fflate, is refused", () => {
  const n = 20; // the first 20 bytes of the sheet hold no formula
  const longerLocal = zipOf(
    entriesOf(hostileParts(), {
      [SHEET_PART]: (raw) => ({ data: raw, method: 0, flags: 8, local: [raw.length, raw.length], cd: [n, n], after: descriptor(n, n) }),
    }),
  );
  refusedFresh(longerLocal, "larger size in the local header");
  // Without a zip64 record fflate never reads zip64 fields; SheetJS reads them whenever they are there.
  const zip64Field = zipOf(
    entriesOf(hostileParts(), {
      [SHEET_PART]: (raw) => ({
        data: raw,
        method: 0,
        local: [n, n],
        cd: [n, n],
        cdExtra: extraField(1, u64s([raw.length, raw.length])),
        localExtra: extraField(0x5455, Buffer.from([1, 0, 0, 0, 0])),
      }),
    }),
  );
  refusedFresh(zip64Field, "zip64 field in a zip without zip64");
});

test("item 4, zip: a sheet in UTF-16, which SheetJS decodes by its byte order mark, is counted too", () => {
  const text = strFromU8(hostileParts()[SHEET_PART]);
  const le = Buffer.from(text, "utf16le");
  const be = Buffer.from(le).swap16();
  for (const [what, sheet] of [
    ["UTF-16LE", Buffer.concat([Buffer.from([0xff, 0xfe]), le])],
    ["UTF-16BE", Buffer.concat([Buffer.from([0xfe, 0xff]), be])],
    // SheetJS reads a Buffer as UTF-16BE when its second and third bytes are FE FF; a part it
    // holds as another array type, when its first two are. In Node the first form opened at
    // 0.6 GB; the second, read the other way, showed no rows. Both are counted.
    ["UTF-16BE from the second byte", Buffer.concat([Buffer.from([0x20, 0xfe, 0xff, 0xfe]), be])],
  ]) {
    const parts = hostileParts();
    parts[SHEET_PART] = sheet;
    refusedFresh(zipSync(parts), what);
  }
});

test("item 4, zip: workbooks that ordinary zip writers produce still open", async () => {
  const sheet = sharedSheet(9, "B1*2", (r) => `<c r="A${r}"><f t="shared" si="0"/><v>1</v></c>`);
  const parts = Object.entries(unzipSync(xlsxWith(sheet)));
  const opens = (bytes, what) => {
    let cells;
    assert.doesNotThrow(() => (cells = wb.parseModel(new Uint8Array(bytes), "xlsx").sheets[0].cells), what);
    assert.equal(cells[9][0], "=B10*2", what);
  };
  opens(xlsxWith(sheet), "fflate, deflated");
  opens(zipSync(Object.fromEntries(parts), { level: 0 }), "fflate, stored");
  for (const descriptor of ["signed", "bare"]) opens(writeZip(parts, { descriptor }), `deflated with ${descriptor} data descriptors`);
  opens(writeZip(parts, { zip64: "equal" }), "zip64 record and locator that repeat the 32-bit values");
  opens(writeZip(parts, { extras: true, comment: "a comment" }), "timestamp fields and an archive comment");
  opens(writeZip(parts, { order: parts.map((_, i) => parts.length - 1 - i) }), "directory order unlike the entry order");
  opens(writeZip(parts, { stored: true }), "stored, written field by field");
  const JSZip = require("jszip");
  for (const streamFiles of [false, true]) {
    const zip = new JSZip();
    for (const [name, data] of parts) zip.file(name, data);
    opens(await zip.generateAsync({ type: "uint8array", compression: "DEFLATE", streamFiles }), `jszip, streamFiles ${streamFiles}`);
  }
});

test("item 4, zip: the layouts refused that SheetJS could not read before either", () => {
  const XLSX = require("xlsx");
  const parts = Object.entries(unzipSync(xlsxWith(wholeSheet([[1, inline("A1", "a")]]))));
  for (const [what, bytes] of [
    // SheetJS takes the 0xFFFFFFFF directory offset as it is.
    ["zip64 with 0xFFFF / 0xFFFFFFFF in the end record", writeZip(parts, { zip64: "sentinel" })],
    // SheetJS reads a stored entry's size from its local header, which is 0 here.
    ["stored entries with data descriptors", writeZip(parts, { stored: true, descriptor: "signed" })],
  ]) {
    assert.throws(() => XLSX.read(new Uint8Array(bytes), { type: "array" }), undefined, `SheetJS reads ${what}`);
    assert.throws(() => wb.parseModel(new Uint8Array(bytes), "xlsx"), { message: ZIP_TWO_WAYS }, what);
  }
});

module.exports = { zip64CountBomb, timed };
