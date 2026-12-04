"use strict";
// Zip writes: Word saves (src/docx/zip.ts replaceEntries, and the rebuild
// fallback) and .xlsx patches (src/sheet/zipPackage.ts). Every saved archive is checked entry by entry
// (local header against central record, CRC and size against the inflated
// data) by the reader below, and then opened with Python's zipfile.
// The CRC fallback for hosts without zlib.crc32 (Node before 20.15 / 22.2;
// package.json allows VS Code ^1.75, whose Node is older) is compared
// against the native one.
const test = require("node:test");
const assert = require("node:assert/strict");
const fs = require("fs");
const os = require("os");
const path = require("path");
const zlib = require("zlib");
const { execFileSync } = require("child_process");
const { zipSync, strToU8 } = require("fflate");
const { loadTs } = require("./helpers/bundle.js");
const { para, run, buildDocx } = require("./docx-fixtures.js");
const fx = require("./xlsx-fixtures.js");

const edit = require("../dist/docxedit.js");
const wb = require("../dist/workbook.js");

const tmp = fs.mkdtempSync(path.join(os.tmpdir(), "sve-zip-save-"));
test.after(() => fs.rmSync(tmp, { recursive: true, force: true }));

// ------------------------------------------------------------ independent checks

/** Bitwise CRC-32, as slow and obvious as possible. */
function slowCrc(data) {
  let c = 0xffffffff;
  for (const b of data) {
    c ^= b;
    for (let k = 0; k < 8; k++) c = c & 1 ? (c >>> 1) ^ 0xedb88320 : c >>> 1;
  }
  return (c ^ 0xffffffff) >>> 0;
}

/** Walk the central directory; check each local header, CRC and sizes. Returns entry names. */
function verifyZip(bytes) {
  const v = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
  let end = -1;
  for (let i = bytes.length - 22; i >= 0; i--) if (v.getUint32(i, true) === 0x06054b50) { end = i; break; }
  assert.ok(end >= 0, "no end of central directory");
  const count = v.getUint16(end + 10, true);
  const cdSize = v.getUint32(end + 12, true);
  const cdOffset = v.getUint32(end + 16, true);
  assert.equal(cdOffset + cdSize, end, "central directory size/offset");
  const names = [];
  let p = cdOffset;
  for (let i = 0; i < count; i++) {
    assert.equal(v.getUint32(p, true), 0x02014b50, "central signature");
    const flags = v.getUint16(p + 8, true);
    const method = v.getUint16(p + 10, true);
    const crc = v.getUint32(p + 16, true);
    const csize = v.getUint32(p + 20, true);
    const size = v.getUint32(p + 24, true);
    const nlen = v.getUint16(p + 28, true);
    const elen = v.getUint16(p + 30, true);
    const clen = v.getUint16(p + 32, true);
    const off = v.getUint32(p + 42, true);
    const name = Buffer.from(bytes.subarray(p + 46, p + 46 + nlen)).toString("utf8");
    names.push(name);
    assert.equal(v.getUint32(off, true), 0x04034b50, `${name}: local signature`);
    const lflags = v.getUint16(off + 6, true);
    assert.equal(v.getUint16(off + 8, true), method, `${name}: local method`);
    assert.equal(Buffer.from(bytes.subarray(off + 30, off + 30 + v.getUint16(off + 26, true))).toString("utf8"), name, `${name}: local name`);
    if (!(lflags & 8)) {
      assert.equal(v.getUint32(off + 14, true), crc, `${name}: local crc`);
      assert.equal(v.getUint32(off + 18, true), csize, `${name}: local compressed size`);
      assert.equal(v.getUint32(off + 22, true), size, `${name}: local size`);
    }
    const data = bytes.subarray(off + 30 + v.getUint16(off + 26, true) + v.getUint16(off + 28, true));
    const raw = data.subarray(0, csize);
    const plain = method === 0 ? raw : zlib.inflateRawSync(raw);
    assert.equal(plain.length, size, `${name}: size`);
    assert.equal(slowCrc(plain), crc, `${name}: crc`);
    p += 46 + nlen + elen + clen;
  }
  assert.equal(p, end);
  return names;
}

function python() {
  try {
    execFileSync("python3", ["-I", "-c", "import zipfile"], { stdio: "ignore" });
    return true;
  } catch {
    return false;
  }
}
const HAVE_PY = python();

/** Open with Python's zipfile: testzip() reads every member and checks its CRC. */
function pythonCheck(bytes) {
  const file = path.join(tmp, `${Math.random().toString(36).slice(2)}.zip`);
  fs.writeFileSync(file, bytes);
  const code = [
    "import sys, zipfile",
    "z = zipfile.ZipFile(sys.argv[1])",
    "bad = z.testzip()",
    "assert bad is None, 'bad member: %r' % bad",
    "print(len(z.infolist()))",
  ].join("\n");
  return Number(execFileSync("python3", ["-I", "-c", code, file], { encoding: "utf8" }).trim());
}

/** Rebuild a zip with Python in a given style: data descriptors, stored members, comment, extra fields. */
function pythonZip(entries, { stream = false, stored = [], comment = "" } = {}) {
  const dir = fs.mkdtempSync(path.join(tmp, "src-"));
  const listing = [];
  for (const name of Object.getOwnPropertyNames(entries)) {
    const data = entries[name];
    const f = path.join(dir, String(listing.length));
    fs.writeFileSync(f, data);
    listing.push([name, f]);
  }
  const out = path.join(tmp, `${Math.random().toString(36).slice(2)}.zip`);
  const code = `
import sys, json, zipfile, io
listing, out, stream, stored, comment = json.loads(sys.argv[1])
class NoSeek(io.RawIOBase):
    def __init__(self, f): self.f = f
    def writable(self): return True
    def write(self, b): return self.f.write(b)
with open(out, "wb") as raw:
    target = NoSeek(raw) if stream else raw
    with zipfile.ZipFile(target, "w") as z:
        z.comment = comment.encode()
        for name, f in listing:
            info = zipfile.ZipInfo(name, (2024, 1, 2, 3, 4, 6))
            info.compress_type = zipfile.ZIP_STORED if name in stored else zipfile.ZIP_DEFLATED
            info.extra = b"\\x75\\x78\\x0b\\x00\\x01\\x04\\xe8\\x03\\x00\\x00\\x04\\xe8\\x03\\x00\\x00"
            z.writestr(info, open(f, "rb").read())
`;
  execFileSync("python3", ["-I", "-c", code, JSON.stringify([listing, out, stream, stored, comment])]);
  return new Uint8Array(fs.readFileSync(out));
}

const BODY = para(run("First paragraph")) + para(run("Second paragraph"));
const PICTURE = new Uint8Array(200_000).map((_, i) => (i * 7919) & 0xff);
const docxEntries = () => {
  const { unzipSync } = require("fflate");
  return unzipSync(buildDocx(BODY, { "word/media/image1.png": PICTURE }));
};

// ------------------------------------------------------------ Word saves

test("docx save (fast path) produces an archive whose every entry checks out, in node and in Python", async () => {
  const bytes = buildDocx(BODY, { "word/media/image1.png": PICTURE });
  const out = await edit.applyEdits(bytes, { 0: "First paragraph, edited" });
  const names = verifyZip(out);
  assert.deepEqual(names, verifyZip(bytes));
  assert.equal((await edit.listParas(out))[0].text, "First paragraph, edited");
  if (HAVE_PY) assert.equal(pythonCheck(out), names.length);
});

test("docx save of an archive with data descriptors, stored members, extra fields and a comment", { skip: !HAVE_PY && "python3 not found" }, async () => {
  for (const stream of [false, true]) {
    const bytes = pythonZip(docxEntries(), { stream, stored: ["word/media/image1.png", "word/document.xml"], comment: "kept?" });
    verifyZip(bytes);
    const out = await edit.applyEdits(bytes, { 1: "Second paragraph, edited" });
    const names = verifyZip(out);
    assert.equal(pythonCheck(out), names.length);
    assert.equal((await edit.listParas(out))[1].text, "Second paragraph, edited");
    assert.ok(Buffer.from(out).includes(Buffer.from("kept?")), "archive comment kept");
  }
});

test("docx save through the rebuild fallback (junk before the central directory end) checks out", async () => {
  const good = buildDocx(BODY, { "word/media/image1.png": PICTURE });
  const v = new DataView(good.buffer, good.byteOffset, good.byteLength);
  let eocd = good.length - 22;
  while (v.getUint32(eocd, true) !== 0x06054b50) eocd--;
  // Eight junk bytes between the central directory and its end record: replaceEntries
  // sees cdOffset + cdSize !== end and returns undefined, so rebuildPackage runs.
  const bytes = new Uint8Array(Buffer.concat([Buffer.from(good.subarray(0, eocd)), Buffer.from("JUNKJUNK"), Buffer.from(good.subarray(eocd))]));
  const out = await edit.applyEdits(bytes, { 0: "Edited" });
  const names = verifyZip(out);
  assert.equal(names.length, 6);
  assert.equal((await edit.listParas(out))[0].text, "Edited");
  if (HAVE_PY) assert.equal(pythonCheck(out), 6);
});

// An entry named like an Object.prototype key must be found as itself, not as the
// inherited member: replaceEntries once looked the name up on a plain object and
// tried to deflate Object.prototype.constructor.
for (const odd of ["constructor", "toString", "hasOwnProperty", "__proto__"]) {
  // fflate cannot write an entry called __proto__; Python can.
  const skip = odd === "__proto__" && !HAVE_PY && "python3 not found";
  test(`docx save keeps an entry named ${odd} and saves the edit`, { skip }, async () => {
    const entries = Object.assign(Object.create(null), docxEntries(), { [odd]: strToU8("x") });
    const bytes = odd === "__proto__" ? pythonZip(entries) : zipSync(entries, { level: 6 });
    assert.ok(verifyZip(bytes).includes(odd));
    const out = await edit.applyEdits(bytes, { 0: "Edited" });
    const names = verifyZip(out);
    assert.deepEqual(names, verifyZip(bytes));
    assert.equal((await edit.listParas(out))[0].text, "Edited");
    if (HAVE_PY) assert.equal(pythonCheck(out), names.length);
  });
}

/** The same archive with eight junk bytes before its end record, which replaceEntries refuses, so the rebuild runs. */
function withJunkBeforeEnd(good) {
  const v = new DataView(good.buffer, good.byteOffset, good.byteLength);
  let eocd = good.length - 22;
  while (v.getUint32(eocd, true) !== 0x06054b50) eocd--;
  return new Uint8Array(Buffer.concat([Buffer.from(good.subarray(0, eocd)), Buffer.from("JUNKJUNK"), Buffer.from(good.subarray(eocd))]));
}

for (const odd of ["constructor", "toString"]) {
  test(`docx save through the rebuild fallback keeps an entry named ${odd}`, async () => {
    const entries = Object.assign(Object.create(null), docxEntries(), { [odd]: strToU8("odd entry") });
    const good = zipSync(entries, { level: 6 });
    const out = await edit.applyEdits(withJunkBeforeEnd(good), { 0: "Edited" });
    const names = verifyZip(out);
    assert.deepEqual([...names].sort(), [...verifyZip(good)].sort());
    const { unzipSync } = require("fflate");
    assert.equal(Buffer.from(unzipSync(out, { filter: (f) => f.name === odd })[odd]).toString(), "odd entry");
    assert.equal((await edit.listParas(out))[0].text, "Edited");
    if (HAVE_PY) assert.equal(pythonCheck(out), names.length);
  });
}

// The rebuild reads and writes through fflate, which keys entries by name on a
// plain object: an entry named __proto__ became the object's prototype, so it was
// dropped and its bytes were written as junk folders "0/", "1/", ... Such a save
// is refused with a message instead.
test("docx save through the rebuild fallback refuses an entry named __proto__ rather than lose it", { skip: !HAVE_PY && "python3 not found" }, async () => {
  const entries = Object.assign(Object.create(null), docxEntries(), { ["__proto__"]: strToU8("odd entry") });
  const good = pythonZip(entries);
  assert.ok(verifyZip(good).includes("__proto__"));
  const bytes = withJunkBeforeEnd(good);
  await assert.rejects(edit.applyEdits(bytes, { 0: "Edited" }), /__proto__.*not saved/s);
  // The fast path still saves it.
  const out = await edit.applyEdits(good, { 0: "Edited" });
  assert.ok(verifyZip(out).includes("__proto__"));
});

/** The archive with every "DUP.xml" in its headers renamed "dup.xml", so two entries share that name. */
function withDuplicateName(entries) {
  const bytes = Buffer.from(zipSync({ ...entries, "docProps/dup.xml": strToU8("first copy"), "docProps/DUP.xml": strToU8("second copy") }, { level: 6 }));
  for (let at = bytes.indexOf("docProps/DUP.xml"); at >= 0; at = bytes.indexOf("docProps/DUP.xml", at + 1)) bytes.write("docProps/dup.xml", at, "latin1");
  return new Uint8Array(bytes);
}

// The rebuild keys entries by name on a plain object, so of two entries with the
// same name only the last was written back and the first was lost without a word.
test("docx save through the rebuild fallback refuses two entries with the same name rather than merge them", async () => {
  const good = withDuplicateName(docxEntries());
  assert.equal(verifyZip(good).filter((n) => n === "docProps/dup.xml").length, 2);
  await assert.rejects(edit.applyEdits(withJunkBeforeEnd(good), { 0: "Edited" }), /same name.*not saved/s);
  // The fast path copies both entries as they are.
  const out = await edit.applyEdits(good, { 0: "Edited" });
  assert.equal(verifyZip(out).filter((n) => n === "docProps/dup.xml").length, 2);
});

// Two copies of word/document.xml: the panel shows one (fflate reads the last),
// and the fast path wrote the edited text into both, so the other copy's own
// text was replaced without a word. Such a save is now refused.
for (const order of ["shown copy last", "shown copy first"]) {
  test(`docx save refuses two copies of the document part (${order})`, async () => {
    const docOf = (text) => require("fflate").unzipSync(buildDocx(para(run(text))))["word/document.xml"];
    const base = docxEntries();
    delete base["word/document.xml"];
    const [first, second] = order === "shown copy last" ? ["Other copy", "Shown copy"] : ["Shown copy", "Other copy"];
    const bytes = Buffer.from(zipSync({ ...base, "word/document.xml": docOf(first), "word/documenX.xml": docOf(second) }, { level: 6 }));
    for (let at = bytes.indexOf("word/documenX.xml"); at >= 0; at = bytes.indexOf("word/documenX.xml", at + 1)) bytes.write("word/document.xml", at, "latin1");
    const good = new Uint8Array(bytes);
    assert.equal(verifyZip(good).filter((n) => n === "word/document.xml").length, 2);
    const shown = (await edit.listParas(good))[0].text;
    await assert.rejects(edit.applyEdits(good, { 0: "Edited" }), /same name.*not saved/s);
    // An edit that changes nothing still hands back the same bytes.
    assert.equal(await edit.applyEdits(good, { 0: shown }), good);
  });
}

// ------------------------------------------------------------ .xlsx patches (ZipPackage.write)

test("xlsx patch save produces an archive whose every entry checks out, in node and in Python", async () => {
  // SheetJS itself cannot open a stored member that has a data descriptor, so the streamed variant deflates everything.
  const variants = [fx.buildWorkbook({ macro: true, table: true })];
  if (HAVE_PY) {
    variants.push(pythonZip(fx.entriesOf(fx.buildWorkbook()), { stream: true }));
    variants.push(pythonZip(fx.entriesOf(fx.buildWorkbook()), { stored: ["xl/styles.xml", "xl/worksheets/sheet1.xml"], comment: "c" }));
  }
  for (const bytes of variants) {
    if (!bytes) continue;
    const model = wb.parseModel(bytes, "xlsx");
    model.sheets[0].cells[1][0] = "42";
    const out = wb.serializeModel(model).bytes;
    assert.ok(!Buffer.from(out).equals(Buffer.from(bytes)));
    const names = verifyZip(out);
    if (HAVE_PY) assert.equal(pythonCheck(out), names.length);
    assert.equal(wb.parseModel(out, "xlsx").sheets[0].cells[1][0], "42");
  }
});

/**
 * The same archive with a zip64 end locator before its end record. The fast
 * reader (ZipPackage) refuses zip64, so the patch goes through fflate; fflate
 * finds no zip64 record where the locator points and reads the archive as usual.
 */
function withZip64Locator(good) {
  const v = new DataView(good.buffer, good.byteOffset, good.byteLength);
  let eocd = good.length - 22;
  while (v.getUint32(eocd, true) !== 0x06054b50) eocd--;
  const locator = Buffer.alloc(20);
  locator.writeUInt32LE(0x07064b50, 0);
  return new Uint8Array(Buffer.concat([Buffer.from(good.subarray(0, eocd)), locator, Buffer.from(good.subarray(eocd))]));
}

for (const target of ["/constructor", "/toString"]) {
  test(`xlsx patch through fflate does not take a missing part ${target} for an inherited member`, () => {
    const entries = fx.entriesOf(fx.buildWorkbook());
    const rels = "xl/_rels/workbook.xml.rels";
    entries[rels] = strToU8(Buffer.from(entries[rels]).toString().replace('Target="styles.xml"', `Target="${target}"`));
    const bytes = withZip64Locator(zipSync(entries, { level: 6 }));
    const model = wb.parseModel(bytes, "xlsx");
    model.sheets[0].cells[1][0] = "42";
    const { bytes: out, warning } = wb.serializeModel(model);
    // A styles part that is not there is no reason to rebuild the workbook from its values.
    assert.equal(warning, undefined);
    assert.deepEqual(verifyZip(out), Object.keys(entries));
    assert.equal(wb.parseModel(out, "xlsx").sheets[0].cells[1][0], "42");
  });
}

// fflate keys the parts by name on a plain object, where a part named __proto__
// became the prototype: a patch through fflate dropped it and wrote junk folders
// "0/", "1/", ... in its place. The patch now gives up, and the save rebuilds the
// workbook with the usual warning, which the user confirms.
test("xlsx patch through fflate does not lose a part named __proto__ without a word", { skip: !HAVE_PY && "python3 not found" }, () => {
  const entries = Object.assign(Object.create(null), fx.entriesOf(fx.buildWorkbook()), { ["__proto__"]: strToU8("odd part") });
  const good = pythonZip(entries);
  assert.ok(verifyZip(good).includes("__proto__"));
  const model = wb.parseModel(withZip64Locator(good), "xlsx");
  model.sheets[0].cells[1][0] = "42";
  const { bytes: out, warning } = wb.serializeModel(model);
  assert.match(warning ?? "", /cannot keep the original formatting.*__proto__/s);
  assert.ok(!verifyZip(out).some((n) => /^\d+\/$/.test(n)), "no junk folder entries");
  assert.equal(wb.parseModel(out, "xlsx").sheets[0].cells[1][0], "42");
});

// Through fflate two parts with the same name became one, the last, with no
// warning; the fast reader refuses such a package. Both now give the warning.
test("xlsx patch through fflate does not merge two parts with the same name without a word", () => {
  const good = withDuplicateName(fx.entriesOf(fx.buildWorkbook()));
  for (const bytes of [good, withZip64Locator(good)]) {
    const model = wb.parseModel(bytes, "xlsx");
    model.sheets[0].cells[1][0] = "42";
    const { bytes: out, warning } = wb.serializeModel(model);
    assert.match(warning ?? "", /cannot keep the original formatting.*two parts with the same name/s);
    assert.equal(wb.parseModel(out, "xlsx").sheets[0].cells[1][0], "42");
  }
});

test("xlsx patch through the fast zip reader keeps a part named __proto__", { skip: !HAVE_PY && "python3 not found" }, () => {
  const entries = Object.assign(Object.create(null), fx.entriesOf(fx.buildWorkbook()), { ["__proto__"]: strToU8("odd part") });
  const good = pythonZip(entries);
  const model = wb.parseModel(good, "xlsx");
  model.sheets[0].cells[1][0] = "42";
  const { bytes: out, warning } = wb.serializeModel(model);
  assert.equal(warning, undefined);
  assert.deepEqual(verifyZip(out), verifyZip(good));
  assert.equal(pythonCheck(out), verifyZip(good).length);
  assert.equal(wb.parseModel(out, "xlsx").sheets[0].cells[1][0], "42");
});

// Sheet names are keys of SheetJS's own Sheets object. Names like these are legal
// in Excel and must open, patch, rebuild and convert as themselves.
for (const names of [["constructor", "toString"], ["hasOwnProperty", "__proto__"], ["__proto__", "valueOf"]]) {
  test(`xlsx sheets named ${names.join(" and ")} open and save as themselves`, () => {
    const entries = fx.entriesOf(fx.buildWorkbook());
    const workbook = "xl/workbook.xml";
    entries[workbook] = strToU8(
      Buffer.from(entries[workbook]).toString().replace('name="Sheet1"', `name="${names[0]}"`).replace('name="Notes &amp; Data"', `name="${names[1]}"`),
    );
    const bytes = zipSync(entries, { level: 6 });
    const opened = wb.parseModel(bytes, "xlsx");
    assert.deepEqual(opened.sheets.map((s) => s.name), names);
    const cells = opened.sheets.map((s) => s.cells);
    const check = (out, type, edited) => {
      const back = wb.parseModel(out, type);
      assert.deepEqual(back.sheets.map((s) => s.name), names, type);
      assert.equal(back.sheets[0].cells[1][0], edited, type);
      assert.deepEqual(back.sheets[1].cells, cells[1], `${type}: the second sheet`);
    };
    // Patch.
    const patched = wb.parseModel(bytes, "xlsx");
    patched.sheets[0].cells[1][0] = "42";
    const p = wb.serializeModel(patched);
    assert.equal(p.warning, undefined);
    check(p.bytes, "xlsx", "42");
    // Rebuild after a row insert, and Save As .ods.
    for (const type of ["xlsx", "ods"]) {
      const model = wb.parseModel(bytes, "xlsx");
      model.sheets[0].cells.splice(1, 0, model.sheets[0].cells[0].map(() => ""));
      model.sheets[0].shifts = 1;
      model.fileType = type;
      const { bytes: out, warning } = wb.serializeModel(model);
      if (type === "xlsx") assert.match(warning, /inserted or deleted/, "the rebuild ran");
      const back = wb.parseModel(out, type);
      assert.deepEqual(back.sheets.map((s) => s.name), names, type);
      assert.deepEqual(back.sheets[1].cells, cells[1], `${type}: the second sheet`);
    }
  });
}

// ------------------------------------------------------------ CRC without zlib.crc32

test("the table CRC used when zlib.crc32 is missing matches the native one and a bitwise one", () => {
  const native = zlib.crc32;
  const samples = [new Uint8Array(0), strToU8("123456789"), new Uint8Array(70_000).map((_, i) => (i * 31 + 7) & 0xff), new Uint8Array([0xff, 0xff, 0xff, 0xff])];
  delete zlib.crc32;
  let docxZip, sheetZip;
  try {
    docxZip = loadTs("src/docx/zip.ts");
    sheetZip = loadTs("src/sheet/zipPackage.ts");
  } finally {
    if (native) zlib.crc32 = native;
  }
  // Count native calls from here on: the modules loaded above must not make any.
  let nativeCalls = 0;
  if (native) zlib.crc32 = (...a) => (nativeCalls++, native(...a));
  for (const s of samples) {
    const want = slowCrc(s);
    if (s.length === 9) assert.equal(want, 0xcbf43926); // the standard check value of "123456789"
    if (native) assert.equal(native(s) >>> 0, want);
    // Loaded without zlib.crc32, so these run the table code.
    assert.equal(docxZip.crc32(s), want);
    assert.equal(sheetZip.crc32(s), want);
  }
  assert.equal(nativeCalls, 0, "the table code ran, not zlib.crc32");
  if (native) zlib.crc32 = native;
});
