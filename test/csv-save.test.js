"use strict";
// CSV/TSV save tests, driven through the real provider (edit messages as the
// webview sends them, then the real save).
//
// Every file starts with the plain field "k" at A1. "One edit" changes it to
// "K", so the only byte allowed to differ is the first one (after any BOM).
// "Net no edit" types K then k back: the document is dirty, so VS Code
// really saves it, and the bytes must be identical to the input.
const test = require("node:test");
const assert = require("node:assert/strict");
const h = require("./helpers/sheet-provider.js");

test.after(h.cleanup);

const utf8 = (s) => new Uint8Array(Buffer.from(s, "utf8"));
const show = (b) => JSON.stringify(Buffer.from(b).toString("latin1"));

/** Offset of the "k" at A1: after a UTF-8 BOM if there is one. */
function firstFieldOffset(bytes) {
  if (bytes[0] === 0xef && bytes[1] === 0xbb && bytes[2] === 0xbf) return 3;
  return 0;
}

async function oneEdit(bytes, type) {
  const s = await h.open(bytes, `f.${type}`);
  await s.edit(0, 0, 0, "K");
  const out = await s.save();
  const expected = Buffer.from(bytes);
  expected[firstFieldOffset(bytes)] = 0x4b; // "K"
  return { out, expected: new Uint8Array(expected) };
}

async function netNoEdit(bytes, type) {
  const s = await h.open(bytes, `f.${type}`);
  await s.edit(0, 0, 0, "K");
  await s.edit(0, 0, 0, "k");
  return s.save();
}

/** Files that must survive. [name, bytes, type] */
const FILES = [
  ["BOM + CRLF", utf8("﻿k,b\r\nc,d\r\n"), "csv"],
  ["no trailing newline", utf8("k,b\nc,d"), "csv"],
  ["empty trailing fields", utf8("k,,\n,,\n"), "csv"],
  ["quoted delimiter, quote and newline that need quoting", utf8('k,"x,""y""\nz"\n'), "csv"],
  ["CRLF file with CRLF inside a quoted field", utf8('k,"a\r\nb"\r\nc,d\r\n'), "csv"],
  ["2 MB line", utf8("k," + "x".repeat(2_000_000) + "\n"), "csv"],
  ["TSV with commas", utf8("k\ta,b\tc\n"), "tsv"],
  ["Windows-1252 bytes (café, naïve)", new Uint8Array([0x6b, 0x2c, 0x63, 0x61, 0x66, 0xe9, 0x0a, 0x6e, 0x61, 0xef, 0x76, 0x65, 0x2c, 0x31, 0x0a]), "csv"],
  ["UTF-8 file with one stray invalid byte", new Uint8Array([...Buffer.from("k,ok\n"), 0x80, ...Buffer.from(",x\n")]), "csv"],
  ["every byte 0x80-0xFF (not UTF-8)", new Uint8Array([...Buffer.from("k,"), ...Array.from({ length: 128 }, (_, i) => 0x80 + i).filter((b) => b !== 0x22 && b !== 0x2c), 0x0a]), "csv"],
  ["UTF-8 file that holds U+FFFD itself", utf8("k,\uFFFD\n"), "csv"],
  ["UTF-8 BOM followed by bytes that are not UTF-8", new Uint8Array([0xef, 0xbb, 0xbf, ...Buffer.from("k,"), 0xe9, 0x0a]), "csv"],
  ["LF file with a CRLF inside one quoted field", utf8('k,h2\n"x\r\ny",z\nq,r\n'), "csv"],
  ["classic Mac CR-only line endings", utf8("k,b\rc,d\r"), "csv"],
  ["last row is an empty quoted field, no trailing newline", utf8('k,b\n""'), "csv"],
];

for (const [name, bytes, type] of FILES) {
  test(`${type} net-no-edit save is byte-identical: ${name}`, async () => {
    const out = await netNoEdit(bytes, type);
    assert.ok(Buffer.from(out).equals(Buffer.from(bytes)), `${show(bytes)} saved as ${show(out)}`);
  });
  test(`${type} one edit changes only that cell: ${name}`, async () => {
    const { out, expected } = await oneEdit(bytes, type);
    assert.ok(Buffer.from(out).equals(Buffer.from(expected)), `expected ${show(expected)} got ${show(out)}`);
  });
}

// ---- line endings

test("the line ending is the most common one outside quoted fields", () => {
  const eol = (s) => h.workbook.parseModel(utf8(s), "csv").delimited.format.eol;
  assert.equal(eol('k,"x\r\ny"\nq,r\n'), "\n");
  assert.equal(eol('k,"x\ny"\r\nq,r\r\n'), "\r\n");
  assert.equal(eol("a\rb\rc\r\nd"), "\r");
  assert.equal(eol("a\r\nb\nc\nd\r\n"), "\r\n", "a tie keeps CRLF");
  assert.equal(eol("a,b"), "\n");
});

test("a CSV ending in a lone CR keeps its row count across a save", async () => {
  const bytes = utf8("k,b\rc,d\r");
  const before = h.workbook.parseModel(bytes, "csv").sheets[0].cells;
  const s = await h.open(bytes, "f.csv");
  await s.edit(0, 0, 0, "K");
  const after = h.workbook.parseModel(await s.save(), "csv").sheets[0].cells;
  assert.equal(after.length, before.length, `${JSON.stringify(before)} -> ${JSON.stringify(after)}`);
});

// ---- the end of the file

test('a CSV whose last line is "" (no newline) keeps that row across a save', async () => {
  const bytes = utf8('k,b\n""');
  const before = h.workbook.parseModel(bytes, "csv").sheets[0].cells;
  const s = await h.open(bytes, "f.csv");
  await s.edit(0, 0, 0, "K");
  const after = h.workbook.parseModel(await s.save(), "csv").sheets[0].cells;
  assert.equal(after.length, before.length, `${JSON.stringify(before)} -> ${JSON.stringify(after)}`);
});

test("a last row emptied by an edit is still there after a save", async () => {
  for (const text of ["k\nb", "k\r\nb", "k\rb"]) {
    const s = await h.open(utf8(text), "f.csv");
    await s.edit(0, 1, 0, "");
    const out = await s.save();
    assert.deepEqual(h.workbook.parseModel(out, "csv").sheets[0].cells, [["k"], [""]], JSON.stringify(text));
  }
});

test("an empty file and a lone line break stay as they are", async () => {
  for (const text of ["", "\n", "\r\n"]) {
    const s = await h.open(utf8(text), "f.csv");
    await s.edit(0, 0, 0, "x");
    await s.edit(0, 0, 0, "");
    assert.equal(Buffer.from(await s.save()).toString(), text, JSON.stringify(text));
  }
});

// ---- encodings

test("Windows-1252 text survives a save of another cell (no U+FFFD written)", async () => {
  const bytes = new Uint8Array([0x6b, 0x2c, 0x63, 0x61, 0x66, 0xe9, 0x0a]); // k,café (cp1252)
  const s = await h.open(bytes, "f.csv");
  await s.edit(0, 0, 0, "K");
  const out = Buffer.from(await s.save());
  assert.equal(out.indexOf(Buffer.from([0xef, 0xbf, 0xbd])), -1, `saved ${show(out)}`);
});

test("a file that is not UTF-8 reads every byte as Windows-1252 does", () => {
  const bytes = new Uint8Array([0xff, ...Array.from({ length: 256 }, (_, i) => i).filter((b) => b !== 0x22 && b !== 0x2c && b !== 0x0a && b !== 0x0d)]);
  const text = new TextDecoder("windows-1252").decode(bytes);
  assert.deepEqual(h.workbook.parseModel(bytes, "csv").sheets[0].cells, [[text]]);
});

test("a Windows-1252 file takes edits written in Windows-1252", async () => {
  const bytes = new Uint8Array([0x6b, 0x2c, 0xe9, 0x0a]); // k,é
  const s = await h.open(bytes, "f.csv");
  await s.edit(0, 0, 0, "€ – ü");
  assert.deepEqual([...(await s.save())], [0x80, 0x20, 0x96, 0x20, 0xfc, 0x2c, 0xe9, 0x0a]);
});

test("an edit Windows-1252 cannot hold asks before the file is saved as UTF-8", async () => {
  const bytes = new Uint8Array([0x6b, 0x2c, 0xe9, 0x0a]); // k,é
  const s = await h.open(bytes, "f.csv");
  await s.edit(0, 0, 1, "日本");
  h.fake.warnings.length = 0;
  h.fake.answers.push(undefined); // the user closes the question
  await assert.rejects(s.provider.saveCustomDocument(s.doc), /cancel/i);
  assert.deepEqual([...require("fs").readFileSync(s.file)], [...bytes], "nothing written on No");
  assert.equal(h.fake.warnings.length, 1);
  assert.ok(h.fake.warnings[0].modal);
  assert.match(h.fake.warnings[0].message, /Windows-1252/);
  assert.match(h.fake.warnings[0].message, /B1/);
  // Yes: the whole file is written as UTF-8, and later saves stay UTF-8.
  const out = await s.save();
  assert.equal(Buffer.from(out).toString("utf8"), "k,日本\n");
  await s.edit(0, 0, 0, "é");
  assert.equal(Buffer.from(await s.save()).toString("utf8"), "é,日本\n");
  assert.equal(h.fake.warnings.length, 2, "asked once");
});

test("a value with an unpaired surrogate is refused, not written as U+FFFD", async () => {
  const s = await h.open(utf8("k,b\n"), "f.csv");
  await s.edit(0, 0, 0, "x\uD800y");
  await assert.rejects(s.provider.saveCustomDocument(s.doc), /A1/);
  assert.equal(require("fs").readFileSync(s.file, "utf8"), "k,b\n");
});

for (const [name, bom, codec] of [
  ["UTF-16LE", [0xff, 0xfe], (s) => Buffer.from(s, "utf16le")],
  ["UTF-16BE", [0xfe, 0xff], (s) => Buffer.from(s, "utf16le").swap16()],
]) {
  const file = (s) => new Uint8Array(Buffer.concat([Buffer.from(bom), codec(s)]));
  test(`a ${name} CSV (BOM) reads as text and saves back as ${name}`, async () => {
    const bytes = file("k,b\r\nc,dé\u{1F600}\r\n");
    assert.deepEqual(h.workbook.parseModel(bytes, "csv").sheets[0].cells, [["k", "b"], ["c", "dé\u{1F600}"]]);
    assert.ok(Buffer.from(await netNoEdit(bytes, "csv")).equals(Buffer.from(bytes)));
    const s = await h.open(bytes, "f.csv");
    await s.edit(0, 0, 0, "日本");
    assert.ok(Buffer.from(await s.save()).equals(Buffer.from(file("日本,b\r\nc,dé\u{1F600}\r\n"))));
  });
}

test("a UTF-16 BOM followed by bytes that are not UTF-16 reads as Windows-1252, unchanged on save", async () => {
  // FF FE, then an unpaired surrogate D800 and an odd byte count.
  const bytes = new Uint8Array([0xff, 0xfe, 0x6b, 0x2c, 0x00, 0xd8, 0x0a]);
  assert.deepEqual(h.workbook.parseModel(bytes, "csv").sheets[0].cells, [["\u00ff\u00fek", "\u0000\u00d8"]]);
  const s = await h.open(bytes, "f.csv");
  await s.edit(0, 0, 1, "x");
  await s.edit(0, 0, 1, "\u0000\u00d8");
  assert.deepEqual([...(await s.save())], [...bytes]);
});

test("an even-length UTF-16 file with an unpaired surrogate reads as Windows-1252, unchanged on save", () => {
  for (const bytes of [
    [0xff, 0xfe, 0x6b, 0x00, 0x00, 0xd8, 0x0a, 0x00], // LE: k, D800 alone, LF
    [0xfe, 0xff, 0x00, 0x6b, 0xdc, 0x00, 0x00, 0x0a], // BE: k, DC00 alone, LF
  ]) {
    const model = h.workbook.parseModel(new Uint8Array(bytes), "csv");
    assert.equal(model.delimited.format.encoding, "windows-1252");
    assert.deepEqual([...h.workbook.serializeModel(model).bytes], bytes);
  }
});

test("a hot-exit backup keeps the encoding the file was read in", async () => {
  const bytes = new Uint8Array([0x6b, 0x2c, 0xe9, 0x0a]); // k,é
  const s = await h.open(bytes, "f.csv");
  await s.edit(0, 0, 1, "日本");
  const backup = h.workbook.backupBytes(s.doc.model);
  const restored = h.workbook.parseModel(backup, "csv");
  assert.deepEqual(restored.sheets[0].cells, [["k", "日本"]]);
  assert.equal(restored.delimited.format.encoding, "windows-1252");
  // The restored file still asks before it turns into UTF-8.
  assert.ok(h.workbook.serializeModel(restored).encodingWarning);
  restored.sheets[0].cells[0][1] = "é";
  assert.deepEqual([...h.workbook.serializeModel(restored).bytes], [...bytes]);
});
