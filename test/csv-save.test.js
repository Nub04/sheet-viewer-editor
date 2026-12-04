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
  ["mixed CRLF and LF line endings", utf8("k,b\r\nc,d\ne,f\n"), "csv"],
  ["fields quoted although they need no quotes", utf8('k,"b"\n"c","d"\n'), "csv"],
  ["text after a closing quote", utf8('k,"a"b\n'), "csv"],
  ["quote in the middle of an unquoted field", utf8('k,a"b\n'), "csv"],
  ["file ends inside a quoted field", utf8('k,"bc'), "csv"],
  ["file ends inside a quoted field after a newline", utf8('k,"bc\n'), "csv"],
  ["TSV with an unquoted field holding a quote", utf8('k\t5" pipe\tx\n'), "tsv"],
  ["escaped quotes in a quoted field", utf8('k,"a""b",""""\n'), "csv"],
  ["Windows-1252 with quoted fields and CRLF", new Uint8Array([...Buffer.from('k,"caf'), 0xe9, ...Buffer.from('"\r\n'), 0x93, ...Buffer.from(",x\r\n")]), "csv"],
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

test("a CSV that ends inside a quote reads the same after a save", async () => {
  const bytes = utf8('k,"bc\n');
  const before = h.workbook.parseModel(bytes, "csv").sheets[0].cells;
  const s = await h.open(bytes, "f.csv");
  await s.edit(0, 0, 0, "k2");
  const after = h.workbook.parseModel(await s.save(), "csv").sheets[0].cells;
  assert.deepEqual(after.slice(1), before.slice(1), `${JSON.stringify(before)} -> ${JSON.stringify(after)}`);
  assert.deepEqual(after[0].slice(1), before[0].slice(1));
});

test("a row or column added after a field that never closes its quote is not swallowed by it", async () => {
  const s = await h.open(utf8('k,"bc\nd'), "f.csv");
  await s.edit(0, 1, 0, "x");
  assert.deepEqual(h.workbook.parseModel(await s.save(), "csv").sheets[0].cells, [["k", "bc\nd"], ["x"]]);
  const t = await h.open(utf8('k,"bc\nd'), "f.csv");
  await t.edit(0, 0, 2, "y");
  assert.deepEqual(h.workbook.parseModel(await t.save(), "csv").sheets[0].cells, [["k", "bc\nd", "y"]]);
});

// ---- rows that were not edited keep their bytes

test("an edited row keeps its own line ending and new rows take the most common one", async () => {
  const s = await h.open(utf8('k,"b"\r\nc,d\ne,"f"\n'), "f.csv");
  await s.edit(0, 0, 0, "K");
  await s.edit(0, 3, 1, "new");
  assert.equal(Buffer.from(await s.save()).toString(), 'K,"b"\r\nc,d\ne,"f"\n,new\n');
});

test("only the cell that changed is written again, the rest of its row keeps its quotes", async () => {
  const s = await h.open(utf8('"a",k,"c"\n'), "f.csv");
  await s.edit(0, 0, 1, "x,y");
  assert.equal(Buffer.from(await s.save()).toString(), '"a","x,y","c"\n');
});

test("inserting and deleting rows leaves the bytes of the other rows alone", async () => {
  const bytes = utf8('k,"b"\r\n"c",d\n"e" ,f\r\n');
  const s = await h.open(bytes, "f.csv");
  await s.send({ type: "structural", sheet: 0, op: "addRow", index: 0 });
  await s.edit(0, 0, 0, "top");
  assert.equal(Buffer.from(await s.save()).toString(), 'top,\r\nk,"b"\r\n"c",d\n"e" ,f\r\n');
  await s.send({ type: "structural", sheet: 0, op: "delRow", index: 2 });
  assert.equal(Buffer.from(await s.save()).toString(), 'top,\r\nk,"b"\r\n"e" ,f\r\n');
  s.undo();
  s.undo();
  s.undo();
  assert.ok(Buffer.from(await s.save()).equals(Buffer.from(bytes)));
});

test("deleting the last row of a file without a final newline keeps it without one", async () => {
  const s = await h.open(utf8('k,"b"\r\nc,d\r\ne,f'), "f.csv");
  await s.send({ type: "structural", sheet: 0, op: "delRow", index: 2 });
  assert.equal(Buffer.from(await s.save()).toString(), 'k,"b"\r\nc,d');
});

test("an empty row moved after a lone CR is not merged into a CRLF", async () => {
  // Rows a (CR), x (LF), "" (LF). Deleting x puts the empty row right after the CR.
  const s = await h.open(utf8("a\rx\n\n"), "f.csv");
  await s.send({ type: "structural", sheet: 0, op: "delRow", index: 1 });
  assert.deepEqual(h.workbook.parseModel(await s.save(), "csv").sheets[0].cells, [["a"], [""]]);
});

test("Save As .tsv from a .csv writes tabs, not the CSV's own row text", async () => {
  const s = await h.open(utf8('k,"b"\nc,d\n'), "f.csv");
  assert.equal(Buffer.from(await s.saveAs("out.tsv")).toString(), "k\tb\nc\td\n");
});

test("Save As the other delimiter ends with the file's own final line ending", async () => {
  // The most common line ending is a lone CR, but the last line ends in LF or CRLF.
  for (const [input, want] of [
    ["a\rb\rc\n", "a\rb\rc\n"],
    ["a\rb\rc\r\n", "a\rb\rc\r\n"],
    ['a\rb\r""\n', 'a\rb\r""\n'],
  ]) {
    const s = await h.open(utf8(input), "f.csv");
    const out = await s.saveAs("out.tsv");
    assert.equal(Buffer.from(out).toString(), want, JSON.stringify(input));
    assert.deepEqual(h.workbook.parseModel(out, "tsv").sheets[0].cells, h.workbook.parseModel(utf8(input), "csv").sheets[0].cells);
  }
});

// Random files and random edits: a save must read back as the grid it was made from.
test("random files save unchanged, and after random edits read back as the grid", () => {
  let seed = 12345;
  const rand = (n) => {
    seed = (seed * 1103515245 + 12345) & 0x7fffffff;
    return seed % n;
  };
  const alphabet = ["a", "b", '"', '"', ",", "\r", "\n", "\r\n", "\t", "é"];
  const str = (len) => Array.from({ length: len }, () => alphabet[rand(alphabet.length)]).join("");
  const norm = (cells) => cells.map((r) => (r.length === 0 ? [""] : r));
  for (let iter = 0; iter < 6000; iter++) {
    const type = rand(4) === 0 ? "tsv" : "csv";
    const bytes = utf8(str(rand(24)));
    const model = h.workbook.parseModel(bytes, type);
    assert.deepEqual([...h.workbook.serializeModel(model).bytes], [...bytes], JSON.stringify(Buffer.from(bytes).toString()));
    const cells = model.sheets[0].cells;
    for (let k = rand(4); k > 0; k--) {
      const op = rand(7);
      if (op === 0) cells.splice(rand(cells.length + 1), 0, [str(rand(4))]);
      else if (op === 6) cells.splice(rand(cells.length), 0, ...cells.splice(rand(cells.length), 1));
      else if (op === 1 && cells.length > 1) cells.splice(rand(cells.length), 1);
      else if (op === 2) cells[rand(cells.length)].push(str(rand(3)));
      else if (op === 3) cells.push(Array.from({ length: rand(3) }, () => str(rand(3))));
      else {
        const row = cells[rand(cells.length)];
        row[rand(row.length + 1)] = str(rand(4));
        for (let c = 0; c < row.length; c++) row[c] ??= "";
      }
    }
    const want = norm(cells.map((r) => r.slice()));
    const out = h.workbook.serializeModel(model).bytes;
    assert.deepEqual(h.workbook.parseModel(out, type).sheets[0].cells, want, `${JSON.stringify(Buffer.from(bytes).toString())} -> ${JSON.stringify(Buffer.from(out).toString())}`);
    // Save As the other delimiter reads back as the same grid too.
    const other = type === "csv" ? "tsv" : "csv";
    const conv = h.workbook.serializeModel(h.workbook.retarget(model, other)).bytes;
    assert.deepEqual(h.workbook.parseModel(conv, other).sheets[0].cells, want, `${JSON.stringify(Buffer.from(bytes).toString())} as .${other} -> ${JSON.stringify(Buffer.from(conv).toString())}`);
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

for (const target of ["out.tsv", "out.csv"]) {
  test(`Save As ${target} in UTF-8 leaves the original file's encoding and question alone`, async () => {
    const bytes = new Uint8Array([0x6b, 0x2c, 0xe9, 0x0a]); // k,é
    const s = await h.open(bytes, "f.csv");
    await s.edit(0, 0, 1, "日本");
    h.fake.warnings.length = 0;
    const copy = await s.saveAs(target);
    assert.equal(Buffer.from(copy).toString("utf8"), target.endsWith(".tsv") ? "k\t日本\n" : "k,日本\n");
    assert.equal(h.fake.warnings.length, 1, "Save As asked");
    assert.equal(s.doc.model.delimited.format.encoding, "windows-1252");
    // Saving the original still asks, and No leaves it as it was.
    h.fake.answers.push(undefined);
    await assert.rejects(s.provider.saveCustomDocument(s.doc), /cancel/i);
    assert.equal(h.fake.warnings.length, 2, "the original's own save asked");
    assert.deepEqual([...require("fs").readFileSync(s.file)], [...bytes]);
  });
}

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

for (const [name, bytes] of [
  ["UTF-8", utf8("k,b\n")],
  ["Windows-1252", new Uint8Array([0x6b, 0x2c, 0xe9, 0x0a])],
]) {
  test(`a hot-exit backup of a ${name} file keeps a value with an unpaired surrogate`, async () => {
    const s = await h.open(bytes, "f.csv");
    await s.edit(0, 0, 0, "x\uD800y");
    const destination = s.doc.uri.constructor.file(s.file + ".backup");
    const backup = await s.provider.backupCustomDocument(s.doc, { destination });
    // Restoring gives back the same cells and encoding, and the value is still refused on save.
    const restored = await s.provider.openCustomDocument(s.doc.uri, { backupId: backup.id });
    assert.deepEqual(restored.model.sheets[0].cells, s.doc.model.sheets[0].cells);
    assert.equal(restored.model.delimited.format.encoding, s.doc.model.delimited.format.encoding);
    await assert.rejects(s.provider.saveCustomDocument(restored), /A1/);
    assert.deepEqual([...require("fs").readFileSync(s.file)], [...bytes]);
    await backup.delete();
  });
}

// ---- UTF-8 files with a few bytes that are not UTF-8

// "name,city\nJosé,Köln\nx,<96>\n": UTF-8, except for one stray Windows-1252 en dash.
const strayFile = () => new Uint8Array(Buffer.concat([Buffer.from("name,city\nJosé,Köln\nx,"), Buffer.from([0x96]), Buffer.from("\n")]));

test("a UTF-8 file with a stray byte reads as UTF-8, and says so on open", async () => {
  h.fake.warnings.length = 0;
  const s = await h.open(strayFile(), "f.csv");
  assert.deepEqual(s.doc.model.sheets[0].cells, [["name", "city"], ["José", "Köln"], ["x", "\uDC96"]]);
  assert.equal(s.doc.model.delimited.format.encoding, "utf-8");
  const notes = h.fake.warnings.filter((w) => !w.modal);
  assert.equal(notes.length, 1);
  assert.match(notes[0].message, /UTF-8/);
  assert.match(notes[0].message, /1 byte/);
  await s.edit(0, 0, 0, "x");
  await s.edit(0, 0, 0, "name");
  assert.ok(Buffer.from(await s.save()).equals(Buffer.from(strayFile())));
});

test("an edit to a UTF-8 file with a stray byte is written in UTF-8 and leaves the rest as it was", async () => {
  for (const value of ["日本", "é"]) {
    h.fake.warnings.length = 0;
    const s = await h.open(strayFile(), "f.csv");
    await s.edit(0, 2, 0, value);
    const out = Buffer.from(await s.save());
    assert.equal(h.fake.warnings.filter((w) => w.modal).length, 0, "no question");
    const want = Buffer.concat([Buffer.from(`name,city\nJosé,Köln\n${value},`), Buffer.from([0x96]), Buffer.from("\n")]);
    assert.ok(out.equals(want), `${value}: ${out.toString("hex")}`);
  }
});

test("a file that is mostly Windows-1252 still reads as Windows-1252", () => {
  // café, naïve, and one pair (C3 A9) that happens to be valid UTF-8.
  const bytes = new Uint8Array(Buffer.from("caf\xe9,na\xefve,\xc3\xa9\n", "latin1"));
  const model = h.workbook.parseModel(bytes, "csv");
  assert.equal(model.delimited.format.encoding, "windows-1252");
  assert.deepEqual(model.sheets[0].cells, [["café", "naïve", "Ã©"]]);
});

test("random bytes save back unchanged, whichever way they are read", () => {
  let seed = 4242;
  const rand = (n) => {
    seed = (seed * 1103515245 + 12345) & 0x7fffffff;
    return seed % n;
  };
  const pieces = ["a", ",", "\n", "\r", '"', ...["é", "日", "\u{1F600}"].map((c) => [...Buffer.from(c)])];
  for (let iter = 0; iter < 4000; iter++) {
    const bytes = [];
    for (let k = rand(20); k > 0; k--) {
      const p = rand(pieces.length + 3);
      if (p >= pieces.length) bytes.push(0x80 + rand(0x80));
      else if (typeof pieces[p] === "string") bytes.push(pieces[p].charCodeAt(0));
      else bytes.push(...pieces[p].slice(0, rand(3) === 0 ? rand(pieces[p].length) : pieces[p].length));
    }
    const input = new Uint8Array(bytes);
    const model = h.workbook.parseModel(input, "csv");
    const show = Buffer.from(input).toString("hex");
    assert.equal(Buffer.from(h.workbook.serializeModel(model).bytes).toString("hex"), show);
    // A backup restores to the same cells, and saves the same bytes.
    const restored = h.workbook.parseModel(h.workbook.backupBytes(model), "csv");
    assert.deepEqual(restored.sheets[0].cells, model.sheets[0].cells, show);
    assert.equal(Buffer.from(h.workbook.serializeModel(restored).bytes).toString("hex"), show);
  }
});

test("a hot-exit backup of a UTF-8 file with a stray byte restores it as one, after edits", async () => {
  const s = await h.open(strayFile(), "f.csv");
  await s.edit(0, 0, 0, "名前");
  const restored = h.workbook.parseModel(h.workbook.backupBytes(s.doc.model), "csv");
  assert.deepEqual(restored.sheets[0].cells, s.doc.model.sheets[0].cells);
  const want = Buffer.concat([Buffer.from("名前,city\nJosé,Köln\nx,"), Buffer.from([0x96]), Buffer.from("\n")]);
  assert.ok(Buffer.from(h.workbook.serializeModel(restored).bytes).equals(want));
});

test("an unpaired low surrogate typed into a clean UTF-8 file is still refused", async () => {
  const s = await h.open(utf8("k,b\n"), "f.csv");
  await s.edit(0, 0, 0, "x\uDC96");
  await assert.rejects(s.provider.saveCustomDocument(s.doc), /A1/);
});

test("the question before a Windows-1252 file turns into UTF-8 says the text is written as the grid shows it", async () => {
  const s = await h.open(new Uint8Array([0x6b, 0x2c, 0xe9, 0x0a]), "f.csv");
  await s.edit(0, 0, 1, "日本");
  h.fake.warnings.length = 0;
  h.fake.answers.push(undefined);
  await assert.rejects(s.provider.saveCustomDocument(s.doc), /cancel/i);
  assert.match(h.fake.warnings[0].message, /as the grid shows/);
});

for (const target of ["out.xlsx", "out.ods"]) {
  test(`Save As ${target} from a UTF-8 file with a stray byte asks before writing it as U+FFFD`, async () => {
    const s = await h.open(strayFile(), "f.csv");
    const out = require("path").join(h.tmp, `${Math.random().toString(36).slice(2)}-${target}`);
    h.fake.warnings.length = 0;
    h.fake.answers.push(undefined); // the user closes the question
    await assert.rejects(s.provider.saveCustomDocumentAs(s.doc, s.doc.uri.constructor.file(out)), /cancel/i);
    assert.equal(require("fs").existsSync(out), false, "nothing written on No");
    const asked = h.fake.warnings.filter((w) => w.modal);
    assert.equal(asked.length, 1);
    assert.match(asked[0].message, /B3/);
    assert.match(asked[0].message, /U\+FFFD/);
    // Yes: the cell is written with U+FFFD, the rest as it was.
    const bytes = await s.saveAs(target);
    assert.deepEqual(h.workbook.parseModel(bytes, target.split(".")[1]).sheets[0].cells, [["name", "city"], ["José", "Köln"], ["x", "�"]]);
  });
}

// ---- files whose encoding is not clear: valid UTF-8 characters and bytes that are not UTF-8

const latin = (s) => Buffer.from(s, "latin1");
const fsRead = (file) => new Uint8Array(require("fs").readFileSync(file));

// "k,José,Köln\nx,<93>q<94>,<96>\n": two UTF-8 letters, three Windows-1252 bytes, so it reads as Windows-1252.
const mixedFile = () =>
  new Uint8Array(Buffer.concat([Buffer.from("k,José,Köln\nx,"), latin("\x93q\x94,\x96\n")]));

test("a file read as Windows-1252 that also holds UTF-8 letters says so on open", async () => {
  h.fake.warnings.length = 0;
  const s = await h.open(mixedFile(), "f.csv");
  assert.equal(s.doc.model.delimited.format.encoding, "windows-1252");
  const notes = h.fake.warnings.filter((w) => !w.modal);
  assert.equal(notes.length, 1, notes.map((w) => w.message).join(" | "));
  assert.match(notes[0].message, /Windows-1252/);
  assert.match(notes[0].message, /UTF-8/);
});

test("an edit Windows-1252 cannot hold, in a file that also holds UTF-8, keeps every other byte", async () => {
  const s = await h.open(mixedFile(), "f.csv");
  await s.edit(0, 0, 0, "日本");
  h.fake.warnings.length = 0;
  // The file would read differently when opened again: the save asks, and No writes nothing.
  h.fake.answers.push(undefined);
  await assert.rejects(s.provider.saveCustomDocument(s.doc), /cancel/i);
  assert.deepEqual([...fsRead(s.file)], [...mixedFile()], "nothing written on No");
  const asked = h.fake.warnings.filter((w) => w.modal);
  assert.equal(asked.length, 1);
  assert.match(asked[0].message, /opened again/);
  // Yes: only the edited field changes; José stays C3 A9, not C3 83 C2 A9.
  const out = Buffer.from(await s.save());
  const want = Buffer.concat([Buffer.from("日本,José,Köln\nx,"), latin("\x93q\x94,\x96\n")]);
  assert.equal(out.toString("hex"), want.toString("hex"));
});

test("a backup of such a file, restored and saved, writes the same bytes as a direct save", async () => {
  const s = await h.open(mixedFile(), "f.csv");
  await s.edit(0, 0, 0, "日本\u{1F600}");
  const direct = h.workbook.serializeModel(s.doc.model).bytes;
  const restored = h.workbook.parseModel(h.workbook.backupBytes(s.doc.model), "csv");
  assert.deepEqual(restored.sheets[0].cells, s.doc.model.sheets[0].cells);
  assert.equal(Buffer.from(h.workbook.serializeModel(restored).bytes).toString("hex"), Buffer.from(direct).toString("hex"));
  const want = Buffer.concat([Buffer.from("日本\u{1F600},José,Köln\nx,"), latin("\x93q\x94,\x96\n")]);
  assert.equal(Buffer.from(direct).toString("hex"), want.toString("hex"));
});

test("a save after which the file would be read in another encoding asks first", async () => {
  // Two UTF-8 letters and two stray bytes: read as UTF-8 with stray bytes.
  const bytes = new Uint8Array(Buffer.concat([Buffer.from("a,José\nb,Köln\nc,"), latin("\x93\x94\n")]));
  const s = await h.open(bytes, "f.csv");
  assert.equal(s.doc.model.delimited.format.strayBytes, true);
  // Without the José row the file has one UTF-8 letter and two stray bytes, and would read as Windows-1252.
  await s.send({ type: "structural", sheet: 0, op: "delRow", index: 0 });
  h.fake.warnings.length = 0;
  h.fake.answers.push(undefined);
  await assert.rejects(s.provider.saveCustomDocument(s.doc), /cancel/i);
  assert.deepEqual([...fsRead(s.file)], [...bytes], "nothing written on No");
  const asked = h.fake.warnings.filter((w) => w.modal);
  assert.equal(asked.length, 1);
  assert.match(asked[0].message, /Windows-1252/);
  assert.match(asked[0].message, /B1/);
  assert.match(asked[0].message, /KÃ¶ln/);
});

test("stray bytes an edit puts side by side are not saved silently as another character", async () => {
  // é and ü are UTF-8; C3 and A9 are stray bytes with an x between them.
  const bytes = new Uint8Array(Buffer.concat([Buffer.from("k,é,ü,"), latin("\xc3x\xa9\n")]));
  const s = await h.open(bytes, "f.csv");
  assert.equal(s.doc.model.sheets[0].cells[0][3], "\uDCC3x\uDCA9");
  await s.edit(0, 0, 3, "\uDCC3\uDCA9");
  h.fake.warnings.length = 0;
  h.fake.answers.push(undefined);
  await assert.rejects(s.provider.saveCustomDocument(s.doc), /cancel/i);
  assert.deepEqual([...fsRead(s.file)], [...bytes], "nothing written on No");
  const asked = h.fake.warnings.filter((w) => w.modal);
  assert.equal(asked.length, 1);
  assert.match(asked[0].message, /D1/);
  assert.match(asked[0].message, /"é"/);
});

test("a save that reads back the same does not ask", async () => {
  for (const bytes of [mixedFile(), new Uint8Array(Buffer.concat([Buffer.from("k,é,ü,"), latin("\x96\n")]))]) {
    const s = await h.open(bytes, "f.csv");
    await s.edit(0, 1, 0, "y");
    h.fake.warnings.length = 0;
    await s.save();
    assert.equal(h.fake.warnings.filter((w) => w.modal).length, 0);
  }
});

// ---- a first field that starts with U+FEFF

test("a first field that starts with U+FEFF is quoted when its row is written afresh, so it does not read as a BOM", async () => {
  // UTF-8: an edit of the row, and Save As .tsv.
  const s = await h.open(utf8('"﻿a",b\n'), "f.csv");
  assert.deepEqual(s.doc.model.sheets[0].cells, [["﻿a", "b"]]);
  const tsv = await s.saveAs("out.tsv");
  const back = h.workbook.parseModel(tsv, "tsv");
  assert.equal(back.delimited.format.bom, false);
  assert.deepEqual(back.sheets[0].cells, [["﻿a", "b"]]);
  await s.edit(0, 0, 1, "c");
  await s.edit(0, 0, 0, "﻿z");
  const csv = h.workbook.parseModel(await s.save(), "csv");
  assert.equal(csv.delimited.format.bom, false);
  assert.deepEqual(csv.sheets[0].cells, [["﻿z", "c"]]);
  // Windows-1252: the bytes EF BB BF at the start of a quoted first field.
  const w = await h.open(new Uint8Array(latin('"\xef\xbb\xbfx",\xe9\xe8\n')), "w.csv");
  assert.equal(w.doc.model.delimited.format.encoding, "windows-1252");
  const wt = h.workbook.parseModel(await w.saveAs("w.tsv"), "tsv");
  assert.equal(wt.delimited.format.bom, false);
  assert.deepEqual(wt.sheets[0].cells, w.doc.model.sheets[0].cells);
});

for (const target of ["out.xls", "out.xlsb"]) {
  test(`Save As ${target} from a UTF-8 file with a stray byte asks before writing it as a broken character`, async () => {
    const s = await h.open(strayFile(), "f.csv");
    const out = require("path").join(h.tmp, `${Math.random().toString(36).slice(2)}-${target}`);
    h.fake.warnings.length = 0;
    h.fake.answers.push(undefined);
    await assert.rejects(s.provider.saveCustomDocumentAs(s.doc, s.doc.uri.constructor.file(out)), /cancel/i);
    assert.equal(require("fs").existsSync(out), false, "nothing written on No");
    const asked = h.fake.warnings.filter((w) => w.modal);
    assert.equal(asked.length, 1);
    assert.match(asked[0].message, /B3/);
    assert.match(asked[0].message, /not the byte/);
  });
}

test("Save As .tsv that joins stray bytes when it quotes a field afresh asks first", async () => {
  // Read as Windows-1252 (one UTF-8 pair, C3 A9, and three other bytes): a quoted field with text after its
  // closing quote, "Ç"ƒÑ. Written afresh for TSV it loses its quotes, C7 83 turns into a UTF-8 character,
  // and the file would read as UTF-8 with stray bytes.
  const bytes = new Uint8Array(latin('"\xc7"\x83\xd1,\xc3\xa9\n'));
  const s = await h.open(bytes, "f.csv");
  assert.equal(s.doc.model.delimited.format.encoding, "windows-1252");
  const out = require("path").join(h.tmp, `${Math.random().toString(36).slice(2)}-out.tsv`);
  h.fake.warnings.length = 0;
  h.fake.answers.push(undefined);
  await assert.rejects(s.provider.saveCustomDocumentAs(s.doc, s.doc.uri.constructor.file(out)), /cancel/i);
  assert.equal(require("fs").existsSync(out), false, "nothing written on No");
  const asked = h.fake.warnings.filter((w) => w.modal);
  assert.equal(asked.length, 1);
  assert.match(asked[0].message, /opened again/);
});

test("a row that starts with U+FEFF and becomes the first row is quoted, so it does not read as a BOM", async () => {
  const s = await h.open(utf8("a,b\n﻿x,y\n"), "f.csv");
  await s.send({ type: "structural", sheet: 0, op: "delRow", index: 0 });
  const back = h.workbook.parseModel(await s.save(), "csv");
  assert.equal(back.delimited.format.bom, false);
  assert.deepEqual(back.sheets[0].cells, [["﻿x", "y"]]);
});

// ---- a question or note answered once still names cells it has not named

test("the reread question comes again for a cell it did not name before", async () => {
  const bytes = new Uint8Array(Buffer.concat([Buffer.from("id,name\n1,Renée Zürich\n2,"), Buffer.from([0x93, 0x94, 0x96, 0x97, 0x91, 0x92, 0x85, 0x86, 0x87, 0x88, 0x0a])]));
  const s = await h.open(bytes, "f.csv");
  assert.equal(s.doc.model.delimited.format.encoding, "windows-1252");
  for (let c = 0; c < 7; c++) await s.edit(0, 3, c, `→${c}`);
  h.fake.warnings.length = 0;
  await s.save();
  assert.equal(h.fake.warnings.filter((w) => w.modal).length, 1, "asked the first time");
  await s.edit(0, 3, 6, "plain");
  await s.edit(0, 3, 7, "→new");
  h.fake.warnings.length = 0;
  h.fake.answers.push(undefined);
  await assert.rejects(s.provider.saveCustomDocument(s.doc), /cancel/i);
  const asked = h.fake.warnings.filter((w) => w.modal);
  assert.equal(asked.length, 1, "asked again for H4");
  assert.match(asked[0].message, /H4/);
});

test("the stray-byte question for a workbook Save As comes again for a new cell", async () => {
  const s = await h.open(strayFile(), "f.csv");
  const out = require("path").join(h.tmp, `${Math.random().toString(36).slice(2)}-same.xlsx`);
  const target = s.doc.uri.constructor.file(out);
  h.fake.warnings.length = 0;
  await s.provider.saveCustomDocumentAs(s.doc, target);
  assert.equal(h.fake.warnings.filter((w) => w.modal).length, 1);
  await s.edit(0, 0, 0, "n\uDC97");
  h.fake.warnings.length = 0;
  h.fake.answers.push(undefined);
  await assert.rejects(s.provider.saveCustomDocumentAs(s.doc, target), /cancel/i);
  const asked = h.fake.warnings.filter((w) => w.modal);
  assert.equal(asked.length, 1);
  assert.match(asked[0].message, /A1/);
  assert.doesNotMatch(asked[0].message, /B3/);
});

test("a file whose first UTF-8 letter comes after many Windows-1252 bytes keeps its bytes when an edit needs UTF-8", async () => {
  // 70 bytes that are not UTF-8 before José: the open stops looking for UTF-8 letters early.
  const bytes = new Uint8Array(Buffer.concat([latin("a," + "\x93".repeat(70) + "\n"), Buffer.from("b,José\n")]));
  const s = await h.open(bytes, "f.csv");
  assert.equal(s.doc.model.delimited.format.encoding, "windows-1252");
  await s.edit(0, 2, 0, "→");
  const want = Buffer.concat([latin("a," + "\x93".repeat(70) + "\n"), Buffer.from("b,José\n→\n")]);
  const direct = Buffer.from(h.workbook.serializeModel(s.doc.model).bytes);
  assert.equal(direct.toString("hex"), want.toString("hex"), "José stays C3 A9 and the arrow is UTF-8");
  const restored = h.workbook.parseModel(h.workbook.backupBytes(s.doc.model), "csv");
  assert.equal(Buffer.from(h.workbook.serializeModel(restored).bytes).toString("hex"), want.toString("hex"), "a restored backup writes the same");
});

test("the quick check of how a saved file reads back agrees with reading it back", () => {
  // A small random generator, seeded so a failure can be repeated.
  let seed = 12345;
  const rand = (n) => {
    // mulberry32
    seed = (seed + 0x6d2b79f5) | 0;
    let t = Math.imul(seed ^ (seed >>> 15), 1 | seed);
    t = (t + Math.imul(t ^ (t >>> 7), 61 | t)) ^ t;
    return (((t ^ (t >>> 14)) >>> 0) % n);
  };
  const pieces = [() => latin("a"), () => latin("b"), () => Buffer.from("é"), () => Buffer.from("ü"), () => latin("\x93"), () => latin("\xc3"), () => latin("\xa9"), () => latin("\x96"), () => latin("\x93".repeat(rand(2) ? 30 : 70)), () => latin("\xff\xfe"), () => latin("\xfe\xff"), () => latin("\xef\xbb\xbf")];
  const cellText = ["x", "é", "→", "\uDCC3", "\uDCA9", "Ã", "©", "“", ""];
  const wb = h.workbook;
  let checked = 0;
  for (let trial = 0; trial < 400; trial++) {
    const lines = [];
    for (let r = 0, n = 1 + rand(4); r < n; r++) {
      const fields = [];
      for (let c = 0, m = 1 + rand(3); c < m; c++) fields.push(Buffer.concat(Array.from({ length: rand(4) }, () => pieces[rand(pieces.length)]())));
      lines.push(Buffer.concat(fields.flatMap((f, i) => (i ? [latin(","), f] : [f]))));
    }
    const bytes = new Uint8Array(Buffer.concat(lines.flatMap((l) => [l, latin("\n")])));
    const model = wb.parseModel(bytes, "csv");
    const cells = model.sheets[0].cells;
    for (let e = 0, k = 1 + rand(3); e < k; e++) {
      const op = rand(4);
      // A row insert or delete moves the row arrays, as the editor does.
      if (op === 0 && cells.length > 1) wb.structuralStep(cells, "delRow", rand(cells.length))?.redo(cells);
      else if (op === 1) wb.structuralStep(cells, "addRow", rand(cells.length + 1))?.redo(cells);
      else {
        const r = rand(cells.length);
        const row = cells[r];
        const c = rand(Math.max(1, row.length));
        let v = "";
        for (let i = 0, n = rand(3); i < n; i++) v += cellText[rand(cellText.length)];
        row[c] = v;
      }
    }
    let result;
    try {
      result = wb.serializeModel(model);
    } catch {
      continue;
    }
    if (result.encoding) continue;
    const f = model.delimited.format;
    if (f.encoding !== "windows-1252" && !f.strayBytes) continue;
    const back = wb.parseModel(result.bytes, "csv");
    const same = JSON.stringify(back.sheets[0].cells) === JSON.stringify(model.sheets[0].cells) && back.delimited.format.bom === f.bom;
    assert.equal(result.rereadWarning === undefined, same, `trial ${trial}: ${Buffer.from(bytes).toString("hex")} -> ${Buffer.from(result.bytes).toString("hex")}`);
    checked++;
  }
  assert.ok(checked > 150, `${checked} saves checked`);
});
