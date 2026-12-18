// Fix round 1, item 1: checkPackage read whichever zip directory fflate found, so a deck that
// two zip readers read two ways passed it when the other reading links to outside files. The
// PowerPoint path now refuses a deck whose zip layout is not unambiguous (as invalid-package,
// so it is shown as its slide text). Every deck here is built in the test; PowerPoint is never
// started. The second half shows that the layouts ordinary writers produce still pass.
const { test } = require("node:test");
const assert = require("node:assert/strict");
const path = require("path");
const { zipSync, strToU8, unzipSync, Zip, ZipDeflate, ZipPassThrough } = require("fflate");
const lib = require(path.join(__dirname, "..", "dist", "powerpoint.js"));
const zlib = require("zlib");
const { writeZip, extraField, u64s, rawEntries, endRecord: rawEnd } = require("./helpers/zip-writer");

const PKG = "http://schemas.openxmlformats.org/package/2006/relationships";
const REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const P = "http://schemas.openxmlformats.org/presentationml/2006/main";
const A = "http://schemas.openxmlformats.org/drawingml/2006/main";
const rels = (list) => `<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="${PKG}">${list.join("")}</Relationships>`;
const SLIDE_RELS = "ppt/slides/_rels/slide1.xml.rels";

/** The parts of a one-slide deck as [name, text]; `linked` adds a picture fetched from a network share. */
function deckParts(linked) {
  const extra = linked ? `<Relationship Id="rId9" Type="${REL}/image" Target="\\\\files.example\\share\\logo.png" TargetMode="External"/>` : "";
  const pic = linked ? '<p:pic><p:nvPicPr><p:cNvPr id="3" name="Logo"/><p:cNvPicPr/><p:nvPr/></p:nvPicPr><p:blipFill><a:blip r:link="rId9"/></p:blipFill><p:spPr/></p:pic>' : "";
  return [
    [
      "[Content_Types].xml",
      '<?xml version="1.0" encoding="UTF-8"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/></Types>',
    ],
    ["_rels/.rels", rels([`<Relationship Id="rId1" Type="${REL}/officeDocument" Target="ppt/presentation.xml"/>`])],
    ["ppt/presentation.xml", `<p:presentation xmlns:p="${P}" xmlns:r="${REL}"><p:sldIdLst><p:sldId id="256" r:id="rId1"/></p:sldIdLst></p:presentation>`],
    ["ppt/_rels/presentation.xml.rels", rels([`<Relationship Id="rId1" Type="${REL}/slide" Target="slides/slide1.xml"/>`])],
    ["ppt/slides/slide1.xml", `<p:sld xmlns:p="${P}" xmlns:a="${A}" xmlns:r="${REL}"><p:cSld><p:spTree>${pic}</p:spTree></p:cSld></p:sld>`],
    [SLIDE_RELS, rels([extra])],
  ];
}
const fflateDeck = (linked, level = 6) => Buffer.from(zipSync(Object.fromEntries(deckParts(linked).map(([k, v]) => [k, strToU8(v)])), { level }));

const code = (bytes) => lib.checkPackage(new Uint8Array(bytes))?.code;
/** What fflate, the reader the rest of the check uses, finds in the slide's relationships. */
const fflateReads = (bytes) => (/TargetMode="External"/.test(Buffer.from(unzipSync(new Uint8Array(bytes))[SLIDE_RELS] ?? []).toString()) ? "linked" : "clean");

// ---------------------------------------------------------------------------- pieces of a zip

/** A plain zip (no comment, no zip64) split at its end record. */
function split(z) {
  const e = z.length - 22;
  assert.equal(z.readUInt32LE(e), 0x06054b50);
  return { body: z.subarray(0, e), count: z.readUInt16LE(e + 10), cdSize: z.readUInt32LE(e + 12), cdOff: z.readUInt32LE(e + 16) };
}
/** Each directory record of a plain zip: where it starts, its name and its local header offset. */
function records(z) {
  const { count, cdOff } = split(z);
  const out = [];
  let o = cdOff;
  for (let i = 0; i < count; i++) {
    const n = z.readUInt16LE(o + 28);
    out.push({ at: o, name: z.toString("latin1", o + 46, o + 46 + n), local: z.readUInt32LE(o + 42) });
    o += 46 + n + z.readUInt16LE(o + 30) + z.readUInt16LE(o + 32);
  }
  return out;
}
/** The body with every directory record's local header offset moved by `delta`. */
function shift(body, cdOff, count, delta) {
  const b = Buffer.from(body);
  let o = cdOff;
  for (let i = 0; i < count; i++) {
    b.writeUInt32LE(b.readUInt32LE(o + 42) + delta, o + 42);
    o += 46 + b.readUInt16LE(o + 28) + b.readUInt16LE(o + 30) + b.readUInt16LE(o + 32);
  }
  return b;
}
function endRecord(count, cdSize, cdOff, commentLength = 0) {
  const r = Buffer.alloc(22);
  r.writeUInt32LE(0x06054b50, 0);
  r.writeUInt16LE(count, 8);
  r.writeUInt16LE(count, 10);
  r.writeUInt32LE(cdSize, 12);
  r.writeUInt32LE(cdOff, 16);
  r.writeUInt16LE(commentLength, 20);
  return r;
}
function zip64Tail(count, cdSize, cdOff, at) {
  const rec = Buffer.alloc(56);
  rec.writeUInt32LE(0x06064b50, 0);
  rec.writeBigUInt64LE(44n, 4);
  rec.writeUInt16LE(45, 12);
  rec.writeUInt16LE(45, 14);
  rec.writeBigUInt64LE(BigInt(count), 24);
  rec.writeBigUInt64LE(BigInt(count), 32);
  rec.writeBigUInt64LE(BigInt(cdSize), 40);
  rec.writeBigUInt64LE(BigInt(cdOff), 48);
  const loc = Buffer.alloc(20);
  loc.writeUInt32LE(0x07064b50, 0);
  loc.writeBigUInt64LE(BigInt(at), 8);
  loc.writeUInt32LE(1, 16);
  return Buffer.concat([rec, loc]);
}

// ---------------------------------------------------------------------------- refused

test("two directories, the 32-bit end record pointing at a linked one and a zip64 locator at a clean one, are refused", () => {
  const H = split(fflateDeck(true));
  const B = split(fflateDeck(false));
  const bBody = shift(B.body, B.cdOff, B.count, H.body.length);
  const z64At = H.body.length + bBody.length;
  const file = Buffer.concat([H.body, bBody, zip64Tail(B.count, B.cdSize, H.body.length + B.cdOff, z64At), endRecord(H.count, H.cdSize, H.cdOff)]);
  // fflate follows the locator and reads the clean directory; a reader that uses zip64 only for
  // 0xFFFF / 0xFFFFFFFF fields reads the linked one.
  assert.equal(fflateReads(file), "clean");
  assert.equal(code(file), "invalid-package");
});

test("a clean zip in front with a linked zip appended after it is refused", () => {
  const hz = fflateDeck(true);
  const hs = split(hz);
  const B = split(fflateDeck(false));
  assert.equal(B.count, hs.count);
  assert.ok(B.cdOff <= hs.cdOff);
  // The clean deck sits where the linked deck's own offsets point when read from the file start.
  const prefix = Buffer.concat([B.body.subarray(0, B.cdOff), Buffer.alloc(hs.cdOff - B.cdOff, 0x20), B.body.subarray(B.cdOff)]);
  const file = Buffer.concat([prefix, hz]);
  // fflate reads offsets from the file start, so the clean prefix; a reader that corrects for
  // leading bytes reads the linked zip.
  assert.equal(fflateReads(file), "clean");
  assert.equal(code(file), "invalid-package");
});

test("a 32-bit end record that lists no entries, with a zip64 record that lists the linked ones, is refused", () => {
  const H = split(fflateDeck(true));
  const file = Buffer.concat([H.body, zip64Tail(H.count, H.cdSize, H.cdOff, H.body.length), endRecord(0, 0, 0)]);
  // fflate stops at the zero count and finds no parts at all.
  assert.deepEqual(Object.keys(unzipSync(new Uint8Array(file))), []);
  assert.equal(code(file), "invalid-package");
});

test("an end record that is not the only one, or whose comment does not end at the end of the file, is refused", () => {
  const H = split(fflateDeck(true));
  const B = split(fflateDeck(false));
  // The linked deck's end record, then a comment holding an end record for a clean directory
  // placed after the linked one: fflate takes the last end record it finds.
  const bBody = shift(B.body, B.cdOff, B.count, H.body.length);
  const fake = endRecord(B.count, B.cdSize, H.body.length + B.cdOff);
  const file = Buffer.concat([H.body, bBody, endRecord(H.count, H.cdSize, H.cdOff, fake.length), fake]);
  assert.equal(fflateReads(file), "clean");
  assert.equal(code(file), "invalid-package");
  // Bytes after the end record that its comment length does not cover.
  const plain = fflateDeck(false);
  assert.equal(code(plain), undefined);
  assert.equal(code(Buffer.concat([plain, Buffer.from("trailing")])), "invalid-package");
  // A comment length that runs past the end of the file.
  const long = Buffer.from(plain);
  long.writeUInt16LE(4, long.length - 2);
  assert.equal(code(long), "invalid-package");
});

test("entry counts that differ, or a directory the count does not fill exactly, are refused", () => {
  const z = fflateDeck(true);
  const e = z.length - 22;
  // The per-disk count (fflate's) one short of the total, which other readers use.
  const counts = Buffer.from(z);
  counts.writeUInt16LE(counts.readUInt16LE(e + 8) - 1, e + 8);
  assert.equal(code(counts), "invalid-package");
  // One record fewer than the directory holds, in both counts: the linked relationships part is
  // the last record, so fflate does not see it, and a reader that walks the directory to its
  // stated size does.
  const recs = records(z);
  assert.equal(recs[recs.length - 1].name, SLIDE_RELS);
  const short = Buffer.from(z);
  short.writeUInt16LE(recs.length - 1, e + 8);
  short.writeUInt16LE(recs.length - 1, e + 10);
  assert.equal(fflateReads(short), "clean");
  assert.equal(code(short), "invalid-package");
});

test("a directory record without its signature is refused", () => {
  const z = Buffer.from(fflateDeck(false));
  z.writeUInt32LE(0, records(z)[2].at);
  assert.equal(code(z), "invalid-package");
});

test("a deck whose first local header is not at the start of the file is refused", () => {
  const z = fflateDeck(false);
  const s = split(z);
  const lead = Buffer.from("PK\x03\x04 leading bytes", "latin1");
  // Every offset moved by the leading bytes, so a reader that takes them as they are finds
  // every entry.
  const body = shift(s.body, s.cdOff, s.count, lead.length);
  const file = Buffer.concat([lead, body, endRecord(s.count, s.cdSize, s.cdOff + lead.length)]);
  assert.equal(Object.keys(unzipSync(new Uint8Array(file))).length, s.count);
  assert.equal(code(file), "invalid-package");
});

test("a local header whose signature or name differs from its directory record is refused", () => {
  const z = fflateDeck(true);
  const rec = records(z).find((r) => r.name === SLIDE_RELS);
  // A reader that walks the local headers sees ppt/slides/_rels/slide2.xml.rels.
  const renamed = Buffer.from(z);
  renamed.write("2", rec.local + 30 + SLIDE_RELS.indexOf("1"), "latin1");
  assert.equal(code(renamed), "invalid-package");
  const unsigned = Buffer.from(z);
  unsigned.writeUInt32LE(0, rec.local);
  assert.equal(code(unsigned), "invalid-package");
});

test("0xFFFF or 0xFFFFFFFF fields with no zip64 locator, or a locator with no zip64 record where it points, are refused", () => {
  const z = fflateDeck(false);
  const e = z.length - 22;
  const sentinel = Buffer.from(z);
  sentinel.writeUInt16LE(0xffff, e + 8);
  sentinel.writeUInt16LE(0xffff, e + 10);
  assert.equal(code(sentinel), "invalid-package");
  // Sizes in a directory record as 0xFFFFFFFF, in a zip with no zip64 record.
  const rec = records(z)[0];
  const sizes = Buffer.from(z);
  sizes.writeUInt32LE(0xffffffff, rec.at + 24);
  assert.equal(code(sizes), "invalid-package");
  // A locator that points at bytes that are not a zip64 record.
  const s = split(z);
  const loc = Buffer.alloc(20);
  loc.writeUInt32LE(0x07064b50, 0);
  loc.writeBigUInt64LE(0n, 8);
  loc.writeUInt32LE(1, 16);
  const nowhere = Buffer.concat([s.body, loc, endRecord(s.count, s.cdSize, s.cdOff)]);
  assert.equal(code(nowhere), "invalid-package");
});

test("entry names a reader could read another way are refused: control bytes, or non-ASCII not marked UTF-8 in both headers", () => {
  const renamed = (from, to) => deckParts(true).map(([name, text]) => [name === from ? to : name, text]);
  // A reader in C may end the name at the NUL and find the slide's relationships part.
  assert.equal(code(writeZip(renamed(SLIDE_RELS, `${SLIDE_RELS}\u0000.txt`))), "invalid-package");
  assert.equal(code(writeZip(renamed(SLIDE_RELS, `${SLIDE_RELS}\n`))), "invalid-package");
  // Bytes over 0x7F without the UTF-8 flag read as Latin-1 here and as code page 437 elsewhere.
  const accented = renamed("ppt/slides/slide1.xml", "ppt/slides/diapositive\u00e9.xml");
  assert.equal(code(writeZip(accented)), "invalid-package");
  assert.equal(code(writeZip(accented, { utf8: true, localUtf8: false })), "invalid-package");
  // Marked UTF-8 in both headers, the name has one reading, and the link check runs on it.
  assert.equal(code(writeZip(accented, { utf8: true })), "external-links");
});

test("a directory record with two zip64 extra fields is refused (readers take the first or the last)", () => {
  assert.equal(code(writeZip(deckParts(false), { zip64: "sentinel" })), undefined);
  assert.equal(code(writeZip(deckParts(false), { zip64: "sentinel", directoryExtra: extraField(1, u64s([1, 1, 1])) })), "invalid-package");
  // Extra fields that run past their stated length, in a record that needs its zip64 field.
  assert.equal(code(writeZip(deckParts(false), { zip64: "sentinel", directoryExtra: Buffer.from([0x99, 0x99, 0x10, 0x00]) })), "invalid-package");
});

// ---------------------------------------------------------------------------- fix round 2, B and C
// Every byte before the directory must be a local header, its data, or its data descriptor, in
// the order of the local header offsets, and each local header must say what its directory
// record says. Then an end record signature inside an entry's data or inside the directory is
// not a rival end record.

const HOSTILE_RELS = rels([`<Relationship Id="rId9" Type="${REL}/image" Target="\\\\files.example\\share\\logo.png" TargetMode="External"/>`]);
/** The deck's parts as raw entries, deflated with their CRCs; `change[name](raw, data, crc)` gives fields to replace. */
function rawDeck(linked, change = {}, comment) {
  const entries = deckParts(linked).map(([name, text]) => {
    const raw = Buffer.from(text, "utf8");
    const data = zlib.deflateRawSync(raw);
    const crc = zlib.crc32(raw);
    return { name, data, method: 8, crc, local: [data.length, raw.length], cd: [data.length, raw.length], ...(change[name]?.(raw, data, crc) ?? {}) };
  });
  const z = rawEntries(entries);
  return Buffer.concat([z.body, rawEnd(z, comment)]);
}
/** A stored local entry for the slide's relationships with an outside picture, as bytes alone. */
function hiddenEntry() {
  const raw = Buffer.from(HOSTILE_RELS, "utf8");
  const z = rawEntries([{ name: SLIDE_RELS, data: raw, method: 0, crc: zlib.crc32(raw), local: [raw.length, raw.length], cd: [raw.length, raw.length] }]);
  return z.body.subarray(0, z.cdOff);
}
const signedDescriptor = (crc, compressed, original) => {
  const d = Buffer.alloc(16);
  d.writeUInt32LE(0x08074b50, 0);
  d.writeUInt32LE(crc >>> 0, 4);
  d.writeUInt32LE(compressed, 8);
  d.writeUInt32LE(original, 12);
  return d;
};

test("fix round 2, B: the raw deck builder gives a deck that passes, so each change below is what is refused", () => {
  assert.equal(code(rawDeck(false)), undefined);
  assert.equal(code(rawDeck(true)), "external-links");
});

test("fix round 2, B: a local header hidden in a gap, before the directory or between entries, is refused", () => {
  // A reader that walks the local headers (Java's ZipInputStream) reads the hidden linked copy.
  const last = deckParts(false)[deckParts(false).length - 1][0];
  assert.equal(code(rawDeck(false, { [last]: () => ({ after: hiddenEntry() }) })), "invalid-package");
  assert.equal(code(rawDeck(false, { "ppt/presentation.xml": () => ({ after: hiddenEntry() }) })), "invalid-package");
  // Any bytes between entries, not only a local header.
  assert.equal(code(rawDeck(false, { "ppt/presentation.xml": () => ({ after: Buffer.alloc(8) }) })), "invalid-package");
});

test("fix round 2, B: a local header that differs from its directory record in method, flags, CRC or sizes is refused", () => {
  const cases = {
    "stored in the directory, deflated in the local header": (raw, data) => ({ cdMethod: 0, cd: [data.length, data.length] }),
    "the UTF-8 flag in the directory only": () => ({ flags: 0x800, localFlags: 0 }),
    "another CRC in the local header": (raw, data, crc) => ({ localCrc: crc ^ 1 }),
    "other sizes in the local header": (raw, data) => ({ local: [data.length, raw.length + 1] }),
    "a stored entry with other sizes in the local header": (raw) => ({ data: raw, method: 0, local: [3, 3], cd: [raw.length, raw.length] }),
  };
  for (const [what, change] of Object.entries(cases)) assert.equal(code(rawDeck(false, { [SLIDE_RELS]: change })), "invalid-package", what);
});

test("fix round 2, B: an encrypted entry is refused, flagged in both headers or in one", () => {
  for (const flags of [0x1, 0x41, 0x2001]) assert.equal(code(rawDeck(false, { [SLIDE_RELS]: () => ({ flags }) })), "invalid-package", `flags ${flags}`);
  assert.equal(code(rawDeck(false, { [SLIDE_RELS]: () => ({ flags: 0, localFlags: 1 }) })), "invalid-package", "local header only");
});

test("fix round 2, B: a data descriptor whose CRC or sizes differ from the directory, or that is missing, is refused", () => {
  const descriptorDeck = (descriptor) =>
    rawDeck(false, { [SLIDE_RELS]: (raw, data, crc) => ({ flags: 8, local: [0, 0], localCrc: 0, after: descriptor(raw, data, crc) }) });
  assert.equal(code(descriptorDeck((raw, data, crc) => signedDescriptor(crc, data.length, raw.length))), undefined, "a matching descriptor passes");
  assert.equal(code(descriptorDeck((raw, data, crc) => signedDescriptor(crc, 5, 7))), "invalid-package", "other sizes");
  assert.equal(code(descriptorDeck((raw, data, crc) => signedDescriptor(crc ^ 1, data.length, raw.length))), "invalid-package", "another CRC");
  assert.equal(code(descriptorDeck(() => Buffer.alloc(0))), "invalid-package", "no descriptor");
});

test("fix round 2, B: a part whose data does not match its CRC is refused when it is read", () => {
  // Both headers give the same wrong CRC: only reading the data finds it.
  assert.equal(code(rawDeck(false, { [SLIDE_RELS]: () => ({ crc: 0x12345678 }) })), "invalid-package");
  assert.equal(code(rawDeck(false, { "ppt/slides/slide1.xml": (raw) => ({ data: raw, method: 0, crc: 0x12345678, local: [raw.length, raw.length], cd: [raw.length, raw.length] }) })), "invalid-package");
});

test("fix round 2, C: an end record signature inside an entry's data or inside the directory is accepted", () => {
  // As in PowerPoint's chart decks: the embedded workbook is stored, so its own end record is in
  // the deck's bytes, here within the last 64 KB.
  const embedded = zipSync({ "xl/workbook.xml": strToU8("<workbook/>") });
  const withWorkbook = (linked, opts, after = []) => writeZip([...deckParts(linked), ["ppt/embeddings/Microsoft_Excel_Worksheet1.xlsx", Buffer.from(embedded)], ...after], opts);
  assert.equal(code(withWorkbook(false, { stored: true })), undefined);
  assert.equal(code(withWorkbook(true, { stored: true })), "external-links");
  // Stored in the middle of a deck under 64 KB.
  const middle = writeZip([["ppt/embeddings/Microsoft_Excel_Worksheet1.xlsx", Buffer.from(embedded)], ...deckParts(false)], { stored: true });
  assert.ok(middle.length < 65536);
  assert.equal(code(middle), undefined);
  // Deflated, as before.
  assert.equal(code(withWorkbook(false, {})), undefined);
  // In the directory: an extra field of each record that holds the signature.
  const inDirectory = writeZip(deckParts(false), { directoryExtra: extraField(0x9999, Buffer.from([0x50, 0x4b, 0x05, 0x06, 0, 0, 0, 0])) });
  assert.equal(code(inDirectory), undefined);
});

test("fix round 2, C: an end record signature anywhere else, in the comment, after the end record or in a local header, is refused", () => {
  const sig = Buffer.from([0x50, 0x4b, 0x05, 0x06]);
  assert.equal(code(rawDeck(false, {}, Buffer.concat([Buffer.from("note "), sig, Buffer.alloc(18)]))), "invalid-package", "in the comment");
  assert.equal(code(Buffer.concat([rawDeck(false), sig])), "invalid-package", "after the end record");
  assert.equal(code(rawDeck(false, { [SLIDE_RELS]: () => ({ localExtra: extraField(0x9999, sig), cdExtra: extraField(0x9999, sig) }) })), "invalid-package", "in a local header");
});

test("fix round 2, C: up to 16 bytes of NUL, tab, line feed, carriage return or space after the end record are accepted", () => {
  const plain = fflateDeck(false);
  // Three decks saved by PowerPoint 2007 and 2010 end with one line feed after the end record.
  assert.equal(code(Buffer.concat([plain, Buffer.from("\n")])), undefined);
  assert.equal(code(Buffer.concat([fflateDeck(true), Buffer.from("\n")])), "external-links");
  assert.equal(code(Buffer.concat([plain, Buffer.from("\0\t\n\r \0\t\n\r \0\t\n\r \0")])), undefined, "16 bytes");
  assert.equal(code(Buffer.concat([plain, Buffer.alloc(17)])), "invalid-package", "17 bytes");
  assert.equal(code(Buffer.concat([plain, Buffer.from("\nx")])), "invalid-package", "another byte");
});

/**
 * A deck with a stored embedded workbook, `trailing` NUL bytes after its end record, and another
 * end record, either at the end of the workbook's data ("data") or in an extra field of the last
 * directory record ("directory"). That other record's comment length is set so that its comment,
 * then `slack` more bytes, reach the end of the file (a negative slack: past it).
 */
function rivalEnd(where, slack, trailing = 8) {
  const build = (commentLength) => {
    const fake = Buffer.alloc(22);
    fake.writeUInt32LE(0x06054b50, 0);
    fake.writeUInt16LE(commentLength, 20);
    const book = where === "data" ? Buffer.concat([Buffer.from("workbook bytes "), fake]) : Buffer.from("workbook bytes");
    const entries = deckParts(false).map(([name, text]) => {
      const raw = Buffer.from(text, "utf8");
      const data = zlib.deflateRawSync(raw);
      return { name, data, method: 8, crc: zlib.crc32(raw), local: [data.length, raw.length], cd: [data.length, raw.length] };
    });
    entries.push({
      name: "ppt/embeddings/Microsoft_Excel_Worksheet1.xlsx",
      data: book,
      method: 0,
      crc: zlib.crc32(book),
      local: [book.length, book.length],
      cd: [book.length, book.length],
      ...(where === "directory" ? { cdExtra: extraField(0x9999, fake) } : {}),
    });
    const z = rawEntries(entries);
    // The workbook's data ends where the directory starts; its extra field ends the directory.
    const fakeAt = where === "data" ? z.cdOff - 22 : z.cdOff + z.cdSize - 22;
    return { bytes: Buffer.concat([z.body, rawEnd(z), Buffer.alloc(trailing)]), fakeAt };
  };
  const first = build(0);
  const commentLength = first.bytes.length - slack - (first.fakeAt + 22);
  assert.ok(commentLength >= 0 && commentLength <= 0xffff);
  return build(commentLength);
}
/** Where a strict reader finds the end record: the last one whose comment ends exactly at the end of the file. */
function strictEnd(bytes) {
  for (let p = bytes.length - 22; p >= 0; p--) if (bytes.readUInt32LE(p) === 0x06054b50 && p + 22 + bytes.readUInt16LE(p + 20) === bytes.length) return p;
  return -1;
}

test("fix round 3, 2: another end record whose comment, with up to 16 bytes after it, reaches the end of the file is refused, in an entry's data or in the directory", () => {
  for (const where of ["data", "directory"]) {
    // Eight NULs after the end record, which this reader accepts: a strict reader, which wants
    // the comment to end at the end of the file, takes the other record instead.
    const deck = rivalEnd(where, 0);
    assert.equal(strictEnd(deck.bytes), deck.fakeAt, where);
    assert.equal(code(deck.bytes), "invalid-package", `${where}: reaches the end`);
    for (let slack = 1; slack <= 16; slack++) assert.equal(code(rivalEnd(where, slack).bytes), "invalid-package", `${where}: ${slack} bytes short`);
    // No bytes after the end record: both reach the end; a reader that scans forward takes the other one.
    assert.equal(code(rivalEnd(where, 0, 0).bytes), "invalid-package", `${where}: no trailing bytes`);
  }
  assert.match(lib.zipLayoutProblem(new Uint8Array(rivalEnd("data", 0).bytes)), /another end of central directory record whose comment reaches the end of the file/);
});

test("fix round 3, 2: another end record whose comment falls 17 bytes or more short of the end of the file, or runs past it, is still accepted", () => {
  for (const where of ["data", "directory"]) {
    for (const slack of [17, 20, 30]) assert.equal(code(rivalEnd(where, slack).bytes), undefined, `${where}: ${slack} bytes short`);
    assert.equal(code(rivalEnd(where, -1).bytes), undefined, `${where}: one byte past the end`);
  }
});

test("a zip with no entries is refused", () => {
  assert.equal(code(endRecord(0, 0, 0)), "invalid-package");
});

// ---------------------------------------------------------------------------- still accepted

/** Each shape of zip this check accepts, built twice: a clean deck passes, a linked one is still caught. */
const SHAPES = {
  "fflate, deflated": (linked) => fflateDeck(linked),
  "fflate, stored": (linked) => fflateDeck(linked, 0),
  "written field by field": (linked) => writeZip(deckParts(linked)),
  "stored entries": (linked) => writeZip(deckParts(linked), { stored: true }),
  "data descriptors with their signature": (linked) => writeZip(deckParts(linked), { descriptor: "signed" }),
  "data descriptors without a signature": (linked) => writeZip(deckParts(linked), { descriptor: "bare" }),
  "zip64: 0xFFFF / 0xFFFFFFFF fields and zip64 extra fields": (linked) => writeZip(deckParts(linked), { zip64: "sentinel" }),
  "zip64: 32-bit fields equal to the zip64 values": (linked) => writeZip(deckParts(linked), { zip64: "equal" }),
  "zip64 with data descriptors": (linked) => writeZip(deckParts(linked), { zip64: "sentinel", descriptor: "signed" }),
  "an archive comment": (linked) => writeZip(deckParts(linked), { comment: "Saved by a test" }),
  "a comment the length of the largest one allowed": (linked) => writeZip(deckParts(linked), { comment: "c".repeat(0xffff) }),
  "directory records in another order than the entries": (linked) => writeZip(deckParts(linked), { order: [5, 0, 3, 1, 4, 2] }),
  "folder entries": (linked) => writeZip([["ppt/", ""], ...deckParts(linked), ["ppt/media/", ""]], { stored: true }),
  "extra fields, longer in the local headers": (linked) => writeZip(deckParts(linked), { extras: true }),
  "the UTF-8 name flag": (linked) => writeZip(deckParts(linked), { utf8: true }),
  "fflate's streaming writer (data descriptors, mixed methods)": (linked) => {
    const chunks = [];
    const z = new Zip((err, chunk) => {
      if (err) throw err;
      chunks.push(chunk);
    });
    deckParts(linked).forEach(([name, text], i) => {
      const f = i % 2 ? new ZipPassThrough(name) : new ZipDeflate(name, { level: 6 });
      z.add(f);
      f.push(strToU8(text), true);
    });
    z.end();
    return Buffer.concat(chunks);
  },
};

for (const [shape, build] of Object.entries(SHAPES)) {
  test(`accepted: ${shape}`, () => {
    const clean = build(false);
    const linked = build(true);
    assert.equal(fflateReads(clean), "clean");
    assert.equal(fflateReads(linked), "linked");
    assert.equal(lib.zipLayoutProblem(new Uint8Array(clean)), undefined);
    assert.equal(code(clean), undefined);
    assert.equal(code(linked), "external-links");
  });
}

test("accepted: jszip, with and without streamed entries (data descriptors)", async () => {
  const JSZip = require("jszip");
  for (const streamFiles of [false, true]) {
    for (const linked of [false, true]) {
      const zip = new JSZip();
      for (const [name, text] of deckParts(linked)) zip.file(name, text);
      const bytes = await zip.generateAsync({ type: "uint8array", compression: "DEFLATE", streamFiles });
      assert.equal(lib.zipLayoutProblem(bytes), undefined, `streamFiles ${streamFiles}`);
      assert.equal(code(bytes), linked ? "external-links" : undefined, `streamFiles ${streamFiles}, linked ${linked}`);
    }
  }
});

let yazl;
try {
  yazl = require("yazl");
} catch {
  yazl = undefined;
}
test("accepted: yazl with zip64 forced on every entry", yazl ? {} : { skip: "yazl (installed with @vscode/vsce) is not present" }, async () => {
  for (const linked of [false, true]) {
    const zip = new yazl.ZipFile();
    for (const [name, text] of deckParts(linked)) zip.addBuffer(Buffer.from(text), name, { forceZip64Format: true, mtime: new Date(Date.UTC(2020, 0, 1)) });
    zip.end({ forceZip64Format: true });
    const chunks = [];
    for await (const chunk of zip.outputStream) chunks.push(chunk);
    const bytes = new Uint8Array(Buffer.concat(chunks));
    // It really is zip64: a locator sits right before the end record.
    assert.equal(Buffer.from(bytes).readUInt32LE(bytes.length - 22 - 20), 0x07064b50);
    assert.equal(lib.zipLayoutProblem(bytes), undefined);
    assert.equal(code(bytes), linked ? "external-links" : undefined);
  }
});
