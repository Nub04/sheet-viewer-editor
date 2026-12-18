// Workbooks that make SheetJS build far more than they hold, for the tests of the read worker
// (test/hostile-read.test.js). Each holds one shared formula whose text SheetJS copies, shifted,
// into every cell that uses it. Built here; no file from elsewhere is checked in.
const XLSX = require("xlsx");
const { zipSync, unzipSync, strToU8 } = require("fflate");

const REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const PKG = "http://schemas.openxmlformats.org/package/2006/relationships";
const HEAD = '<?xml version="1.0"?>';

/** An .xlsx of one sheet whose sheetData is `sheetData`. */
function xlsxWith(sheetData) {
  return zipSync({
    "[Content_Types].xml": strToU8(
      `${HEAD}<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/></Types>`,
    ),
    "_rels/.rels": strToU8(`${HEAD}<Relationships xmlns="${PKG}"><Relationship Id="rId1" Type="${REL}/officeDocument" Target="xl/workbook.xml"/></Relationships>`),
    "xl/workbook.xml": strToU8(`${HEAD}<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="${REL}"><sheets><sheet name="S" sheetId="1" r:id="rId1"/></sheets></workbook>`),
    "xl/_rels/workbook.xml.rels": strToU8(`${HEAD}<Relationships xmlns="${PKG}"><Relationship Id="rId1" Type="${REL}/worksheet" Target="worksheets/sheet1.xml"/></Relationships>`),
    "xl/worksheets/sheet1.xml": strToU8(`${HEAD}<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">${sheetData}</worksheet>`),
  });
}

/** A master of `length` characters that is all text but one reference. */
const textMaster = (length) => `"${"x".repeat(length - 5)}"&amp;B1`;
/** A master of about `length` characters that is all references ("B1+B1+..."). */
const refsMaster = (length) => Array.from({ length: Math.floor((length + 1) / 3) }, () => "B1").join("+");
const FAR = "Z".repeat(200) + "9".repeat(20);

/**
 * The shared formula forms SheetJS 0.20.3 reads that round 1's count before the read missed
 * (its attribute parsing is lax), and the one at cells far outside the grid: each a master
 * in A1 (attributes `m`, text `text`) and `count` dependents (`d(r)` for row r).
 */
const SHARED_FORMS = {
  upperSI: { m: 't="shared" ref="A1:A9" SI="0"', d: (r) => `<c r="A${r}" t="str"><f t="shared" SI="0"/><v>v</v></c>`, text: textMaster(9006), count: 49999 },
  unquotedSI: { m: 't="shared" ref="A1:A9" si=0', d: (r) => `<c r="A${r}" t="str"><f t="shared" si=0 /><v>v</v></c>`, text: textMaster(9006), count: 49999 },
  underscoreSI: { m: 't="shared" ref="A1:A9" si_x="0"', d: (r) => `<c r="A${r}" t="str"><f t="shared" si_x="0"/><v>v</v></c>`, text: textMaster(9006), count: 49999 },
  otherElement: { m: 't="shared" ref="A1:A9" si="0"', d: (r) => `<c r="A${r}" t="str"><fx si="0"/><v>v</v></c>`, text: textMaster(9006), count: 49999 },
  farCell: { m: 't="shared" ref="A1:A9" si="0"', d: () => `<c r="${FAR}" t="str"><f t="shared" si="0"/><v>v</v></c>`, text: refsMaster(8000), count: 1999 },
};

/** The .xlsx of one of SHARED_FORMS, with `count` dependents (the form's own by default). */
function sharedForm(name, count = SHARED_FORMS[name].count) {
  const v = SHARED_FORMS[name];
  const out = [`<row r="1"><c r="A1" t="str"><f ${v.m}>${v.text}</f><v>v</v></c></row>`];
  for (let r = 2; r < 2 + count; r++) out.push(`<row r="${r}">${v.d(r)}</row>`);
  return xlsxWith(`<sheetData>${out.join("")}</sheetData>`);
}

/** The formula tokens of 30 strings of 255 characters joined by &: 7,739 characters of text. */
function stringTokens(wide) {
  const parts = [];
  for (let i = 0; i < 30; i++) {
    // PtgStr: in .xls a 1-byte count and a flags byte, in .xlsb a 2-byte count and UTF-16.
    const head = wide ? Buffer.from([0x17, 255, 0]) : Buffer.from([0x17, 255, 0]);
    parts.push(Buffer.concat([head, wide ? Buffer.from("x".repeat(255), "utf16le") : Buffer.alloc(255, 0x78)]));
    if (i) parts.push(Buffer.from([0x08])); // PtgConcat
  }
  return Buffer.concat(parts);
}

/**
 * An .xls whose one shared formula (SHRFMLA) of 7,739 characters is used by `count` cells
 * (PtgExp): SheetJS writes the sheet, and the SHRFMLA record goes after the first formula.
 */
function xlsShared(count) {
  const dep = Buffer.from([5, 0, 0x01, 0, 0, 0, 0]); // cce 5, PtgExp row 0 col 0
  const ws = { "!ref": `A1:A${count + 1}` };
  for (let r = 1; r <= count + 1; r++) ws[`A${r}`] = { t: "n", v: 0, bf: dep };
  const base = XLSX.write({ SheetNames: ["S"], Sheets: { S: ws } }, { type: "buffer", bookType: "biff8" });
  const rgce = stringTokens(false);
  const shr = Buffer.alloc(10);
  shr.writeUInt16LE(0, 0); // rwFirst
  shr.writeUInt16LE(Math.min(count, 0xffff), 2); // rwLast
  shr[7] = Math.min(count, 255); // cUse
  shr.writeUInt16LE(rgce.length, 8); // cce
  const data = Buffer.concat([shr, rgce]);
  const head = Buffer.alloc(4);
  head.writeUInt16LE(0x04bc, 0);
  head.writeUInt16LE(data.length, 2);
  const cfb = XLSX.CFB.read(base, { type: "buffer" });
  const entry = XLSX.CFB.find(cfb, "Workbook");
  const stream = Buffer.from(entry.content);
  let p = 0;
  let bofs = 0;
  let at = -1;
  while (p + 4 <= stream.length) {
    const type = stream.readUInt16LE(p);
    const len = stream.readUInt16LE(p + 2);
    if (type === 0x0809) bofs++;
    if (bofs === 2 && type === 0x0006) {
      at = p + 4 + len;
      break;
    }
    p += 4 + len;
  }
  if (at < 0) throw new Error("no formula record in the sheet");
  entry.content = Buffer.concat([stream.subarray(0, at), head, data, stream.subarray(at)]);
  entry.size = entry.content.length;
  return new Uint8Array(XLSX.CFB.write(cfb, { type: "buffer" }));
}

/** An .xlsb record: its type and length as variable-length integers, then `payload`. */
function record(type, payload) {
  const head = type < 0x80 ? [type] : [(type & 0x7f) | 0x80, type >> 7];
  let n = payload.length;
  do {
    head.push((n & 0x7f) | (n >= 0x80 ? 0x80 : 0));
    n >>= 7;
  } while (n > 0);
  return Buffer.concat([Buffer.from(head), payload]);
}

/**
 * An .xlsb whose one shared formula (BrtShrFmla) of 7,739 characters is used by `count` cells:
 * SheetJS writes a sheet of numbers, and each cell record becomes a formula (BrtFmlaNum) whose
 * only token is PtgExp, with the BrtShrFmla after the first.
 */
function xlsbShared(count) {
  // Dense: SheetJS writes 50,000 rows of a sheet keyed by address in 35 s, of a dense one in 1 s.
  const ws = { "!ref": `A1:A${count + 1}`, "!data": [] };
  for (let r = 0; r <= count; r++) ws["!data"][r] = [{ t: "n", v: 1 }];
  const parts = unzipSync(new Uint8Array(XLSX.write({ SheetNames: ["S"], Sheets: { S: ws } }, { type: "array", bookType: "xlsb", dense: true })));
  const name = "xl/worksheets/sheet1.bin";
  const bin = Buffer.from(parts[name]);
  const ptgExp = Buffer.from([0x01, 0, 0, 0, 0]); // PtgExp row 0
  const formula = (() => {
    const b = Buffer.alloc(8 + 8 + 2 + 4 + ptgExp.length + 4);
    // XLSBCell (column 0, style 0), Xnum 0, flags, cce, the tokens, cb 0.
    b.writeUInt32LE(ptgExp.length, 18);
    ptgExp.copy(b, 22);
    return record(0x0009, b);
  })();
  const rgce = stringTokens(true);
  const shared = Buffer.alloc(16 + 4 + rgce.length + 4);
  shared.writeUInt32LE(0, 0); // rwFirst
  shared.writeUInt32LE(count, 4); // rwLast
  shared.writeUInt32LE(rgce.length, 16);
  rgce.copy(shared, 20);
  const out = [];
  let first = true;
  for (let p = 0; p < bin.length; ) {
    const start = p;
    let type = bin[p++];
    if (type & 0x80) type = (type & 0x7f) | ((bin[p++] & 0x7f) << 7);
    let length = 0;
    for (let shift = 0; ; shift += 7) {
      const b = bin[p++];
      length |= (b & 0x7f) << shift;
      if (!(b & 0x80)) break;
    }
    p += length;
    // The cell records SheetJS writes for numbers: BrtCellRk, BrtCellReal and their short forms.
    if ([0x02, 0x05, 0x0d, 0x10].includes(type)) {
      out.push(formula);
      if (first) out.push(record(0x01ab, shared));
      first = false;
    } else out.push(bin.subarray(start, p));
  }
  parts[name] = Buffer.concat(out);
  return zipSync(parts);
}

module.exports = { xlsxWith, SHARED_FORMS, sharedForm, xlsShared, xlsbShared };
