// Names and outside text in messages VS Code shows (fix round 4 of Part 1): save-time errors carry
// names cleaned; a long member path is shortened, not the reason; a name is the text after the
// last "/" of a URI path (and of a member path, after "\" too); the joiners and the soft hyphen
// are shown; "$(" in the status bar shows no icon.
const test = require("node:test");
const assert = require("node:assert/strict");
const path = require("path");
const { loadTs } = require("./helpers/bundle");
const { readModel } = require("./helpers/read-model");
const h = require("./helpers/sheet-provider.js");
const fx = require("./xlsx-fixtures.js");

const { shownText, shownName, shownMember, shownPath, statusText } = loadTs("src/shown.ts");
test.after(() => h.cleanup());

const LINK = "[Open](command:workbench.action.quit)";
/** No Markdown link and no direction control or line break left. */
function assertClean(message) {
  assert.doesNotMatch(message, /[[\]]/, message);
  assert.doesNotMatch(message, /[\u0000-\u001f\u007f-\u009f\u202a-\u202e\u2066-\u2069]/, message);
}

// ---------------------------------------------------------------- .mat building blocks
const mi = { INT8: 1, INT16: 3, INT32: 5, UINT32: 6, MATRIX: 14, UTF8: 16 };
const concat = (parts) => Buffer.concat(parts.map((p) => Buffer.from(p)));
function element(type, payload) {
  const pad = (8 - (payload.length % 8)) % 8;
  const tag = Buffer.alloc(8);
  tag.writeUInt32LE(type, 0);
  tag.writeUInt32LE(payload.length, 4);
  return Buffer.concat([tag, Buffer.from(payload), Buffer.alloc(pad)]);
}
function matFile(...els) {
  const header = Buffer.alloc(128, 0x20);
  header.write("MATLAB 5.0 MAT-file", 0);
  header.writeUInt16LE(0x0100, 124);
  header.write("IM", 126);
  return Buffer.concat([header, ...els]);
}
/** A uint8 variable stored as int16 data, holding `values` (one row); `name` as Latin-1 bytes. */
function uint8AsInt16(name, values) {
  const flags = Buffer.alloc(8);
  flags.writeUInt32LE(9, 0); // mxUINT8_CLASS
  const dims = Buffer.alloc(8);
  dims.writeInt32LE(1, 0);
  dims.writeInt32LE(values.length, 4);
  const data = Buffer.alloc(values.length * 2);
  values.forEach((v, i) => data.writeInt16LE(v, i * 2));
  return element(mi.MATRIX, concat([element(mi.UINT32, flags), element(mi.INT32, dims), element(mi.INT8, Buffer.from(name, "latin1")), element(mi.INT16, data)]));
}
/** A read-only char variable (UTF-8 data). */
function utf8Char(name) {
  const flags = Buffer.alloc(8);
  flags[0] = 4;
  const dims = Buffer.alloc(8);
  dims.writeInt32LE(2, 0);
  dims.writeInt32LE(3, 4);
  // UTF-8 data with a two-byte character: shown as a note, read-only.
  const text = Buffer.from([0x61, 0x78, 0xe9, 0x79, 0x62, 0x7a]);
  return element(mi.MATRIX, concat([element(mi.UINT32, flags), element(mi.INT32, dims), element(mi.INT8, Buffer.from(name, "latin1")), element(mi.UTF8, text)]));
}
const HOSTILE_MAT = `${LINK}\x85\x9b`;

test("save: a .mat integer variable holding a value its type cannot store is refused with its name cleaned", () => {
  const model = readModel(matFile(uint8AsInt16(HOSTILE_MAT, [1, 300])), "mat");
  model.sheets[0].cells[0][0] = "0";
  let message;
  assert.throws(() => h.workbook.serializeModel(model), (err) => ((message = err.message), true));
  assert.match(message, /\(1,2\) holds 300/);
  assertClean(message);
});

test("Save As .csv of a read-only .mat variable is refused with the variable's name cleaned", () => {
  const model = readModel(matFile(utf8Char(HOSTILE_MAT)), "mat");
  assert.equal(model.sheets[0].editable, false);
  let message;
  assert.throws(() => h.workbook.retarget(model, "csv", 0), (err) => ((message = err.message), true));
  assert.match(message, /it is read-only/);
  assertClean(message);
});

test("save: a workbook with a cut sheet is refused with the sheet's name cleaned", () => {
  const model = readModel(fx.buildWorkbook(), "xlsx");
  model.sheets[0].name = `${LINK}\u202e\n`;
  model.sheets[0].truncated = "Only part of it is shown.";
  let message;
  assert.throws(() => h.workbook.serializeModel(model), (err) => ((message = err.message), true));
  assert.match(message, /larger than the grid holds/);
  assertClean(message);
});

// Already so on a3e078b (the question is cleaned whole); kept as a guard.
test("save: the reason the original package cannot be kept names its part cleaned in the question", async () => {
  const parts = fx.workbookParts();
  const odd = `xl/worksheets/${LINK}\u202e.xml`;
  // A sheet part in another encoding: the patcher cannot keep it and says which part.
  parts[odd] = parts["xl/worksheets/sheet1.xml"].replace(/^<\?xml[^>]*\?>/, '<?xml version="1.0" encoding="ISO-8859-1" standalone="yes"?>');
  delete parts["xl/worksheets/sheet1.xml"];
  parts["xl/_rels/workbook.xml.rels"] = parts["xl/_rels/workbook.xml.rels"].replace("worksheets/sheet1.xml", `worksheets/${LINK}\u202e.xml`.replace(/&/g, "&amp;"));
  parts["[Content_Types].xml"] = parts["[Content_Types].xml"].replace("/xl/worksheets/sheet1.xml", `/${odd}`);
  h.resetFake();
  const s = await h.open(fx.packageOf(parts), "odd.xlsx");
  await s.edit(0, 0, 0, "x");
  await s.save();
  const asked = h.fake.warnings.find((w) => /cannot keep the original formatting/.test(w.message));
  assert.ok(asked, `asked: ${h.fake.warnings.map((w) => w.message)}`);
  assert.match(asked.message, /UTF-8/);
  assertClean(asked.message);
});

// ---------------------------------------------------------------- shown.ts

test("a long member path in an error is shortened in its middle, so the reason stays", () => {
  const long = "dir/".repeat(100) + "file.txt";
  const shown = shownPath(long);
  assert.ok([...shown].length <= 120, `${[...shown].length}`);
  assert.ok(shown.startsWith("dir/dir/"));
  assert.ok(shown.endsWith("/file.txt"));
  assert.match(shown, /\.\.\./);
  assert.equal(shownPath("a/b.txt"), "a/b.txt");
});

test("a member that cannot be opened: the message keeps its reason with a long path", async () => {
  const { zipSync, strToU8 } = require("fflate");
  const fs = require("fs");
  const long = "dir/".repeat(100);
  const file = path.join(h.tmp, "long.zip");
  fs.writeFileSync(file, zipSync({ [long + "x.txt"]: strToU8("x"), [long]: new Uint8Array(0) }));
  h.fake.errors.length = 0;
  const p = await h.openPreview(file);
  await p.send({ type: "ready" });
  await p.send({ type: "openEntry", path: long });
  for (let i = 0; i < 100 && h.fake.errors.length === 0; i++) await new Promise((r) => setTimeout(r, 10));
  assert.equal(h.fake.errors.length, 1, `errors: ${h.fake.errors}`);
  assert.match(h.fake.errors[0], /cannot be opened\.$/);
  p.close();
});

test("a file's name is what follows the last / of its URI path: a backslash is part of the name", () => {
  assert.equal(shownName("/dir/a\\b.csv"), "a\\b.csv");
  assert.equal(shownName("/c:/Users/x/report.csv"), "report.csv");
  // A member path: the extension writes "\" as a folder too (see safeSegments).
  assert.equal(shownMember("dir\\sub/a\\b.txt"), "b.txt");
});

test("the joiners and the soft hyphen are shown; direction controls and hidden characters are not", () => {
  const kept = "\u0645\u06cc\u200c\u062e\u0648\u0627\u0647\u0645 \u{1F469}\u200d\u{1F4BB} co\u00adop";
  assert.equal(shownText(kept, 200), kept);
  for (const c of ["\u202a", "\u202e", "\u2066", "\u2069", "\u200e", "\u200f", "\u061c", "\u200b", "\u2060", "\ufeff", "\u{E0041}", "\u180e", "\u2028", "\n", "\ud800"]) {
    assert.equal(shownText(`a${c}b`, 20), "a?b", `U+${c.codePointAt(0).toString(16)}`);
  }
});

test("text shown in the status bar cannot form an icon", () => {
  assert.equal(statusText("$(sync~spin)x.csv"), "$\u200b(sync~spin)x.csv");
  assert.equal(statusText("price $5 (net)"), "price $5 (net)");
});

test("the status bar messages break $( in names", async () => {
  const fs = require("fs");
  const file = path.join(h.tmp, "$(sync~spin)x.csv");
  fs.writeFileSync(file, "a,b\n1,2\n");
  h.resetFake();
  const s = await h.open(undefined, "$(sync~spin)x.csv", { file });
  await s.send({ type: "ready" });
  fs.writeFileSync(file, "a,b\n3,4\n");
  const later = new Date(Date.now() + 5000);
  fs.utimesSync(file, later, later);
  h.fake.watchers.find((w) => w.folder === h.tmp && !w.disposed).change.fire(h.Uri.file(file));
  for (let i = 0; i < 300 && !h.fake.status.some((t) => /Reloaded/.test(t)); i++) await new Promise((r) => setTimeout(r, 10));
  const shown = h.fake.status.find((t) => /Reloaded/.test(t));
  assert.ok(shown, `status: ${h.fake.status}`);
  assert.doesNotMatch(shown, /\$\(/);
  s.close();
  s.doc.dispose();
});
