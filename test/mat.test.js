"use strict";
// MATLAB .mat (Level 5) reading and saving through dist/workbook.js. The file is
// built here by hand. Its names use the compact 4-byte tag form, which the writer
// never produces, so a variable that was re-encoded is told apart from one whose
// original bytes were kept.
const test = require("node:test");
const { readModel } = require("./helpers/read-model");
const assert = require("node:assert/strict");
const wb = require("../dist/workbook.js");

const miINT8 = 1;
const miINT16 = 3;
const miINT32 = 5;
const miUINT32 = 6;
const miDOUBLE = 9;
const miMATRIX = 14;

function bytesOf(size, write) {
  const out = new Uint8Array(size);
  write(new DataView(out.buffer));
  return out;
}

function concat(parts) {
  const out = new Uint8Array(parts.reduce((n, p) => n + p.length, 0));
  let off = 0;
  for (const p of parts) {
    out.set(p, off);
    off += p.length;
  }
  return out;
}

/** A data element: 8-byte tag, payload, zero padding to 8 bytes. */
function element(type, payload) {
  const pad = (8 - (payload.length % 8)) % 8;
  const head = bytesOf(8, (v) => {
    v.setUint32(0, type, true);
    v.setUint32(4, payload.length, true);
  });
  return concat([head, payload, new Uint8Array(pad)]);
}

/** A name of up to 4 characters in the compact tag form. */
function smallName(name) {
  return bytesOf(8, (v) => {
    v.setUint32(0, (name.length << 16) | miINT8, true);
    for (let i = 0; i < name.length; i++) v.setUint8(4 + i, name.charCodeAt(i));
  });
}

/** A 2-D numeric matrix; `values` are column-major. */
function matrix(name, cls, dataType, size, rows, cols, values) {
  const flags = element(miUINT32, bytesOf(8, (v) => v.setUint32(0, cls, true)));
  const dims = element(miINT32, bytesOf(8, (v) => {
    v.setInt32(0, rows, true);
    v.setInt32(4, cols, true);
  }));
  const data = element(
    dataType,
    bytesOf(values.length * size, (v) =>
      values.forEach((x, i) => (size === 8 ? v.setFloat64(i * 8, x, true) : v.setInt16(i * 2, x, true))),
    ),
  );
  return element(miMATRIX, concat([flags, dims, smallName(name), data]));
}

function header() {
  const h = new Uint8Array(128).fill(32);
  const text = "MATLAB 5.0 MAT-file, test";
  for (let i = 0; i < text.length; i++) h[i] = text.charCodeAt(i);
  h.set([0, 1, 73, 77], 124);
  return h;
}

// A: 2 x 3 double, B: 2 x 2 int16.
const A = matrix("A", 6, miDOUBLE, 8, 2, 3, [1, 4, 2.5, 5, 3, -6]);
const B = matrix("B", 10, miINT16, 2, 2, 2, [7, -8, 9, 10]);
const FILE = concat([header(), A, B]);

const open = () => readModel(FILE, "mat");

test("a .mat reads into one sheet per variable", () => {
  const model = open();
  assert.deepEqual(model.sheets.map((s) => s.name), ["A", "B"]);
  assert.deepEqual(model.sheets[0].cells, [["1", "2.5", "3"], ["4", "5", "-6"]]);
  assert.deepEqual(model.sheets[1].cells, [["7", "9"], ["-8", "10"]]);
});

test("a .mat saved without edits, or with an edit taken back, is the original bytes", () => {
  assert.deepEqual(wb.serializeModel(open()).bytes, FILE);
  const model = open();
  model.sheets[0].cells[1][2] = "42";
  model.sheets[0].cells[1][2] = "-6";
  assert.deepEqual(wb.serializeModel(model).bytes, FILE);
});

test("an edited .mat variable is re-encoded and the others keep their bytes", () => {
  const model = open();
  model.sheets[0].cells[0][1] = "7.25";
  const out = wb.serializeModel(model).bytes;
  assert.notDeepEqual(out.subarray(128, out.length - B.length), A);
  assert.deepEqual(out.subarray(out.length - B.length), B);
  const back = readModel(out, "mat");
  assert.deepEqual(back.sheets[0].cells, [["1", "7.25", "3"], ["4", "5", "-6"]]);
  assert.deepEqual(back.sheets[1].cells, [["7", "9"], ["-8", "10"]]);
});

test("a .mat variable whose shape changed is re-encoded even with the same text", () => {
  const model = open();
  model.sheets[1].cells.push(["", ""]);
  model.sheets[1].cells.pop();
  assert.deepEqual(wb.serializeModel(model).bytes, FILE);
  // One row fewer: the other rows are unchanged, but the variable must be written again.
  model.sheets[1].cells.pop();
  const out = wb.serializeModel(model).bytes;
  assert.deepEqual(readModel(out, "mat").sheets[1].cells, [["7", "9"]]);
});
