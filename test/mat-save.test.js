"use strict";
// .mat save tests, driven through the real provider. Files are
// built here byte by byte (no scipy needed) and the saved bytes are decoded
// by a small independent reader, so -0, NaN payloads and flag bits are seen
// exactly rather than through the grid's text.
const test = require("node:test");
const { readModel } = require("./helpers/read-model");
const assert = require("node:assert/strict");
const zlib = require("zlib");
const h = require("./helpers/sheet-provider.js");

test.after(h.cleanup);

const mi = { INT8: 1, UINT8: 2, INT16: 3, UINT16: 4, INT32: 5, UINT32: 6, SINGLE: 7, DOUBLE: 9, INT64: 12, UINT64: 13, MATRIX: 14, COMPRESSED: 15, UTF8: 16 };
const CLASSES = {
  double: { cls: 6, mi: mi.DOUBLE, size: 8 },
  single: { cls: 7, mi: mi.SINGLE, size: 4 },
  int8: { cls: 8, mi: mi.INT8, size: 1 },
  uint8: { cls: 9, mi: mi.UINT8, size: 1 },
  int16: { cls: 10, mi: mi.INT16, size: 2 },
  uint16: { cls: 11, mi: mi.UINT16, size: 2 },
  int32: { cls: 12, mi: mi.INT32, size: 4 },
  uint32: { cls: 13, mi: mi.UINT32, size: 4 },
  int64: { cls: 14, mi: mi.INT64, size: 8 },
  uint64: { cls: 15, mi: mi.UINT64, size: 8 },
  logical: { cls: 9, mi: mi.UINT8, size: 1, flags: 0x200 },
};

function concat(parts) {
  const out = new Uint8Array(parts.reduce((n, p) => n + p.length, 0));
  let o = 0;
  for (const p of parts) {
    out.set(p, o);
    o += p.length;
  }
  return out;
}

function element(type, payload, le = true) {
  const out = new Uint8Array(8 + payload.length + ((8 - (payload.length % 8)) % 8));
  const v = new DataView(out.buffer);
  v.setUint32(0, type, le);
  v.setUint32(4, payload.length, le);
  out.set(payload, 8);
  return out;
}

/** A data element in the compact form: type and length in one 4-byte word, then up to 4 bytes of data. */
function smallElement(type, payload, le = true) {
  const out = new Uint8Array(8);
  new DataView(out.buffer).setUint32(0, (payload.length << 16) | type, le);
  out.set(payload, 4);
  return out;
}

function header(le = true) {
  const hd = new Uint8Array(128).fill(32);
  const t = "MATLAB 5.0 MAT-file, holes test";
  for (let i = 0; i < t.length; i++) hd[i] = t.charCodeAt(i);
  hd[124] = le ? 0 : 1;
  hd[125] = le ? 1 : 0;
  hd[126] = le ? 73 : 77; // "IM" little, "MI" big
  hd[127] = le ? 77 : 73;
  return hd;
}

/** Write one value of a class into `view` at byte `p`. */
function put(view, p, fmt, x, le) {
  switch (fmt.mi) {
    case mi.DOUBLE: return view.setFloat64(p, x, le);
    case mi.SINGLE: return view.setFloat32(p, x, le);
    case mi.INT8: return view.setInt8(p, x);
    case mi.UINT8: return view.setUint8(p, x);
    case mi.INT16: return view.setInt16(p, x, le);
    case mi.UINT16: return view.setUint16(p, x, le);
    case mi.INT32: return view.setInt32(p, x, le);
    case mi.UINT32: return view.setUint32(p, x, le);
    case mi.INT64: return view.setBigInt64(p, BigInt(x), le);
    case mi.UINT64: return view.setBigUint64(p, BigInt(x), le);
  }
}

/**
 * A miMATRIX element. `grid` is row-major; values are written column-major.
 * opts: { le, flagsExtra, dataFmt (store as another miTYPE), compressed,
 *   patch(dataView, le) to set exact element bits, small (4-byte tag form for data of up to 4 bytes) }
 */
function matrix(name, className, grid, opts = {}) {
  const le = opts.le ?? true;
  const fmt = CLASSES[className];
  const dataFmt = opts.dataFmt ?? fmt;
  const rows = grid.length;
  const cols = rows ? grid[0].length : 0;
  const flags = new Uint8Array(8);
  new DataView(flags.buffer).setUint32(0, (fmt.flags ?? 0) | (opts.flagsExtra ?? 0) | fmt.cls, le);
  const dims = new Uint8Array(8);
  new DataView(dims.buffer).setInt32(0, rows, le);
  new DataView(dims.buffer).setInt32(4, cols, le);
  const data = new Uint8Array(rows * cols * dataFmt.size);
  const dv = new DataView(data.buffer);
  let i = 0;
  for (let c = 0; c < cols; c++) for (let r = 0; r < rows; r++) put(dv, (i++) * dataFmt.size, dataFmt, grid[r][c], le);
  if (opts.patch) opts.patch(dv, le);
  const dataEl = opts.small ? smallElement(dataFmt.mi, data, le) : element(dataFmt.mi, data, le);
  const el = element(mi.MATRIX, concat([element(mi.UINT32, flags, le), element(mi.INT32, dims, le), element(mi.INT8, Buffer.from(name), le), dataEl]), le);
  return opts.compressed ? compressed(el, le) : el;
}

/** A char matrix stored as miUINT16, rows given as equal-length strings. */
function charMatrix(name, lines, opts = {}) {
  const le = opts.le ?? true;
  const rows = lines.length;
  const cols = rows ? lines[0].length : 0;
  const flags = new Uint8Array(8);
  new DataView(flags.buffer).setUint32(0, (opts.flagsExtra ?? 0) | 4, le);
  const dims = new Uint8Array(8);
  new DataView(dims.buffer).setInt32(0, rows, le);
  new DataView(dims.buffer).setInt32(4, cols, le);
  const data = new Uint8Array(rows * cols * 2);
  const dv = new DataView(data.buffer);
  let i = 0;
  for (let c = 0; c < cols; c++) for (let r = 0; r < rows; r++) dv.setUint16((i++) * 2, lines[r].charCodeAt(c), le);
  return element(mi.MATRIX, concat([element(mi.UINT32, flags, le), element(mi.INT32, dims, le), element(mi.INT8, Buffer.from(name), le), element(mi.UINT16, data, le)]), le);
}

function compressed(el, le = true) {
  const z = zlib.deflateSync(el);
  const out = new Uint8Array(8 + z.length); // compressed elements are not padded
  const v = new DataView(out.buffer);
  v.setUint32(0, mi.COMPRESSED, le);
  v.setUint32(4, z.length, le);
  out.set(z, 8);
  return out;
}

// ------------------------------------------------------------ independent reader

function readTag(v, o, le) {
  const first = v.getUint32(o, le);
  const small = first >>> 16;
  if (small) return { type: first & 0xffff, n: small, data: o + 4, next: o + 8 };
  const n = v.getUint32(o + 4, le);
  return { type: first, n, data: o + 8, next: o + 8 + n + ((8 - (n % 8)) % 8) };
}

const SIZE = { 1: 1, 2: 1, 3: 2, 4: 2, 5: 4, 6: 4, 7: 4, 9: 8, 12: 8, 13: 8, 16: 1 };
function get(v, p, type, le) {
  switch (type) {
    case 1: return v.getInt8(p);
    case 2: case 16: return v.getUint8(p);
    case 3: return v.getInt16(p, le);
    case 4: return v.getUint16(p, le);
    case 5: return v.getInt32(p, le);
    case 6: return v.getUint32(p, le);
    case 7: return v.getFloat32(p, le);
    case 9: return v.getFloat64(p, le);
    case 12: return v.getBigInt64(p, le);
    case 13: return v.getBigUint64(p, le);
  }
}

/** Every top-level variable: { name, flags, dims, values (column-major, exact), bits (for doubles and singles) }. */
function readMat(bytes) {
  const le = bytes[126] === 73;
  const out = [];
  let o = 128;
  while (o + 8 <= bytes.length) {
    const v0 = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
    const t = readTag(v0, o, le);
    let body, bv, start;
    if (t.type === mi.COMPRESSED) {
      body = zlib.inflateSync(bytes.subarray(t.data, t.data + t.n));
      bv = new DataView(body.buffer, body.byteOffset, body.byteLength);
      start = readTag(bv, 0, le).data;
      o = t.data + t.n;
    } else {
      bv = v0;
      start = t.data;
      o = t.next;
    }
    const f = readTag(bv, start, le);
    const flags = bv.getUint32(f.data, le);
    const d = readTag(bv, f.next, le);
    const dims = [bv.getInt32(d.data, le), bv.getInt32(d.data + 4, le)];
    const nm = readTag(bv, d.next, le);
    let name = "";
    for (let i = 0; i < nm.n; i++) name += String.fromCharCode(bv.getUint8(nm.data + i));
    const dt = readTag(bv, nm.next, le);
    const count = dt.n / SIZE[dt.type];
    const values = [];
    const bits = [];
    for (let i = 0; i < count; i++) {
      values.push(get(bv, dt.data + i * SIZE[dt.type], dt.type, le));
      if (dt.type === mi.DOUBLE) bits.push(bv.getBigUint64(dt.data + i * 8, le));
      else if (dt.type === mi.SINGLE) bits.push(BigInt(bv.getUint32(dt.data + i * 4, le)));
    }
    out.push({ name, flags, dims, values, bits });
  }
  return out;
}

const file = (...vars) => concat([header(), ...vars]);
const same = (a, b) => Buffer.from(a).equals(Buffer.from(b));

// ------------------------------------------------------------ per-class round trips

const SAMPLES = {
  double: [[1.5, -0, NaN], [Infinity, -Infinity, 5e-324], [0.1, 1e308, 2 ** 53 + 2]],
  single: [[0.1, -0, NaN], [Infinity, 3.4e38, 1.17549435e-38], [1, 2, 3]],
  int8: [[-128, 127, 0], [1, -1, 5], [9, 8, 7]],
  uint8: [[0, 255, 1], [2, 3, 4], [5, 6, 7]],
  int16: [[-32768, 32767, 0], [1, -1, 5], [9, 8, 7]],
  uint16: [[0, 65535, 1], [2, 3, 4], [5, 6, 7]],
  int32: [[-2147483648, 2147483647, 0], [1, -1, 5], [9, 8, 7]],
  uint32: [[0, 4294967295, 1], [2, 3, 4], [5, 6, 7]],
  int64: [["-9223372036854775808", "9223372036854775807", "9007199254740993"], ["1", "-1", "5"], ["9", "8", "7"]],
  uint64: [["0", "18446744073709551615", "9007199254740993"], ["2", "3", "4"], ["5", "6", "7"]],
  logical: [[0, 1, 0], [1, 1, 0], [0, 0, 1]],
};

/** A value that differs from `old`, valid in every class. */
const other = (old) => (old === "1" ? "0" : "1");

for (const [cls, grid] of Object.entries(SAMPLES)) {
  const bytes = file(matrix("other", "double", [[42]]), matrix("v", cls, grid));

  test(`.mat ${cls}: open, retype a cell to its old text, save: byte-identical`, async () => {
    const s = await h.open(bytes, "a.mat");
    const old = s.doc.model.sheets[1].cells[2][2];
    await s.edit(1, 2, 2, other(old));
    await s.edit(1, 2, 2, old);
    assert.ok(same(await s.save(), bytes));
  });

  test(`.mat ${cls}: edit, undo, redo, undo, save: byte-identical`, async () => {
    const s = await h.open(bytes, "a.mat");
    await s.edit(1, 2, 2, other(s.doc.model.sheets[1].cells[2][2]));
    s.undo();
    s.redo();
    s.undo();
    assert.ok(same(await s.save(), bytes));
  });

  test(`.mat ${cls}: one edit changes that element only, exact bits elsewhere`, async () => {
    const s = await h.open(bytes, "a.mat");
    const typed = other(s.doc.model.sheets[1].cells[2][2]);
    await s.edit(1, 2, 2, typed);
    const out = await s.save();
    const before = readMat(bytes);
    const after = readMat(out);
    assert.equal(after.length, 2);
    // The untouched variable keeps its exact bytes.
    const otherVar = matrix("other", "double", [[42]]);
    assert.ok(same(out.subarray(128, 128 + otherVar.length), otherVar));
    const b = before[1];
    const a = after[1];
    assert.equal(a.name, "v");
    assert.deepEqual(a.dims, b.dims);
    assert.equal(a.flags, b.flags, "array flags (class, logical, global) are kept");
    // Column-major index of (2,2) in a 3x3 is 8.
    for (let i = 0; i < b.values.length; i++) {
      if (i === 8) continue;
      if (b.bits.length) assert.equal(a.bits[i], b.bits[i], `element ${i}: bits ${b.bits[i].toString(16)} became ${a.bits[i].toString(16)}`);
      else assert.ok(Object.is(Number(a.values[i]), Number(b.values[i])) && String(a.values[i]) === String(b.values[i]), `element ${i}: ${b.values[i]} became ${a.values[i]}`);
    }
    assert.equal(Number(a.values[8]), Number(typed));
  });
}

// ------------------------------------------------------------ the aliasing question

test(".mat: edit, save, retype the old value, save again writes the old value", async () => {
  const bytes = file(matrix("A", "double", [[1, 2], [3, 4]]));
  const s = await h.open(bytes, "a.mat");
  await s.edit(0, 0, 0, "9");
  const first = await s.save();
  assert.equal(readMat(first)[0].values[0], 9);
  await s.edit(0, 0, 0, "1");
  const second = await s.save();
  assert.equal(readMat(second)[0].values[0], 1, "the second save must not keep the 9");
  await s.edit(0, 1, 1, "7");
  const third = await s.save();
  assert.deepEqual(readMat(third)[0].values, [1, 3, 2, 7]);
});

test(".mat: edit, save, undo, save writes the original value", async () => {
  const bytes = file(matrix("A", "double", [[1, 2], [3, 4]]));
  const s = await h.open(bytes, "a.mat");
  await s.edit(0, 0, 0, "9");
  await s.save();
  s.undo();
  assert.ok(same(await s.save(), bytes));
});

test(".mat: row insert, delete, column insert, delete and paste each round-trip", async () => {
  const bytes = file(matrix("A", "int16", [[1, 2, 3], [4, 5, 6]]));
  let s = await h.open(bytes, "a.mat");
  await s.send({ type: "structural", sheet: 0, op: "delRow", index: 0 });
  let v = readMat(await s.save())[0];
  assert.deepEqual(v.dims, [1, 3]);
  assert.deepEqual(v.values, [4, 5, 6]);

  s = await h.open(bytes, "a.mat");
  await s.send({ type: "structural", sheet: 0, op: "addRow", index: 1 });
  await s.send({ type: "structural", sheet: 0, op: "delCol", index: 0 });
  v = readMat(await s.save())[0];
  assert.deepEqual(v.dims, [3, 2]);
  assert.deepEqual(v.values, [2, 0, 5, 3, 0, 6]);
  s.undo();
  s.undo();
  assert.ok(same(await s.save(), bytes));

  s = await h.open(bytes, "a.mat");
  await s.send({ type: "paste", sheet: 0, row: 1, col: 1, values: [["70", "80", "90"], ["x", "y"]] });
  v = readMat(await s.save())[0];
  assert.deepEqual(v.dims, [2, 3], "paste is clipped to the variable");
  assert.deepEqual(v.values, [1, 4, 2, 70, 3, 80]);
});

test(".mat: a double stored compactly as miUINT8 (as MATLAB does) is edited as a double", async () => {
  const bytes = file(matrix("A", "double", [[1, 200], [3, 4]], { dataFmt: CLASSES.uint8 }));
  const s = await h.open(bytes, "a.mat");
  await s.edit(0, 0, 0, "0.5");
  const v = readMat(await s.save())[0];
  assert.deepEqual(v.values, [0.5, 3, 200, 4]);
});

test(".mat: a long variable name survives a re-encode", async () => {
  const name = "a_rather_long_variable_name_xyz";
  const bytes = file(matrix(name, "double", [[1]]));
  const s = await h.open(bytes, "a.mat");
  await s.edit(0, 0, 0, "2");
  assert.equal(readMat(await s.save())[0].name, name);
});


test(".mat: bytes after the last element (shorter than a tag) survive a no-edit save", async () => {
  const bytes = concat([file(matrix("A", "double", [[1]])), new Uint8Array([1, 2, 3, 4, 5])]);
  const s = await h.open(bytes, "a.mat");
  await s.edit(0, 0, 0, "2");
  await s.edit(0, 0, 0, "1");
  const out = await s.save();
  assert.equal(out.length, bytes.length, `${bytes.length - out.length} trailing bytes dropped`);
  assert.ok(same(out, bytes));
});

test(".mat: bytes after the last element survive an edit of that element", async () => {
  const tail = new Uint8Array([9, 8, 7]);
  const bytes = concat([file(matrix("A", "double", [[1]])), tail]);
  const s = await h.open(bytes, "a.mat");
  await s.edit(0, 0, 0, "2");
  const out = await s.save();
  assert.ok(same(out.subarray(out.length - 3), tail));
  assert.equal(readMat(out.subarray(0, out.length - 3))[0].values[0], 2);
});

test(".mat: the global flag survives an edit of a global variable", async () => {
  const bytes = file(matrix("G", "double", [[1, 2]], { flagsExtra: 0x400 }));
  const s = await h.open(bytes, "a.mat");
  await s.edit(0, 0, 0, "5");
  const v = readMat(await s.save())[0];
  assert.equal(v.flags & 0x400, 0x400, `flags ${v.flags.toString(16)}: the variable is no longer global`);
});

test(".mat: every flag bit survives a row insert, on a global logical and a global char", async () => {
  const bytes = file(
    matrix("L", "logical", [[1, 0]], { flagsExtra: 0x400 }),
    charMatrix("S", ["ab"], { flagsExtra: 0x400 }),
  );
  const before = readMat(bytes);
  const s = await h.open(bytes, "a.mat");
  await s.send({ type: "structural", sheet: 0, op: "addRow", index: 0 });
  await s.send({ type: "structural", sheet: 1, op: "addRow", index: 1 });
  await s.edit(1, 1, 0, "cd");
  const after = readMat(await s.save());
  assert.deepEqual(after.map((v) => v.dims), [[2, 2], [2, 2]]);
  assert.equal(after[0].flags, before[0].flags, `logical: flags ${before[0].flags.toString(16)} became ${after[0].flags.toString(16)}`);
  assert.equal(after[1].flags, before[1].flags, `char: flags ${before[1].flags.toString(16)} became ${after[1].flags.toString(16)}`);
});

// ------------------------------------------------------------ typed text a class cannot hold

/** Open `bytes`, type `text` into sheet 0 (row, col), and return the session, the warnings and the posts it caused. */
async function typeInto(bytes, text, row = 0, col = 0) {
  const s = await h.open(bytes, "a.mat");
  const warned = h.fake.warnings.length;
  const posted = s.posts.length;
  await s.edit(0, row, col, text);
  return { s, warnings: h.fake.warnings.slice(warned).map((w) => w.message), posts: s.posts.slice(posted) };
}

test(".mat: a value typed with a decimal comma is refused with a message, and the grid shows the old value again", async () => {
  const bytes = file(matrix("A", "double", [[7]]));
  const { s, warnings, posts } = await typeInto(bytes, "1,5");
  assert.equal(warnings.length, 1, "one message");
  assert.match(warnings[0], /1,5/);
  assert.match(warnings[0], /A\(1,1\)/);
  assert.equal(s.doc.model.sheets[0].cells[0][0], "7", "the model keeps the old value");
  assert.deepEqual(posts.at(-1), { type: "cells", sheet: 0, updates: [[0, 0, "7"]] }, "the grid is told to show 7 again");
  assert.ok(same(await s.save(), bytes));
});

test(".mat: text that is not a number is refused in every numeric class", async () => {
  for (const cls of Object.keys(CLASSES)) {
    for (const text of ["abc", "1,5", "1.2.3", "12abc", "0x1G", "--1", "1e", "e5", "NaNa", "١٢"]) {
      const { s, warnings } = await typeInto(file(matrix("A", cls, [[1]])), text);
      assert.equal(warnings.length, 1, `${cls} "${text}": no message`);
      assert.equal(s.doc.model.sheets[0].cells[0][0], "1", `${cls} "${text}" was taken`);
    }
  }
});

test(".mat: the usual ways of typing a number are taken as typed", async () => {
  const cases = [
    ["1.5", 1.5], ["-2", -2], ["+3", 3], [".5", 0.5], ["5.", 5], ["1e3", 1000], ["-1.5E-3", -0.0015], [" 42 ", 42],
    ["Inf", Infinity], ["inf", Infinity], ["+Inf", Infinity], ["-Inf", -Infinity], ["-infinity", -Infinity], ["NaN", NaN], ["nan", NaN],
    ["true", 1], ["false", 0], ["", 0], ["5e-324", 5e-324], ["1.7976931348623157e308", 1.7976931348623157e308],
  ];
  for (const [text, want] of cases) {
    const { s, warnings } = await typeInto(file(matrix("A", "double", [[7]])), text);
    assert.deepEqual(warnings, [], `"${text}" was refused`);
    const got = readMat(await s.save())[0].values[0];
    assert.ok(Object.is(got, want), `"${text}" saved as ${got}, not ${want}`);
  }
});

test(".mat: a double or single too large or too small for its class is refused, not saved as Inf or 0", async () => {
  for (const [cls, text] of [["double", "1e400"], ["double", "-1e309"], ["double", "1e-400"], ["single", "1e39"], ["single", "-3.5e38"], ["single", "1e-50"]]) {
    const { s, warnings } = await typeInto(file(matrix("A", cls, [[1]])), text);
    assert.equal(warnings.length, 1, `${cls} "${text}": no message`);
    assert.equal(s.doc.model.sheets[0].cells[0][0], "1");
  }
  const { s, warnings } = await typeInto(file(matrix("A", "single", [[1]])), "0.1");
  assert.deepEqual(warnings, [], "a single takes 0.1 at single precision");
  assert.equal(readMat(await s.save())[0].values[0], Math.fround(0.1));
});

test(".mat: integer and logical classes refuse fractions, NaN, Inf and values out of range instead of rounding or clamping", async () => {
  const refused = [
    ["int8", "1.5"], ["int8", "128"], ["int8", "-129"], ["int8", "NaN"], ["int8", "Inf"], ["uint8", "-1"], ["uint8", "256"],
    ["int16", "40000"], ["uint16", "0.5"], ["int32", "3e9"], ["uint32", "-0.5"], ["int64", "9223372036854775808"],
    ["uint64", "18446744073709551616"], ["uint64", "2e19"], ["int64", "1e19"], ["int64", "9.223372036854775808e18"], ["logical", "2"], ["logical", "-1"], ["logical", "0.5"], ["logical", "NaN"],
  ];
  for (const [cls, text] of refused) {
    const { s, warnings } = await typeInto(file(matrix("A", cls, [[1]])), text);
    assert.equal(warnings.length, 1, `${cls} "${text}": no message`);
    assert.match(warnings[0], new RegExp(cls));
    assert.equal(s.doc.model.sheets[0].cells[0][0], "1");
  }
  const taken = [
    ["int8", "-128", -128], ["int8", "1e2", 100], ["uint8", "255", 255], ["int16", "-0", 0], ["int32", "+7", 7], ["logical", "true", 1], ["logical", "0", 0],
    ["int64", "-9223372036854775808", -9223372036854775808n], ["uint64", "18446744073709551615", 18446744073709551615n], ["uint64", "1e3", 1000n],
  ];
  for (const [cls, text, want] of taken) {
    const { s, warnings } = await typeInto(file(matrix("A", cls, [[1]])), text);
    assert.deepEqual(warnings, [], `${cls} "${text}" was refused`);
    assert.equal(readMat(await s.save())[0].values[0], want, `${cls} "${text}"`);
  }
});

test(".mat: integer and logical classes refuse a decimal that is whole only once read as a double", async () => {
  // Each of these reads as a whole double (1, 1, 0, ...), but the text itself is not a whole number.
  const refused = [
    ["int8", "1.00000000000000001"], ["int32", "0.99999999999999999"], ["logical", "0.99999999999999999"], ["int8", "1e-400"],
    ["int8", "-1e-400"], ["logical", "1e-400"], ["logical", "-1e-400"], ["int64", "4503599627370497.5"], ["uint64", "9007199254740993.5"],
  ];
  for (const [cls, text] of refused) {
    const { s, warnings } = await typeInto(file(matrix("A", cls, [[1]])), text);
    assert.equal(warnings.length, 1, `${cls} "${text}": no message`);
    assert.equal(s.doc.model.sheets[0].cells[0][0], "1", `${cls} "${text}" was taken`);
    const model = readModel(file(matrix("A", cls, [[1]])), "mat");
    model.sheets[0].cells[0][0] = text;
    assert.throws(() => h.workbook.serializeModel(model), new RegExp(cls), `the writer took ${cls} "${text}"`);
  }
  // Text that is exactly whole is still taken, whatever its form.
  const taken = [
    ["int8", "1.0e1", 10], ["int8", "1.5e1", 15], ["int8", "100e-2", 1], ["int8", "5.", 5], ["int8", "-0.0", 0], ["int8", "0e-400", 0],
    ["int8", "-12.000", -12], ["int8", "0.127e3", 127], ["uint8", "+0002.55e2", 255], ["logical", "1.000", 1], ["logical", "10e-1", 1],
    ["logical", "", 0], ["int64", "4503599627370497", 4503599627370497n], ["int64", "45035996273704970e-1", 4503599627370497n],
    // Past 2^53 a double no longer holds every whole number, but the digits do.
    ["int64", "1e18", 1000000000000000000n], ["int64", "-9.223372036854775808e18", -9223372036854775808n], ["uint64", "1e19", 10000000000000000000n],
    ["uint64", "1.8446744073709551615E19", 18446744073709551615n], ["int64", "9007199254740993.0", 9007199254740993n],
  ];
  for (const [cls, text, want] of taken) {
    const { s, warnings } = await typeInto(file(matrix("A", cls, [[1]])), text);
    assert.deepEqual(warnings, [], `${cls} "${text}" was refused`);
    assert.equal(readMat(await s.save())[0].values[0], want, `${cls} "${text}"`);
  }
});

test(".mat: the writer stores each integer class's ends, -0 and leading zeros exactly, and refuses one past either end, also when every element is re-encoded", () => {
  const ends = {
    int8: [-128n, 127n], uint8: [0n, 255n], int16: [-32768n, 32767n], uint16: [0n, 65535n], int32: [-2147483648n, 2147483647n],
    uint32: [0n, 4294967295n], int64: [-9223372036854775808n, 9223372036854775807n], uint64: [0n, 18446744073709551615n], logical: [0n, 1n],
  };
  for (const [cls, [min, max]] of Object.entries(ends)) {
    // Stored as miINT8, a type other than the class's own (except int8), so each element is written from its text.
    for (const dataFmt of [CLASSES.int8, CLASSES[cls]]) {
      const bytes = file(matrix("A", cls, [[0, 1, 0, 1, 0]], { dataFmt }));
      const big = cls.endsWith("64");
      const want = (x) => (big ? x : Number(x));
      const model = readModel(bytes, "mat");
      const lead = cls === "logical" ? "001" : "007";
      model.sheets[0].cells[0] = [String(min), String(max), "-0", lead, ""];
      const v = readMat(h.workbook.serializeModel(model).bytes)[0];
      assert.deepEqual(v.values, [want(min), want(max), want(0n), want(BigInt(Number(lead))), want(0n)], `${cls} stored as miTYPE ${dataFmt.mi}`);
      for (const past of [min - 1n, max + 1n]) {
        const m = readModel(bytes, "mat");
        m.sheets[0].cells[0][2] = String(past);
        assert.throws(() => h.workbook.serializeModel(m), new RegExp(cls), `${cls} took ${past}`);
      }
    }
  }
});

test(".mat: a paste with a cell its class cannot hold is refused whole, with a message", async () => {
  const bytes = file(matrix("A", "int16", [[1, 2, 3], [4, 5, 6]]));
  const s = await h.open(bytes, "a.mat");
  const warned = h.fake.warnings.length;
  const posted = s.posts.length;
  await s.send({ type: "paste", sheet: 0, row: 0, col: 0, values: [["7", "8"], ["9", "x"]] });
  const warnings = h.fake.warnings.slice(warned).map((w) => w.message);
  assert.equal(warnings.length, 1);
  assert.match(warnings[0], /B2/);
  assert.deepEqual(s.doc.model.sheets[0].cells, [["1", "2", "3"], ["4", "5", "6"]], "nothing pasted");
  assert.equal(s.posts.at(-1)?.type, "init", "the grid gets the model again");
  assert.ok(posted < s.posts.length);
  // Cells the paste clips away are not checked: they are not pasted.
  await s.send({ type: "paste", sheet: 0, row: 1, col: 2, values: [["60", "x"], ["y"]] });
  assert.deepEqual(s.doc.model.sheets[0].cells, [["1", "2", "3"], ["4", "5", "60"]]);
});

// ------------------------------------------------------------ exact bits: -0 and NaN payloads

test(".mat: compressed and big-endian variables survive an edit to a neighbour, and take one themselves", async () => {
  for (const le of [true, false]) {
    const a = matrix("A", "double", [[1, -0], [3, 4]], { le, compressed: true });
    const b = matrix("B", "uint16", [[10, 20]], { le });
    const bytes = concat([header(le), a, b]);
    let s = await h.open(bytes, "a.mat");
    await s.edit(1, 0, 1, "21");
    let out = await s.save();
    assert.ok(same(out.subarray(128, 128 + a.length), a), "the compressed neighbour keeps its bytes");
    assert.deepEqual(readMat(out)[1].values, [10, 21]);

    s = await h.open(bytes, "a.mat");
    await s.edit(0, 0, 0, "2");
    out = await s.save();
    const v = readMat(out)[0];
    assert.equal(v.values[0], 2);
    assert.ok(Object.is(v.values[2], -0), `-0 in A(1,2) became ${v.values[2]}`);
  }
});

const QNAN_PAYLOAD = 0x7ff8000000000123n;
const SNAN = 0x7ff0000000000001n;
const NEG_NAN = 0xfff8000000000000n;
const NEG_ZERO = 0x8000000000000000n;
/** A 2x2 double whose first column holds two NaNs with other bits than JavaScript's, and -0 at (1,2). */
const oddDoubles = (opts = {}) =>
  matrix("D", "double", [[0, 0], [0, 5]], {
    ...opts,
    patch: (dv, le) => {
      dv.setBigUint64(0, QNAN_PAYLOAD, le);
      dv.setBigUint64(8, SNAN, le);
      dv.setBigUint64(16, NEG_ZERO, le);
    },
  });

test(".mat: NaN payloads, a signalling NaN, a negative NaN and -0 keep their bits through an edit, plain, compressed and big-endian", async () => {
  for (const le of [true, false]) {
    for (const compressed of [false, true]) {
      const d = oddDoubles({ le, compressed });
      const sgl = matrix("S", "single", [[0, 0], [0, 1]], {
        le,
        compressed,
        patch: (dv, le2) => {
          dv.setUint32(0, 0x7fc00123, le2);
          dv.setUint32(4, 0xffc00000, le2);
          dv.setUint32(8, 0x80000000, le2);
        },
      });
      const n = matrix("N", "double", [[1, 2]], { le, compressed, patch: (dv, le2) => dv.setBigUint64(0, NEG_NAN, le2) });
      const bytes = concat([header(le), d, sgl, n]);
      const s = await h.open(bytes, "a.mat");
      assert.equal(s.doc.model.sheets[0].cells[0][1], "-0", "the grid shows -0");
      await s.edit(0, 1, 1, "6");
      await s.edit(1, 1, 1, "2");
      await s.edit(2, 0, 1, "3");
      const after = readMat(await s.save());
      const where = `${le ? "little" : "big"}-endian${compressed ? ", compressed" : ""}`;
      assert.deepEqual(after[0].bits.slice(0, 3), [QNAN_PAYLOAD, SNAN, NEG_ZERO], `double, ${where}`);
      assert.equal(after[0].values[3], 6);
      assert.deepEqual(after[1].bits.slice(0, 3), [0x7fc00123n, 0xffc00000n, 0x80000000n], `single, ${where}`);
      assert.equal(after[1].values[3], 2);
      assert.equal(after[2].bits[0], NEG_NAN, `negative NaN, ${where}`);
      assert.equal(after[2].values[1], 3);
    }
  }
});

test(".mat: NaN payloads and -0 keep their bits through row and column inserts and deletes", async () => {
  const bytes = file(oddDoubles());
  let s = await h.open(bytes, "a.mat");
  await s.send({ type: "structural", sheet: 0, op: "addRow", index: 0 });
  await s.send({ type: "structural", sheet: 0, op: "addCol", index: 0 });
  // Now 3x3: row 0 and column 0 are new, the old grid sits at (1..2, 1..2).
  let v = readMat(await s.save())[0];
  assert.deepEqual(v.dims, [3, 3]);
  assert.deepEqual(v.bits.slice(4, 6), [QNAN_PAYLOAD, SNAN]);
  assert.equal(v.bits[7], NEG_ZERO);
  assert.deepEqual(v.values.slice(0, 4), [0, 0, 0, 0], "new cells are 0");

  s = await h.open(bytes, "a.mat");
  await s.send({ type: "structural", sheet: 0, op: "delRow", index: 0 });
  v = readMat(await s.save())[0];
  assert.deepEqual(v.dims, [1, 2]);
  assert.deepEqual(v.bits, [SNAN, 0x4014000000000000n]);

  s = await h.open(bytes, "a.mat");
  await s.send({ type: "structural", sheet: 0, op: "delCol", index: 0 });
  v = readMat(await s.save())[0];
  assert.deepEqual(v.dims, [2, 1]);
  assert.deepEqual(v.bits, [NEG_ZERO, 0x4014000000000000n]);

  // Undo of every move gives back the file as it was.
  s = await h.open(bytes, "a.mat");
  await s.send({ type: "structural", sheet: 0, op: "addRow", index: 1 });
  await s.send({ type: "structural", sheet: 0, op: "delCol", index: 0 });
  s.undo();
  s.undo();
  assert.ok(same(await s.save(), bytes));
});

test(".mat: a NaN or -0 typed into a cell, or a new cell on a NaN's old place, is written as typed", async () => {
  const bytes = file(oddDoubles());
  let s = await h.open(bytes, "a.mat");
  // Delete row 0 and add a row at the end: (1,0) is now a new cell, not the old NaN.
  await s.send({ type: "structural", sheet: 0, op: "delRow", index: 0 });
  await s.send({ type: "structural", sheet: 0, op: "addRow" });
  await s.edit(0, 1, 0, "NaN");
  await s.edit(0, 1, 1, "-0");
  let v = readMat(await s.save())[0];
  assert.deepEqual(v.dims, [2, 2]);
  assert.equal(v.bits[0], SNAN, "the NaN that moved up keeps its bits");
  assert.ok(Number.isNaN(v.values[1]));
  assert.notEqual(v.bits[1], QNAN_PAYLOAD, "a typed NaN is a plain NaN");
  assert.equal(v.bits[3], NEG_ZERO, "a typed -0 is -0");

  s = await h.open(bytes, "a.mat");
  await s.edit(0, 0, 0, "0");
  v = readMat(await s.save())[0];
  assert.equal(v.bits[0], 0n);
});

test(".mat: data held in the 4-byte tag form is edited, and its other element kept", async () => {
  const bytes = file(
    matrix("I", "int16", [[-7, 6]], { small: true }),
    matrix("S", "single", [[1]], { small: true, patch: (dv, le) => dv.setUint32(0, 0x80000000, le) }),
  );
  const s = await h.open(bytes, "a.mat");
  assert.equal(s.doc.model.sheets[1].cells[0][0], "-0");
  await s.edit(0, 0, 1, "9");
  await s.edit(1, 0, 0, "2.5");
  const after = readMat(await s.save());
  assert.deepEqual(after[0].values, [-7, 9]);
  assert.deepEqual(after[1].values, [2.5]);
});

test(".mat: a double stored compactly as miINT16 keeps its values through an edit and a row insert", async () => {
  const bytes = file(matrix("A", "double", [[-300, 2], [3, 4]], { dataFmt: CLASSES.int16 }));
  let s = await h.open(bytes, "a.mat");
  await s.edit(0, 1, 1, "0.25");
  assert.deepEqual(readMat(await s.save())[0].values, [-300, 3, 2, 0.25]);
  s = await h.open(bytes, "a.mat");
  await s.send({ type: "structural", sheet: 0, op: "addRow", index: 0 });
  assert.deepEqual(readMat(await s.save())[0].values, [0, -300, 3, 0, 2, 4]);
});

test(".mat: an unedited value stored in another integer type is kept as it is, even one its class would not take typed", async () => {
  // A logical holding 2, stored as miINT8: as stored in miUINT8, an edit elsewhere and a row insert keep the 2.
  const bytes = file(matrix("L", "logical", [[2, 1]], { dataFmt: CLASSES.int8 }));
  let s = await h.open(bytes, "a.mat");
  await s.edit(0, 0, 1, "0");
  let v = readMat(await s.save())[0];
  assert.deepEqual(v.values, [2, 0]);
  s = await h.open(bytes, "a.mat");
  await s.send({ type: "structural", sheet: 0, op: "addRow", index: 0 });
  v = readMat(await s.save())[0];
  assert.deepEqual(v.values, [0, 2, 0, 1]);
  // Typed, a 2 is still refused.
  const { warnings } = await typeInto(bytes, "2", 0, 1);
  assert.equal(warnings.length, 1);
  // Integer classes keep their values stored in a smaller type, at both ends.
  const big = file(matrix("I", "int64", [[-2147483648, 7, 2147483647]], { dataFmt: CLASSES.int32 }));
  s = await h.open(big, "a.mat");
  await s.edit(0, 0, 1, "42");
  assert.deepEqual(readMat(await s.save())[0].values, [-2147483648n, 42n, 2147483647n]);
});

test(".mat: a stored value the class's own type cannot hold is refused on save, naming the variable and the cell", () => {
  for (const [cls, dataFmt, values] of [["logical", CLASSES.int8, [[1, -1]]], ["uint8", CLASSES.int16, [[1, 300]]], ["int8", CLASSES.uint8, [[1, 200]]]]) {
    const model = readModel(file(matrix("V", cls, values, { dataFmt })), "mat");
    model.sheets[0].cells[0][0] = "0";
    assert.throws(() => h.workbook.serializeModel(model), /V\(1,2\)/, `${cls}: saved without a word`);
  }
});

// ------------------------------------------------------------ char arrays

/** Rows of a saved char variable as strings, read from its column-major code units. */
function charRows(v) {
  const [rows, cols] = v.dims;
  return Array.from({ length: rows }, (_, r) => String.fromCharCode(...Array.from({ length: cols }, (_, c) => v.values[c * rows + r])));
}

test(".mat: editing one row of a char array keeps the other rows' trailing spaces and the width", async () => {
  const bytes = file(charMatrix("C", ["abc   ", "de    "]));
  const s = await h.open(bytes, "a.mat");
  await s.edit(0, 0, 0, "xyz");
  const v = readMat(await s.save())[0];
  assert.deepEqual(v.dims, [2, 6], `char array went from 2x6 to ${v.dims.join("x")}`);
  assert.deepEqual(charRows(v), ["xyz   ", "de    "]);
});

test(".mat: editing one row of a char array keeps a NUL and a tab in another row", async () => {
  const bytes = file(charMatrix("C", ["ab", "c\0", "d\t"]));
  const s = await h.open(bytes, "a.mat");
  await s.edit(0, 0, 0, "xy");
  const v = readMat(await s.save())[0];
  assert.deepEqual(charRows(v), ["xy", "c\0", "d\t"]);
});

test(".mat: a char row typed longer than the array widens it, and the other rows are padded with spaces", async () => {
  const bytes = file(charMatrix("C", ["ab", "cd"]));
  const s = await h.open(bytes, "a.mat");
  await s.edit(0, 1, 0, "efgh");
  const v = readMat(await s.save())[0];
  assert.deepEqual(charRows(v), ["ab  ", "efgh"]);
});

test(".mat: an unedited char array keeps its exact bytes after a row insert and its undo, and the inserted row is spaces", async () => {
  const bytes = file(charMatrix("C", ["a\0 ", "b\té"]), matrix("N", "double", [[1]]));
  const s = await h.open(bytes, "a.mat");
  await s.send({ type: "structural", sheet: 0, op: "addRow", index: 1 });
  const v = readMat(await s.save())[0];
  assert.deepEqual(charRows(v), ["a\0 ", "   ", "b\té"]);
  s.undo();
  assert.ok(same(await s.save(), bytes));
});

test(".mat: a column cannot be added to a char variable, nor text typed or pasted past its column A", async () => {
  const bytes = file(charMatrix("C", ["ab", "cd"]));
  const s = await h.open(bytes, "a.mat");
  const warned = h.fake.warnings.length;
  await s.send({ type: "structural", sheet: 0, op: "addCol", index: 1 });
  assert.equal(s.doc.model.sheets[0].cells[0].length, 1, "no column added");
  await s.edit(0, 0, 1, "TYPED");
  await s.send({ type: "paste", sheet: 0, row: 0, col: 0, values: [["x", "y"]] });
  const warnings = h.fake.warnings.slice(warned).map((w) => w.message);
  assert.equal(warnings.length, 3, "each refusal says why");
  for (const w of warnings) assert.match(w, /char/);
  assert.deepEqual(s.doc.model.sheets[0].cells, [["ab"], ["cd"]]);
  assert.ok(same(await s.save(), bytes));
  // A paste that stays in column A is taken.
  await s.send({ type: "paste", sheet: 0, row: 1, col: 0, values: [["zz"]] });
  assert.deepEqual(charRows(readMat(await s.save())[0]), ["ab", "zz"]);
});

test(".mat: a char array stored as miUTF8 stays single bytes while its text is ASCII, and is widened for other text", async () => {
  // ["ab"; "cd"] as miUTF8, column-major: a c b d.
  const flags = new Uint8Array(8);
  flags[0] = 4;
  const dims = new Uint8Array(8);
  new DataView(dims.buffer).setInt32(0, 2, true);
  new DataView(dims.buffer).setInt32(4, 2, true);
  const el = element(mi.MATRIX, concat([element(mi.UINT32, flags), element(mi.INT32, dims), element(mi.INT8, Buffer.from("U")), element(mi.UTF8, Buffer.from("acbd"))]));
  const bytes = file(el);
  let s = await h.open(bytes, "a.mat");
  await s.edit(0, 0, 0, "xy");
  let out = await s.save();
  assert.deepEqual(charRows(readMat(out)[0]), ["xy", "cd"]);
  assert.ok(Buffer.from(out).includes(Buffer.from("xcyd")), "written as single bytes");
  s = await h.open(bytes, "a.mat");
  await s.edit(0, 1, 0, "é€");
  out = await s.save();
  assert.deepEqual(charRows(readMat(out)[0]), ["ab", "é€"]);
});

test(".mat: a char array stored as miUTF8 with a byte that is not ASCII is shown read-only and saved as it was", async () => {
  // ["a\xe9b"; "xyz"] as miUTF8, one byte per character: 0xE9 alone is not UTF-8, so what it stands for is a guess.
  const flags = new Uint8Array(8);
  flags[0] = 4;
  const dims = new Uint8Array(8);
  new DataView(dims.buffer).setInt32(0, 2, true);
  new DataView(dims.buffer).setInt32(4, 3, true);
  const el = element(mi.MATRIX, concat([element(mi.UINT32, flags), element(mi.INT32, dims), element(mi.INT8, Buffer.from("U")), element(mi.UTF8, Buffer.from([0x61, 0x78, 0xe9, 0x79, 0x62, 0x7a]))]));
  const bytes = file(matrix("A", "double", [[1]]), el);
  const s = await h.open(bytes, "a.mat");
  assert.equal(s.doc.model.sheets[1].editable, false, "the char array is read-only");
  await s.edit(1, 1, 0, "XYZ");
  await s.edit(0, 0, 0, "2");
  const out = await s.save();
  assert.ok(same(out.subarray(out.length - el.length), el), "the char array keeps its bytes");
  assert.equal(readMat(out)[0].values[0], 2);
});

test(".mat: a number typed past the last column of a lower row widens the variable instead of being dropped", async () => {
  const bytes = file(matrix("A", "double", [[1, 2], [3, 4]]));
  const s = await h.open(bytes, "a.mat");
  await s.edit(0, 1, 2, "9");
  const v = readMat(await s.save())[0];
  assert.deepEqual(v.dims, [2, 3]);
  assert.deepEqual(v.values, [1, 3, 2, 4, 0, 9], "the 9 is kept and the new cell above it is 0");
});

test(".mat: the writer itself refuses text a class cannot hold, so a model it was never checked on is not saved with a guess", () => {
  const bytes = file(matrix("S", "single", [[1, 2]]), matrix("D", "double", [[1]]));
  for (const [si, text] of [[0, "1e-50"], [0, "1e39"], [0, "1,5"], [1, "1e-400"], [1, "abc"]]) {
    const model = readModel(bytes, "mat");
    model.sheets[si].cells[0][0] = text;
    assert.throws(() => h.workbook.serializeModel(model), /single|double|number/, `"${text}" was written`);
  }
});

// ------------------------------------------------------------ bounds on what a file shows

const { loadTs: loadMatTs } = require("./helpers/bundle");

/** A double matrix of zeros, built as bytes (no grid of numbers first). */
function zeros(name, rows, cols) {
  const flags = new Uint8Array(8);
  new DataView(flags.buffer).setUint32(0, CLASSES.double.cls, true);
  const dims = new Uint8Array(8);
  new DataView(dims.buffer).setInt32(0, rows, true);
  new DataView(dims.buffer).setInt32(4, cols, true);
  return element(mi.MATRIX, concat([element(mi.UINT32, flags), element(mi.INT32, dims), element(mi.INT8, Buffer.from(name)), element(mi.DOUBLE, new Uint8Array(rows * cols * 8))]));
}
const { parseMat } = loadMatTs("src/sheet/mat.ts");
/**
 * The limits at 1/64 of the extension's (512 MB an element, 1,024 MB a file; 20,000,000 cells a
 * variable, 20,000,000 cells and 2,097,152 rows all of them), so the tests hold little.
 */
const SMALL = { elementBytes: 8 * 1024 * 1024, fileBytes: 16 * 1024 * 1024, sheetCells: 312_500, cells: 312_500, rows: 32_768 };

test("the .mat limits the extension reads with", () => {
  const limits = loadMatTs("src/sheet/limits.ts");
  assert.deepEqual(
    [limits.MAX_MAT_ELEMENT_BYTES, limits.MAX_MAT_FILE_INFLATE_BYTES, limits.MAX_SHEET_CELLS, limits.MAX_WORKBOOK_CELLS, limits.MAX_WORKBOOK_ROWS],
    [512 * 1024 * 1024, 1024 * 1024 * 1024, 20_000_000, 20_000_000, 2_097_152],
  );
  // With the extension's limits: a variable that says it has 20,000,001 cells (its data is not
  // there; it is not read) is past what the grid shows.
  const flags = new Uint8Array(8);
  new DataView(flags.buffer).setUint32(0, CLASSES.double.cls, true);
  const dims = new Uint8Array(8);
  new DataView(dims.buffer).setInt32(0, 1, true);
  new DataView(dims.buffer).setInt32(4, 20_000_001, true);
  const big = element(mi.MATRIX, concat([element(mi.UINT32, flags), element(mi.INT32, dims), element(mi.INT8, Buffer.from("b")), element(mi.DOUBLE, new Uint8Array(0))]));
  const [b] = parseMat(file(big)).variables;
  assert.equal(b.editable, false);
  assert.match(b.note, /^1×20000001 double array, more than the 20,000,000 cells the grid shows, shown read-only/);
});

test("a variable with a size below 0 is shown read-only, with no cells, and kept as it is", () => {
  const el = matrix("neg", "double", [[1, 2]], { patch: () => {} });
  // Set the dimensions to -1 x -2 (the dims element's data starts 8 + 16 + 8 bytes in).
  const v = new DataView(el.buffer, el.byteOffset);
  v.setInt32(8 + 16 + 8, -1, true);
  v.setInt32(8 + 16 + 12, -2, true);
  const [neg] = parseMat(file(el)).variables;
  assert.equal(neg.editable, false);
  assert.deepEqual(neg.data, []);
  assert.match(neg.note, /size below 0/);
  assert.ok(same(neg.raw, el));
});

test("all the variables of a file together show at most 20,000,000 cells: the rest are read-only and kept", () => {
  // 100 x 3,125 zeros: 312,500 cells, all a file may show at the tests' scale (see SMALL).
  const big = compressed(zeros("big", 100, 3125));
  const small = matrix("small", "double", [[1], [2]]);
  const [b, s] = parseMat(file(big, small), SMALL).variables;
  assert.equal(b.editable, true);
  assert.equal(b.data.length, 100);
  assert.equal(s.editable, false);
  assert.deepEqual(s.data, []);
  assert.match(s.note, /312,500 cells and 32,768 rows/);
  assert.ok(same(s.raw, small));
});

test("all the variables of a file together show at most 2,097,152 rows, however few their cells", () => {
  // Two columns of 17,000 zeros: 34,000 rows, far under 312,500 cells (see SMALL).
  const first = compressed(zeros("first", 17_000, 1));
  const second = compressed(zeros("second", 17_000, 1));
  const [a, b] = parseMat(file(first, second), SMALL).variables;
  assert.equal(a.editable, true);
  assert.equal(a.data.length, 17_000);
  assert.equal(b.editable, false);
  assert.deepEqual(b.data, []);
  assert.match(b.note, /312,500 cells and 32,768 rows/);
});

test("a char array's cells count toward the cells all the variables of a file may show", () => {
  // 100 rows of 3,125 characters: 312,500 cells, as many as a file may show (see SMALL).
  const text = charMatrix("text", Array.from({ length: 100 }, () => "a".repeat(3125)));
  const small = matrix("small", "double", [[1], [2]]);
  const [t, s] = parseMat(file(compressed(text), small), SMALL).variables;
  assert.equal(t.editable, true);
  assert.equal(t.data.length, 100);
  assert.equal(s.editable, false);
  assert.match(s.note, /312,500 cells and 32,768 rows/);
});

/** A double matrix element with the given sizes, name and no data past what the sizes need (zeros). */
function sized(name, dims) {
  const flags = new Uint8Array(8);
  new DataView(flags.buffer).setUint32(0, CLASSES.double.cls, true);
  const d = new Uint8Array(dims.length * 4);
  dims.forEach((n, i) => new DataView(d.buffer).setInt32(i * 4, n, true));
  const count = dims.reduce((a, b) => a * Math.max(b, 0), 1);
  return element(mi.MATRIX, concat([element(mi.UINT32, flags), element(mi.INT32, d), element(mi.INT8, Buffer.from(name)), element(mi.DOUBLE, new Uint8Array(count * 8))]));
}

test("a variable whose name is longer than 63 bytes, MATLAB's limit, is not read, and is kept as it is", () => {
  const long = sized("n".repeat(64), [1, 1]);
  const ok = sized("m".repeat(63), [1, 1]);
  const [a, b] = parseMat(file(compressed(long), ok)).variables;
  assert.equal(a.name, "(unreadable)");
  assert.match(a.note, /name is longer than 63 bytes/);
  assert.equal(a.editable, false);
  assert.ok(same(a.raw, compressed(long)));
  assert.equal(b.name.length, 63);
  assert.equal(b.editable, true);
});

test("a variable of more than 32 dimensions is not read, and a note shows only the first sizes", () => {
  const many = sized("many", Array(33).fill(1));
  const [m] = parseMat(file(many)).variables;
  assert.equal(m.name, "(unreadable)");
  assert.match(m.note, /more than 32 dimensions/);
  assert.ok(same(m.raw, many));
  const nd = sized("nd", [1, 1, 1, 1, 1, 1, 1, 1, 1, 2]);
  const [v] = parseMat(file(nd)).variables;
  assert.equal(v.note, "1×1×1×1×… (10 dimensions) double array (N-D), shown read-only");
  const neg = sized("neg", [1, 1, 1, 1, 1, -1]);
  assert.match(parseMat(file(neg)).variables[0].note, /size below 0 \(1×1×1×1×… \(6 dimensions\)\)/);
});

test("the compressed elements of one file unpack to at most what the file may (1,024 MB); the rest are kept unread", () => {
  // 17 elements of 1 x 131,072 zeros: 1 MB and a few bytes each, 17 MB in all.
  const one = compressed(zeros("z", 1, 131_072));
  const vars = parseMat(file(...Array(17).fill(one)), SMALL).variables;
  const refused = vars.map((v, i) => [i, v.name === "(unreadable)"]).filter(([, u]) => u).map(([i]) => i);
  assert.deepEqual(refused, [15, 16]);
  assert.match(vars[15].note, /unpack to more than 16 MB together/);
  assert.match(vars[16].note, /unpack to more than 16 MB together/);
  assert.ok(same(vars[16].raw, one));
  // With the extension's limits all 17 are read.
  assert.ok(parseMat(file(...Array(17).fill(one))).variables.every((v) => v.name === "z"));
});

test("Save As .csv of a .mat says that text starting with = may run as a formula", async () => {
  h.fake.warnings.length = 0;
  const s = await h.open(file(charMatrix("c", ["=HYPERLINK(1)"]), matrix("d", "double", [[-1, 2]])), "a.mat");
  const csv = Buffer.from(await s.saveAs("a.csv")).toString("utf8");
  assert.match(csv, /^=HYPERLINK\(1\)/);
  const notes = h.fake.warnings.filter((w) => !w.modal && /formula/.test(w.message));
  assert.equal(notes.length, 1, "one note after the save");
  assert.match(notes[0].message, /A1/);
  assert.match(notes[0].message, /may run them as formulas/);
});

/** A compressed 1 x n double variable of zeros, deflated a chunk at a time (n * 8 bytes are never held). */
async function compressedZeros(name, n) {
  const head = zeros(name, 1, 0);
  // zeros(name, 1, 0) has an empty miDOUBLE element at its end; grow it and the miMATRIX to n doubles.
  const bytes = n * 8;
  const out = Buffer.from(head);
  out.writeUInt32LE(out.readUInt32LE(4) + bytes, 4);
  out.writeInt32LE(n, 8 + 16 + 8 + 4);
  out.writeUInt32LE(bytes, out.length - 4);
  const z = zlib.createDeflate();
  const parts = [];
  z.on("data", (d) => parts.push(d));
  const done = new Promise((resolve) => z.on("end", resolve));
  z.write(out);
  const chunk = Buffer.alloc(8 * 1024 * 1024);
  for (let left = bytes; left > 0; left -= chunk.length) {
    if (!z.write(left >= chunk.length ? chunk : chunk.subarray(0, left))) await new Promise((r) => z.once("drain", r));
  }
  z.end();
  await done;
  const body = Buffer.concat(parts);
  const el = new Uint8Array(8 + body.length);
  new DataView(el.buffer).setUint32(0, mi.COMPRESSED, true);
  new DataView(el.buffer).setUint32(4, body.length, true);
  el.set(body, 8);
  return el;
}

test("a compressed element past what one may unpack to (512 MB) is charged that: the elements after it are still read", async () => {
  const big = await compressedZeros("big", 8 * 1024 * 1024 / 8 + 1);
  const small = compressed(matrix("s", "double", [[1, 2]]));
  const vars = parseMat(file(big, small, small), SMALL).variables;
  assert.equal(vars[0].name, "(unreadable)");
  assert.match(vars[0].note, /more than 8 MB/);
  assert.deepEqual(vars.slice(1).map((v) => [v.name, v.editable]), [["s", true], ["s", true]]);
});

test("a compressed element that fails after unpacking is charged for it too: bad checksums and cut-short streams", () => {
  // 16 elements of 1 MB of zeros (about 1 KB of zlib) that fail at their end, then a good one.
  const one = compressed(zeros("z", 1, 131_072));
  const badSum = Uint8Array.from(one);
  badSum[badSum.length - 1] ^= 0xff;
  const cut = Uint8Array.from(one.subarray(0, one.length - 6));
  new DataView(cut.buffer).setUint32(4, cut.length - 8, true);
  const good = compressed(matrix("s", "double", [[1, 2]]));
  for (const [name, bad] of [["bad checksum", badSum], ["cut short", cut]]) {
    const vars = parseMat(file(...Array(16).fill(bad), good), SMALL).variables;
    assert.ok(vars.slice(0, 16).every((v) => v.name === "(unreadable)"), name);
    assert.equal(vars[16].name, "(unreadable)", name);
    assert.match(vars[16].note, /unpack to more than 16 MB together/, name);
    assert.ok(same(vars[16].raw, good), name);
  }
});

test("a file of more variables than a workbook has sheets: the first 65,534 are read, a last sheet says how many are not, and a save keeps them", async () => {
  // 65,540 variables of one number each, named v0 to v65539.
  const vars = Array.from({ length: 65_540 }, (_, i) => matrix(`v${i}`, "double", [[i]]));
  const bytes = file(...vars);
  const parsed = parseMat(bytes);
  assert.equal(parsed.variables.length, 65_534);
  assert.equal(parsed.unread, 6);
  assert.ok(same(parsed.tail, concat(vars.slice(65_534))), "the variables not read are the file's last bytes, kept as they are");
  // At the tests' scale: 5 variables at most, so 4 are read and the other 4 listed as not read.
  const few = parseMat(file(...vars.slice(0, 8)), { ...SMALL, variables: 5 });
  assert.deepEqual([few.variables.map((v) => v.name), few.unread], [["v0", "v1", "v2", "v3"], 4]);
  // Exactly 5: all are read, and no sheet says otherwise.
  assert.deepEqual([parseMat(file(...vars.slice(0, 5)), { ...SMALL, variables: 5 }).variables.length, parseMat(file(...vars.slice(0, 5)), { ...SMALL, variables: 5 }).unread], [5, 0]);

  const s = await h.open(bytes, "a.mat");
  const model = s.doc.model;
  assert.equal(model.sheets.length, 65_535);
  const last = model.sheets[65_534];
  assert.equal(last.name, "(not read)");
  assert.equal(last.editable, false);
  assert.match(last.note, /^This file has 6 more variables, which are not read: a file shows at most 65,535 sheets here\. They are kept as they are, and saved back unchanged\.$/);
  await s.edit(0, 0, 0, "42");
  const saved = readMat(await s.save());
  assert.equal(saved.length, 65_540);
  assert.equal(saved[0].name, "v0");
  assert.deepEqual(saved.slice(65_534).map((v) => v.name), ["v65534", "v65535", "v65536", "v65537", "v65538", "v65539"]);
});
