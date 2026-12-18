"use strict";
// Small Photoshop files written field by field, so a test does not depend on the library
// that reads them: 8-bit RGB, a composite image, and layers (one hidden, two in a group).
// Layout as in Adobe's Photoshop File Formats Specification.

class Out {
  constructor() {
    this.parts = [];
  }
  u8(v) {
    this.parts.push(Buffer.from([v & 0xff]));
  }
  u16(v) {
    const b = Buffer.alloc(2);
    b.writeUInt16BE(v & 0xffff);
    this.parts.push(b);
  }
  i16(v) {
    const b = Buffer.alloc(2);
    b.writeInt16BE(v);
    this.parts.push(b);
  }
  u32(v) {
    const b = Buffer.alloc(4);
    b.writeUInt32BE(v >>> 0);
    this.parts.push(b);
  }
  i32(v) {
    const b = Buffer.alloc(4);
    b.writeInt32BE(v);
    this.parts.push(b);
  }
  bytes(b) {
    this.parts.push(Buffer.from(b));
  }
  text(s) {
    this.parts.push(Buffer.from(s, "latin1"));
  }
  buffer() {
    return Buffer.concat(this.parts);
  }
}

/** A colour for pixel (x, y) of a picture `seed`: every pixel differs, so a shift shows. */
function pixel(seed, x, y) {
  return [(seed * 50 + x * 7) & 0xff, (seed * 30 + y * 11) & 0xff, (x * y + seed) & 0xff, 255 - ((x + y + seed) & 0x3f)];
}

/** RGBA bytes, row by row, of a `w` by `h` picture `seed`. */
function rgba(seed, w, h) {
  const out = new Uint8Array(w * h * 4);
  for (let y = 0; y < h; y++) for (let x = 0; x < w; x++) out.set(pixel(seed, x, y), (y * w + x) * 4);
  return out;
}

/** One channel (0 R, 1 G, 2 B, 3 A) of `data`, a `w` by `h` RGBA picture. */
function plane(data, w, h, c) {
  const out = Buffer.alloc(w * h);
  for (let i = 0; i < w * h; i++) out[i] = data[i * 4 + c];
  return out;
}

/** PackBits of one row, in literal runs of up to 128 bytes, as Photoshop's RLE reads it. */
function packBits(row) {
  const parts = [];
  for (let i = 0; i < row.length; i += 128) {
    const run = row.subarray(i, Math.min(row.length, i + 128));
    parts.push(Buffer.from([run.length - 1]), run);
  }
  return Buffer.concat(parts);
}

/** Channel image data: compression 0 (raw) or 1 (RLE: a count per row, then the rows). */
function channelData(bytes, w, h, rle) {
  const out = new Out();
  if (!rle) {
    out.u16(0);
    out.bytes(bytes);
    return out.buffer();
  }
  const rows = [];
  for (let y = 0; y < h; y++) rows.push(packBits(bytes.subarray(y * w, (y + 1) * w)));
  out.u16(1);
  for (const r of rows) out.u16(r.length);
  for (const r of rows) out.bytes(r);
  return out.buffer();
}

function pascalName(name) {
  const n = Buffer.from(name, "latin1");
  const length = 1 + n.length;
  const padded = Math.ceil(length / 4) * 4;
  return Buffer.concat([Buffer.from([n.length]), n, Buffer.alloc(padded - length)]);
}

/** A section divider ('lsct'): 1 an open folder, 3 the end of a group. */
function divider(type) {
  const out = new Out();
  out.text("8BIM");
  out.text("lsct");
  out.u32(4);
  out.u32(type);
  return out.buffer();
}

/**
 * The file. `layers`, bottom first: { name, left, top, width, height, seed, hidden, divider }.
 * `rle` writes the composite and the layers' channels RLE-compressed, as Photoshop does.
 */
function psd({ width, height, layers, rle = false }) {
  const out = new Out();
  out.text("8BPS");
  out.u16(1);
  out.bytes(Buffer.alloc(6));
  out.u16(3);
  out.u32(height);
  out.u32(width);
  out.u16(8);
  out.u16(3);
  out.u32(0); // colour mode data
  out.u32(0); // image resources

  const records = new Out();
  const images = new Out();
  for (const l of layers) {
    const w = l.divider ? 0 : l.width;
    const h = l.divider ? 0 : l.height;
    const data = rgba(l.seed ?? 0, w, h);
    const channels = [3, 0, 1, 2].map((c) => ({ id: c === 3 ? -1 : c, bytes: channelData(plane(data, w, h, c), w, h, rle && w > 0) }));
    records.i32(l.divider ? 0 : l.top);
    records.i32(l.divider ? 0 : l.left);
    records.i32(l.divider ? 0 : l.top + h);
    records.i32(l.divider ? 0 : l.left + w);
    records.u16(channels.length);
    for (const c of channels) {
      records.i16(c.id);
      records.u32(c.bytes.length);
    }
    records.text("8BIM");
    records.text("norm");
    records.u8(255);
    records.u8(0);
    records.u8(l.hidden ? 2 : 0);
    records.u8(0);
    const extra = Buffer.concat([Buffer.alloc(4), Buffer.alloc(4), pascalName(l.name), l.divider ? divider(l.divider) : Buffer.alloc(0)]);
    records.u32(extra.length);
    records.bytes(extra);
    for (const c of channels) images.bytes(c.bytes);
  }
  let info = Buffer.concat([(() => {
    const b = Buffer.alloc(2);
    b.writeInt16BE(layers.length);
    return b;
  })(), records.buffer(), images.buffer()]);
  if (info.length % 4) info = Buffer.concat([info, Buffer.alloc(4 - (info.length % 4))]);
  const section = new Out();
  section.u32(info.length);
  section.bytes(info);
  section.u32(0); // global layer mask
  const body = section.buffer();
  out.u32(body.length);
  out.bytes(body);

  const composite = rgba(99, width, height);
  if (rle) {
    const rows = [];
    for (let c = 0; c < 3; c++) {
      const p = plane(composite, width, height, c);
      for (let y = 0; y < height; y++) rows.push(packBits(p.subarray(y * width, (y + 1) * width)));
    }
    out.u16(1);
    for (const r of rows) out.u16(r.length);
    for (const r of rows) out.bytes(r);
  } else {
    out.u16(0);
    for (let c = 0; c < 3; c++) out.bytes(plane(composite, width, height, c));
  }
  return new Uint8Array(out.buffer());
}

/** The fixtures the tests read: plain and RLE, with a group, a hidden layer and a layer partly outside the canvas. */
function fixtures() {
  const layers = [
    { name: "Background", left: 0, top: 0, width: 40, height: 30, seed: 1 },
    { name: "</Layer group>", divider: 3 },
    { name: "Inner", left: 5, top: 4, width: 12, height: 9, seed: 2 },
    { name: "Hidden", left: 10, top: 10, width: 8, height: 6, seed: 3, hidden: true },
    { name: "Group", divider: 1 },
    { name: "Edge", left: 30, top: 20, width: 20, height: 15, seed: 4 },
  ];
  return {
    raw: psd({ width: 40, height: 30, layers }),
    rle: psd({ width: 40, height: 30, layers, rle: true }),
    wide: psd({ width: 300, height: 2, layers: [{ name: "Wide", left: 0, top: 0, width: 300, height: 2, seed: 5 }], rle: true }),
  };
}

module.exports = { psd, fixtures, rgba };
