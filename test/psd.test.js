"use strict";
// The PSD preview's reading (src/webview/psd.ts) of Photoshop files written field by field
// (helpers/psd-fixtures.js): the composite, each layer's pixels and place, the group and the
// hidden layer. Read twice: with the preview's own options, which make canvases (here a
// stand-in that keeps the pixels put into it), and as image data.
const test = require("node:test");
const assert = require("node:assert/strict");
const crypto = require("crypto");
const { readPsd, initializeCanvas } = require("ag-psd");
const { fixtures, rgba } = require("./helpers/psd-fixtures");

const imageData = (width, height) => ({ width, height, data: new Uint8ClampedArray(width * height * 4) });
/** A canvas that keeps what is put into it whole; the library draws a layer with one putImageData at 0, 0. */
function canvas(width, height) {
  const c = { width, height, pixels: undefined };
  c.getContext = () => ({
    createImageData: imageData,
    putImageData(image, x, y) {
      assert.equal(x, 0);
      assert.equal(y, 0);
      assert.equal(image.width, c.width);
      assert.equal(image.height, c.height);
      c.pixels = { width: image.width, height: image.height, data: Uint8ClampedArray.from(image.data) };
    },
  });
  return c;
}
initializeCanvas(canvas, imageData);

/** As psd.ts reads (canvases), or as image data: each layer's and the composite's pixels either way. */
const MODES = {
  canvas: (bytes) => {
    const psd = readPsd(bytes, { skipThumbnail: true, useImageData: false, throwForMissingFeatures: false, logMissingFeatures: false });
    const pixelsOf = (o) => {
      o.imageData = o.canvas?.pixels;
      for (const child of o.children ?? []) pixelsOf(child);
    };
    pixelsOf(psd);
    return psd;
  },
  "image data": (bytes) => readPsd(bytes, { skipThumbnail: true, useImageData: true, throwForMissingFeatures: false, logMissingFeatures: false }),
};
const sha = (data) => crypto.createHash("sha256").update(data).digest("hex");

/** Compares pixels by size and hash: a diff of whole images is not worth making. */
function samePixels(image, expected, what) {
  assert.ok(image, `${what}: no image`);
  assert.equal(image.data.length, expected.length, `${what}: size`);
  assert.equal(sha(image.data), sha(expected), `${what}: pixels`);
}

for (const [mode, read] of Object.entries(MODES)) for (const kind of ["raw", "rle"]) {
  test(`a ${kind === "rle" ? "RLE-compressed" : "raw"} PSD read as ${mode}: the composite, each layer's pixels and place, the group and the hidden layer`, () => {
    const psd = read(fixtures()[kind]);
    assert.equal(psd.width, 40);
    assert.equal(psd.height, 30);
    assert.equal(psd.colorMode, 3);
    // Three channels: the composite is opaque.
    const composite = rgba(99, 40, 30);
    for (let i = 3; i < composite.length; i += 4) composite[i] = 255;
    samePixels(psd.imageData, composite, "composite");
    const names = (ls) => ls.map((l) => (l.children ? { [l.name]: names(l.children) } : l.name));
    assert.deepEqual(names(psd.children), ["Background", { Group: ["Inner", "Hidden"] }, "Edge"]);
    const [background, group, edge] = psd.children;
    const [inner, hidden] = group.children;
    for (const [layer, seed, box] of [
      [background, 1, [0, 0, 40, 30]],
      [inner, 2, [5, 4, 17, 13]],
      [hidden, 3, [10, 10, 18, 16]],
      [edge, 4, [30, 20, 50, 35]],
    ]) {
      assert.deepEqual([layer.left, layer.top, layer.right, layer.bottom], box, layer.name);
      samePixels(layer.imageData, rgba(seed, box[2] - box[0], box[3] - box[1]), layer.name);
      assert.ok(!layer.text && !layer.adjustment, layer.name);
    }
    assert.equal(hidden.hidden, true);
    assert.ok(!inner.hidden && !background.hidden && !group.hidden);
    assert.equal(group.imageData, undefined);
  });
}

for (const [mode, read] of Object.entries(MODES)) {
  test(`a PSD whose rows take more than one RLE run reads the same pixels, as ${mode}`, () => {
    const psd = read(fixtures().wide);
    samePixels(psd.children[0].imageData, rgba(5, 300, 2), "Wide");
  });
}
