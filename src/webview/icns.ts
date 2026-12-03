// ICNS preview. The container parser is our own: a "icns" header followed by
// [4-char type][u32 length][data] entries. JPEG 2000 entries are skipped.
import { onLoad } from "./common";
import { showImageViewer, rgbaToCanvas, type ImagePage } from "./imageview";

/** Legacy RLE-compressed RGB entries and the type of their separate 8-bit mask entry. */
const LEGACY_RGB: Record<string, { size: number; mask: string }> = {
  is32: { size: 16, mask: "s8mk" },
  il32: { size: 32, mask: "l8mk" },
  ih32: { size: 48, mask: "h8mk" },
  it32: { size: 128, mask: "t8mk" },
};

const LABELS: Record<string, string> = {
  icp4: "16×16",
  icp5: "32×32",
  icp6: "64×64",
  ic07: "128×128",
  ic08: "256×256",
  ic09: "512×512",
  ic10: "512×512@2x",
  ic11: "16×16@2x",
  ic12: "32×32@2x",
  ic13: "128×128@2x",
  ic14: "256×256@2x",
  ic04: "16×16 ARGB",
  ic05: "32×32 ARGB",
  icsb: "18×18",
  icsB: "36×36",
  sb24: "24×24",
  SB24: "24×24@2x",
};

/** Metadata entries that are not images. */
const NON_IMAGE = new Set(["TOC ", "icnV", "name", "info"]);

const fourCC = (b: Uint8Array, at = 0) => String.fromCharCode(b[at], b[at + 1], b[at + 2], b[at + 3]);

function isPng(d: Uint8Array): boolean {
  return d.length > 8 && d[0] === 137 && d[1] === 80 && d[2] === 78 && d[3] === 71;
}

/** JP2 container ("jP" at offset 4) or raw J2K codestream (FF 4F FF 51). */
function isJpeg2000(d: Uint8Array): boolean {
  return (d.length > 12 && d[4] === 106 && d[5] === 80) || (d[0] === 255 && d[1] === 79 && d[2] === 255 && d[3] === 81);
}

/**
 * Decode an Apple RLE run list from `src[pos]` into one channel of `out`
 * (every `stride`-th byte starting at `offset`). Returns the new read position.
 */
function unpackRle(src: Uint8Array, pos: number, count: number, out: Uint8Array, offset: number, stride: number): number {
  let written = 0;
  while (written < count && pos < src.length) {
    const control = src[pos++];
    if (control & 128) {
      // Repeat the next byte (control - 125) times.
      const run = control - 125;
      const value = src[pos++];
      for (let i = 0; i < run && written < count; i++) out[offset + stride * written++] = value;
    } else {
      // Copy (control + 1) literal bytes.
      const run = control + 1;
      for (let i = 0; i < run && written < count; i++) out[offset + stride * written++] = src[pos++];
    }
  }
  return pos;
}

/** Build RGBA for a legacy RGB entry (with optional mask) or an "ARGB" entry. */
function decodeLegacy(data: Uint8Array, size: number, mask: Uint8Array | undefined, argb: boolean): Uint8ClampedArray {
  const count = size * size;
  const rgba = new Uint8Array(count * 4);
  let pos = 0;
  if (argb) {
    pos = 4; // skip "ARGB" magic; alpha plane comes first
    pos = unpackRle(data, pos, count, rgba, 3, 4);
  } else if (size === 128 && data.length >= 4 && data[0] === 0 && data[1] === 0 && data[2] === 0 && data[3] === 0) {
    pos = 4; // it32 has a 4-byte zero header
  }
  const uncompressed = !argb && data.length - pos === count * 3;
  for (const channel of [0, 1, 2]) {
    if (uncompressed) {
      for (let i = 0; i < count; i++) rgba[i * 4 + channel] = data[pos + i * 3 + channel];
    } else {
      pos = unpackRle(data, pos, count, rgba, channel, 4);
    }
  }
  if (!argb) {
    for (let i = 0; i < count; i++) rgba[i * 4 + 3] = mask && mask.length >= count ? mask[i] : 255;
  }
  return new Uint8ClampedArray(rgba.buffer);
}

async function decodePng(data: Uint8Array): Promise<HTMLCanvasElement> {
  const bitmap = await createImageBitmap(new Blob([data as BlobPart], { type: "image/png" }));
  const canvas = document.createElement("canvas");
  canvas.width = bitmap.width;
  canvas.height = bitmap.height;
  canvas.getContext("2d")!.drawImage(bitmap, 0, 0);
  bitmap.close();
  return canvas;
}

onLoad(async (msg) => {
  const bytes = msg.bytes;
  const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
  if (fourCC(bytes) !== "icns") throw new Error("Not an .icns file.");

  // Walk the entries; a bad length ends parsing.
  const end = Math.min(view.getUint32(4), bytes.length);
  const entries = new Map<string, Uint8Array>();
  const order: string[] = [];
  let at = 8;
  while (at + 8 <= end) {
    const type = fourCC(bytes, at);
    const length = view.getUint32(at + 4);
    if (length < 8 || at + length > bytes.length) break;
    entries.set(type, bytes.subarray(at + 8, at + length));
    order.push(type);
    at += length;
  }

  const pages: (ImagePage & { area: number })[] = [];
  let skippedJ2k = 0;
  for (const type of order) {
    if (NON_IMAGE.has(type) || type.endsWith("mk")) continue;
    const data = entries.get(type)!;
    if (isPng(data)) {
      const canvas = await decodePng(data);
      pages.push({
        label: LABELS[type] || type,
        width: canvas.width,
        height: canvas.height,
        area: canvas.width * canvas.height,
        draw: () => canvas,
      });
    } else if (isJpeg2000(data)) {
      skippedJ2k++;
    } else if (LEGACY_RGB[type]) {
      const { size, mask } = LEGACY_RGB[type];
      const rgba = decodeLegacy(data, size, entries.get(mask), false);
      pages.push({
        label: LABELS[type] || `${size}×${size}`,
        width: size,
        height: size,
        area: size * size,
        draw: () => rgbaToCanvas(size, size, rgba),
      });
    } else if ((type === "ic04" || type === "ic05") && fourCC(data) === "ARGB") {
      const size = type === "ic04" ? 16 : 32;
      const rgba = decodeLegacy(data, size, undefined, true);
      pages.push({
        label: LABELS[type],
        width: size,
        height: size,
        area: size * size,
        draw: () => rgbaToCanvas(size, size, rgba),
      });
    }
  }

  if (pages.length === 0) {
    throw new Error(
      skippedJ2k
        ? "This icon only contains JPEG 2000 images, which the preview cannot decode."
        : "No images were found in this icon.",
    );
  }
  pages.sort((a, b) => b.area - a.area); // largest first

  const details: [string, string][] = [
    ["Format", "Apple icon (ICNS)"],
    ["Sizes", String(pages.length)],
  ];
  if (skippedJ2k) details.push(["Skipped", `${skippedJ2k} JPEG 2000 image${skippedJ2k === 1 ? "" : "s"}`]);
  await showImageViewer(msg.name, pages, details);
});
