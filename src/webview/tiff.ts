/// <reference path="./utif.d.ts" />
import UTIF from "utif";
import { onLoad } from "./common";
import { showImageViewer, rgbaToCanvas, sliceBuffer, type ImagePage } from "./imageview";

const COMPRESSION: Record<number, string> = {
  1: "none",
  2: "CCITT RLE",
  3: "CCITT G3",
  4: "CCITT G4",
  5: "LZW",
  6: "JPEG (old)",
  7: "JPEG",
  8: "Deflate",
  32773: "PackBits",
  32946: "Deflate",
  34712: "JPEG 2000",
  50000: "Zstandard",
};

const PHOTOMETRIC: Record<number, string> = {
  0: "WhiteIsZero",
  1: "BlackIsZero",
  2: "RGB",
  3: "Palette",
  4: "Mask",
  5: "CMYK",
  6: "YCbCr",
  8: "CIELab",
};

/** First value of a TIFF tag (UTIF exposes tag N as `tN`, an array). */
function tag(ifd: any, id: number): any {
  const value = ifd[`t${id}`];
  return Array.isArray(value) ? value[0] : undefined;
}

onLoad(async (msg) => {
  const buffer = sliceBuffer(msg.bytes);
  // Keep only IFDs that have ImageWidth (256) and ImageLength (257).
  const ifds = UTIF.decode(buffer).filter((ifd) => tag(ifd, 256) && tag(ifd, 257));
  if (ifds.length === 0) throw new Error("No images were found in this TIFF.");

  const pages: ImagePage[] = ifds.map((ifd, i) => {
    const width = Number(tag(ifd, 256));
    const height = Number(tag(ifd, 257));
    // NewSubfileType (254) bit 0 marks a reduced-resolution image.
    const isThumbnail = Number(tag(ifd, 254) ?? 0) & 1;
    return {
      label: isThumbnail ? `Thumbnail ${i + 1}` : `Page ${i + 1}`,
      width,
      height,
      draw: () => {
        UTIF.decodeImage(buffer, ifd);
        return rgbaToCanvas(width, height, UTIF.toRGBA8(ifd));
      },
    };
  });

  const first = ifds[0];
  const bitsPerSample = first.t258?.join("/") ?? "1";
  const details: [string, string][] = [
    ["Format", "TIFF"],
    ["Compression", COMPRESSION[Number(tag(first, 259) ?? 1)] ?? `code ${tag(first, 259)}`],
    ["Color", PHOTOMETRIC[Number(tag(first, 262))] ?? "unknown"],
    ["Bits per sample", bitsPerSample],
    ["Images", String(ifds.length)],
  ];
  const xResolution = tag(first, 282);
  if (xResolution) {
    // ResolutionUnit (296): 3 = centimetre, otherwise treated as inch.
    details.push(["Resolution", `${Math.round(Number(xResolution))} ${Number(tag(first, 296)) === 3 ? "dpcm" : "dpi"}`]);
  }
  const software = first.t305;
  if (software?.[0]) details.push(["Software", String(software[0])]);

  await showImageViewer(msg.name, pages, details);
});
