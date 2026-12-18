// Moving media on slides, host side: where each video, audio clip and GIF picture sits on
// its slide, the bytes of one GIF on demand, and which GIFs may play over the slide image.
//
// Nothing here writes to disk, and media bytes are only ever read for a GIF that is about
// to be shown. Video and audio are never read: they get a chip that opens PowerPoint.
// Deliberately free of any `vscode` import, like ./powerpoint.ts.
import * as fs from "fs";
import { inflateRawSync } from "zlib";
import { MAX_PART_BYTES, MAX_TOTAL_BYTES, MAX_XML_TOKENS, elementsNamed, parseAttrs, resolvePart, scanXml } from "./powerpoint";

export const GIF_MAX_BYTES = 5 * 1024 * 1024;
export const GIF_MAX_SIDE = 1920;
export const GIF_MAX_PER_SLIDE = 3;
/** Tags plus text runs the scan may read across the whole deck (a hostile deck stops early). */
export const SCAN_TOKEN_BUDGET = 1_000_000;
/**
 * Media items kept per slide, in z-order. Only GIF_MAX_PER_SLIDE GIFs ever play; the rest are
 * badges. The cap bounds the occlusion check (each kept item against every later shape) and
 * the manifest, so a deck with thousands of pictures per slide never holds the host.
 */
export const MAX_MEDIA_PER_SLIDE = 16;

export interface SlideMediaItem {
  kind: "gif" | "video" | "audio";
  /** Zip path, e.g. "ppt/media/image3.gif". Empty for linked (external) media. */
  entry: string;
  /** Fractions of the slide, after group transforms: the unrotated box. */
  x: number;
  y: number;
  w: number;
  h: number;
  /** Degrees, clockwise. */
  rot: number;
  flipH: boolean;
  flipV: boolean;
  /** a:srcRect with a non-zero inset (or a stretch inset, or tiling). */
  cropped: boolean;
  /** Non-rect geometry, effects, an outline, or colour/alpha changes on the picture. */
  styled: boolean;
  /** A later shape in z-order overlaps this box (or might: its position is unknown). */
  occluded: boolean;
}

/** Why a GIF doesn't play in place, or that the item is video or audio. */
export type MediaBadge = "video" | "audio" | "gif-too-big" | "gif-static";

export type SlideMediaOut = SlideMediaItem & { gif?: Uint8Array; badge?: MediaBadge };

// ---------------------------------------------------------------------------
// Zip access: the central directory, then one entry. Never inflates anything else.
// ---------------------------------------------------------------------------

interface ZipEntry {
  name: string;
  flags: number;
  method: number;
  compSize: number;
  size: number;
  localOffset: number;
}

const u16 = (b: Uint8Array, o: number): number => b[o] | (b[o + 1] << 8);
const u32 = (b: Uint8Array, o: number): number => (b[o] | (b[o + 1] << 8) | (b[o + 2] << 16)) + b[o + 3] * 0x1000000;
const u64 = (b: Uint8Array, o: number): number => u32(b, o) + u32(b, o + 4) * 0x100000000;
const utf8 = new TextDecoder("utf-8");

/** The end-of-central-directory search window: the record plus the longest comment. */
const TAIL_BYTES = 22 + 0xffff + 20;
/** A deck's central directory is about 100 bytes per part. */
const MAX_CD_BYTES = 16 * 1024 * 1024;

type CdLocation = { offset: number; size: number } | { zip64At: number };

/** Find the central directory from the archive's last bytes. */
function findCentralDirectory(tail: Uint8Array): CdLocation | undefined {
  for (let i = tail.length - 22; i >= 0 && i >= tail.length - 22 - 0xffff; i--) {
    if (tail[i] !== 0x50 || tail[i + 1] !== 0x4b || tail[i + 2] !== 5 || tail[i + 3] !== 6) continue;
    const size = u32(tail, i + 12);
    const offset = u32(tail, i + 16);
    if (size === 0xffffffff || offset === 0xffffffff || u16(tail, i + 10) === 0xffff) {
      // Zip64: the locator sits right before the end record.
      const loc = i - 20;
      if (loc < 0 || u32(tail, loc) !== 0x07064b50) return undefined;
      return { zip64At: u64(tail, loc + 8) };
    }
    return { offset, size };
  }
  return undefined;
}

function readZip64End(rec: Uint8Array): { offset: number; size: number } | undefined {
  if (rec.length < 56 || u32(rec, 0) !== 0x06064b50) return undefined;
  return { size: u64(rec, 40), offset: u64(rec, 48) };
}

function* centralEntries(cd: Uint8Array): Generator<ZipEntry> {
  let p = 0;
  while (p + 46 <= cd.length && u32(cd, p) === 0x02014b50) {
    const flags = u16(cd, p + 8);
    const method = u16(cd, p + 10);
    let compSize = u32(cd, p + 20);
    let size = u32(cd, p + 24);
    const nameLen = u16(cd, p + 28);
    const extraLen = u16(cd, p + 30);
    const commentLen = u16(cd, p + 32);
    let localOffset = u32(cd, p + 42);
    const nameEnd = p + 46 + nameLen;
    if (nameEnd + extraLen > cd.length) return;
    const name = utf8.decode(cd.subarray(p + 46, nameEnd));
    if (size === 0xffffffff || compSize === 0xffffffff || localOffset === 0xffffffff) {
      // Zip64 extra field: only the fields that overflowed, in this order.
      for (let e = nameEnd; e + 4 <= nameEnd + extraLen; ) {
        const id = u16(cd, e);
        const len = u16(cd, e + 2);
        if (id === 1) {
          let q = e + 4;
          if (size === 0xffffffff && q + 8 <= cd.length) (size = u64(cd, q)), (q += 8);
          if (compSize === 0xffffffff && q + 8 <= cd.length) (compSize = u64(cd, q)), (q += 8);
          if (localOffset === 0xffffffff && q + 8 <= cd.length) localOffset = u64(cd, q);
          break;
        }
        e += 4 + len;
      }
    }
    yield { name, flags, method, compSize, size, localOffset };
    p = nameEnd + extraLen + commentLen;
  }
}

/** Inflate one entry's data, refusing anything that doesn't match its declared size. */
function inflateEntry(e: ZipEntry, comp: Uint8Array): Uint8Array | undefined {
  if (e.flags & 1) return undefined; // encrypted entry
  if (e.method === 0) return comp.length === e.size ? comp.slice() : undefined; // a copy: the deck buffer can go
  if (e.method !== 8) return undefined;
  if (e.size === 0) return new Uint8Array(0);
  try {
    // The output can never grow past the declared size: a lying header throws here.
    const out = inflateRawSync(comp, { maxOutputLength: e.size });
    return out.length === e.size ? new Uint8Array(out.buffer, out.byteOffset, out.length) : undefined;
  } catch {
    return undefined;
  }
}

/** Upper bound on an entry's compressed bytes we are willing to read for `maxBytes` of output. */
const compLimit = (maxBytes: number): number => maxBytes + Math.ceil(maxBytes / 64) + 1024;

/** Index of a zip held in memory: entry name to its central directory record. */
function zipIndex(deck: Uint8Array): Map<string, ZipEntry> | undefined {
  let loc = findCentralDirectory(deck.subarray(Math.max(0, deck.length - TAIL_BYTES)));
  if (loc && "zip64At" in loc) loc = readZip64End(deck.subarray(loc.zip64At, loc.zip64At + 56));
  if (!loc || loc.size > MAX_CD_BYTES || loc.offset + loc.size > deck.length) return undefined;
  const index = new Map<string, ZipEntry>();
  for (const e of centralEntries(deck.subarray(loc.offset, loc.offset + loc.size))) {
    if (!index.has(e.name)) index.set(e.name, e);
  }
  return index;
}

function entryData(deck: Uint8Array, e: ZipEntry): Uint8Array | undefined {
  const o = e.localOffset;
  if (o + 30 > deck.length || u32(deck, o) !== 0x04034b50) return undefined;
  const start = o + 30 + u16(deck, o + 26) + u16(deck, o + 28);
  if (start + e.compSize > deck.length) return undefined;
  return inflateEntry(e, deck.subarray(start, start + e.compSize));
}

type EntryRead = Uint8Array | "too-big" | undefined;

function readFromIndex(deck: Uint8Array, index: Map<string, ZipEntry> | undefined, entry: string, maxBytes: number): EntryRead {
  const e = index?.get(entry);
  if (!e) return undefined;
  if (e.size > maxBytes || e.compSize > compLimit(maxBytes)) return "too-big";
  return entryData(deck, e);
}

/**
 * One entry of a zip held in memory, or undefined if it is missing, unreadable, or its
 * declared size is over `maxBytes` (nothing is inflated then).
 */
export function readZipEntry(deck: Uint8Array, entry: string, maxBytes: number): Uint8Array | undefined {
  const got = readFromIndex(deck, zipIndex(deck), entry, maxBytes);
  return got instanceof Uint8Array ? got : undefined;
}

/** Same as readZipEntry, but says "too-big" when the declared size is over the limit. */
export function readZipEntryChecked(deck: Uint8Array, entry: string, maxBytes: number): EntryRead {
  return readFromIndex(deck, zipIndex(deck), entry, maxBytes);
}

async function readAt(fh: fs.promises.FileHandle, position: number, length: number): Promise<Uint8Array> {
  const buf = new Uint8Array(length);
  let done = 0;
  while (done < length) {
    const { bytesRead } = await fh.read(buf, done, length - done, position + done);
    if (bytesRead === 0) throw new Error("short read");
    done += bytesRead;
  }
  return buf;
}

/**
 * One entry of a zip on disk, reading only the central directory and that entry's bytes:
 * a few KB plus the entry, however large the deck is. "too-big" when its declared size
 * is over `maxBytes`.
 */
export async function readZipEntryFromFile(file: string, entry: string, maxBytes: number): Promise<EntryRead> {
  let fh: fs.promises.FileHandle | undefined;
  try {
    fh = await fs.promises.open(file, "r");
    const { size } = await fh.stat();
    const tailLen = Math.min(size, TAIL_BYTES);
    let loc = findCentralDirectory(await readAt(fh, size - tailLen, tailLen));
    if (loc && "zip64At" in loc) loc = loc.zip64At + 56 <= size ? readZip64End(await readAt(fh, loc.zip64At, 56)) : undefined;
    if (!loc || loc.size > MAX_CD_BYTES || loc.offset + loc.size > size) return undefined;
    let found: ZipEntry | undefined;
    for (const e of centralEntries(await readAt(fh, loc.offset, loc.size))) {
      if (e.name === entry) {
        found = e;
        break;
      }
    }
    if (!found) return undefined;
    if (found.size > maxBytes || found.compSize > compLimit(maxBytes)) return "too-big";
    if (found.localOffset + 30 > size) return undefined;
    const head = await readAt(fh, found.localOffset, 30);
    if (u32(head, 0) !== 0x04034b50) return undefined;
    const start = found.localOffset + 30 + u16(head, 26) + u16(head, 28);
    if (start + found.compSize > size) return undefined;
    return inflateEntry(found, await readAt(fh, start, found.compSize));
  } catch {
    return undefined;
  } finally {
    await fh?.close().catch(() => undefined);
  }
}

// ---------------------------------------------------------------------------
// GIF header walk: frame count, size and whether any frame can show through.
// ---------------------------------------------------------------------------

function skipSubBlocks(b: Uint8Array, p: number): number {
  while (p < b.length) {
    const len = b[p];
    if (len === 0) return p + 1;
    p += len + 1;
  }
  return -1;
}

/**
 * True if the first frame's LZW data contains `index` (the transparent colour), or the data
 * is damaged or short. Encoders often set a transparent index on frame 1 without using it.
 */
function frameUsesIndex(b: Uint8Array, start: number, minCodeSize: number, pixels: number, index: number): boolean {
  if (minCodeSize < 2 || minCodeSize > 8) return true;
  const clear = 1 << minCodeSize;
  const eoi = clear + 1;
  const prefix = new Int16Array(4096);
  const first = new Uint8Array(4096);
  const len = new Int32Array(4096);
  const has = new Uint8Array(4096);
  for (let i = 0; i < clear; i++) {
    prefix[i] = -1;
    first[i] = i;
    len[i] = 1;
    has[i] = i === index ? 1 : 0;
  }
  let codeSize = minCodeSize + 1;
  let next = eoi + 1;
  let prev = -1;
  let produced = 0;
  let p = start;
  let blockEnd = start;
  let bits = 0;
  let count = 0;
  while (produced < pixels) {
    while (count < codeSize) {
      if (p >= blockEnd) {
        if (p >= b.length || b[p] === 0) return true; // data ended before the frame was complete
        blockEnd = p + 1 + b[p];
        p++;
      }
      if (p >= b.length) return true;
      bits |= b[p++] << count;
      count += 8;
    }
    const code = bits & ((1 << codeSize) - 1);
    bits >>>= codeSize;
    count -= codeSize;
    if (code === clear) {
      codeSize = minCodeSize + 1;
      next = eoi + 1;
      prev = -1;
      continue;
    }
    if (code === eoi) break;
    if (prev < 0) {
      if (code >= clear) return true;
    } else {
      if (code > next) return true;
      if (next < 4096) {
        // New entry: the previous string plus the first pixel of this one (or of itself: KwKwK).
        const f = code === next ? first[prev] : first[code];
        prefix[next] = prev;
        first[next] = first[prev];
        len[next] = len[prev] + 1;
        has[next] = has[prev] || f === index ? 1 : 0;
        next++;
        if (next === 1 << codeSize && codeSize < 12) codeSize++;
      } else if (code === next) {
        return true;
      }
    }
    if (has[code]) return true;
    produced += len[code];
    prev = code;
  }
  return produced < pixels;
}

/**
 * Frame count, logical size, and `transparent`: true when some frame of the GIF as a browser
 * draws it can have see-through pixels, which would let the slide image (frame 1, baked in
 * by PowerPoint) show through the overlay. That is: frame 1 doesn't cover the whole canvas
 * or uses its transparent colour, or a frame is cleared to the background (disposal 2) and
 * the next frame doesn't cover the canvas opaquely. Delta frames over an opaque picture
 * (the usual optimisation) keep the picture opaque and don't count.
 */
export function gifInfo(bytes: Uint8Array): { frames: number; width: number; height: number; transparent: boolean } | undefined {
  const b = bytes;
  if (b.length < 13 || b[0] !== 0x47 || b[1] !== 0x49 || b[2] !== 0x46 || b[3] !== 0x38 || (b[4] !== 0x37 && b[4] !== 0x39) || b[5] !== 0x61) {
    return undefined;
  }
  const width = u16(b, 6);
  const height = u16(b, 8);
  let p = 13;
  if (b[10] & 0x80) p += 3 * (1 << ((b[10] & 7) + 1));
  let frames = 0;
  let transparent = false;
  let gce: { disposal: number; transp: boolean; index: number } | undefined;
  let cleared = false; // the previous frame's disposal clears its area to transparent
  while (p < b.length) {
    const block = b[p];
    if (block === 0x3b) break;
    if (block === 0x21) {
      if (p + 2 > b.length) break;
      const label = b[p + 1];
      if (label === 0xf9 && p + 7 <= b.length && b[p + 2] >= 4) {
        const f = b[p + 3];
        gce = { disposal: (f >> 2) & 7, transp: (f & 1) === 1, index: b[p + 6] };
      }
      p = skipSubBlocks(b, p + 2);
      if (p < 0) break;
      continue;
    }
    if (block !== 0x2c || p + 10 > b.length) break;
    const x = u16(b, p + 1);
    const y = u16(b, p + 3);
    const w = u16(b, p + 5);
    const h = u16(b, p + 7);
    const flags = b[p + 9];
    p += 10;
    if (flags & 0x80) p += 3 * (1 << ((flags & 7) + 1));
    if (p >= b.length) break;
    const minCode = b[p];
    const dataStart = p + 1;
    const end = skipSubBlocks(b, dataStart);
    if (end < 0) break;
    frames++;
    const covers = x === 0 && y === 0 && w >= width && h >= height;
    if (frames === 1) {
      if (!covers || (gce?.transp && frameUsesIndex(b, dataStart, minCode, w * h, gce.index))) transparent = true;
    } else if (cleared && (!covers || gce?.transp)) {
      transparent = true;
    }
    cleared = gce?.disposal === 2;
    gce = undefined;
    p = end;
  }
  if (frames === 0) return undefined;
  return { frames, width, height, transparent };
}

// ---------------------------------------------------------------------------
// Scan: every video, audio clip and GIF picture of each slide, positioned on the slide.
// ---------------------------------------------------------------------------

interface Rel {
  type: string;
  target: string;
  external: boolean;
}

interface Box {
  /** Centre and size, in EMU of the parent space. */
  cx: number;
  cy: number;
  w: number;
  h: number;
  rot: number;
  flipH: boolean;
  flipV: boolean;
}

interface Xfrm {
  x?: number;
  y?: number;
  w?: number;
  h?: number;
  chX?: number;
  chY?: number;
  chW?: number;
  chH?: number;
  rot: number;
  flipH: boolean;
  flipV: boolean;
}

interface Placeholder {
  type: string;
  idx?: string;
}

interface Leaf {
  depth: number;
  name: string;
  xfrm?: Xfrm;
  hidden: boolean;
  ph?: Placeholder;
  /** Group transforms, innermost first. */
  groups: Xfrm[];
  embed?: string;
  media?: { kind: "video" | "audio"; link?: string; embed?: string };
  cropped: boolean;
  styled: boolean;
  lineNoFill: boolean;
  styleRefs: boolean;
}

interface ScannedShape {
  box?: Box;
  ph?: Placeholder;
  item?: Omit<SlideMediaItem, "x" | "y" | "w" | "h" | "rot" | "flipH" | "flipV" | "occluded">;
}

const LEAVES = new Set(["sp", "pic", "graphicFrame", "cxnSp", "contentPart"]);
const num = (v: string | undefined): number | undefined => {
  if (v === undefined) return undefined;
  const n = Number(v);
  return Number.isFinite(n) ? n : undefined;
};
const isTrue = (v: string | undefined): boolean => v === "1" || v === "true";
/** Attribute by local name: "r:embed" for "embed". */
function attr(attrs: Record<string, string>, local: string): string | undefined {
  for (const [k, v] of Object.entries(attrs)) {
    if (k === local || k.endsWith(`:${local}`)) return v;
  }
  return undefined;
}

function newXfrm(a: Record<string, string>): Xfrm {
  return { rot: (num(a.rot) ?? 0) / 60000, flipH: isTrue(a.flipH), flipV: isTrue(a.flipV) };
}

/** A shape's own box in its parent space, or undefined without off/ext. */
function boxOf(x: Xfrm | undefined): Box | undefined {
  if (!x || x.x === undefined || x.y === undefined || x.w === undefined || x.h === undefined) return undefined;
  return { cx: x.x + x.w / 2, cy: x.y + x.h / 2, w: x.w, h: x.h, rot: x.rot, flipH: x.flipH, flipV: x.flipV };
}

/**
 * Map a box from a group's child space to the group's parent space. The child rectangle is
 * scaled by ext/chExt and moved by off - chOff; then the group's flips mirror the box's
 * centre about the group centre (and reverse the child's rotation), and the group's rotation
 * turns that centre about the group centre and adds to the child's rotation.
 */
function applyGroup(b: Box, g: Xfrm): Box {
  const gx = g.x ?? 0;
  const gy = g.y ?? 0;
  const gw = g.w ?? 0;
  const gh = g.h ?? 0;
  const sx = g.chW ? gw / g.chW : 1;
  const sy = g.chH ? gh / g.chH : 1;
  let cx = gx + (b.cx - (g.chX ?? gx)) * sx;
  let cy = gy + (b.cy - (g.chY ?? gy)) * sy;
  const gcx = gx + gw / 2;
  const gcy = gy + gh / 2;
  let vx = cx - gcx;
  let vy = cy - gcy;
  if (g.flipH) vx = -vx;
  if (g.flipV) vy = -vy;
  const t = (g.rot * Math.PI) / 180;
  const cos = Math.cos(t);
  const sin = Math.sin(t);
  cx = gcx + vx * cos - vy * sin;
  cy = gcy + vx * sin + vy * cos;
  const mirrored = g.flipH !== g.flipV;
  // PowerPoint scales a child turned 45-135 or 225-315 degrees with the axes swapped:
  // its long side then lies along the other axis of the group.
  const r = ((b.rot % 360) + 360) % 360;
  const swap = (r >= 45 && r < 135) || (r >= 225 && r < 315);
  return {
    cx,
    cy,
    w: b.w * (swap ? sy : sx),
    h: b.h * (swap ? sx : sy),
    rot: g.rot + (mirrored ? -b.rot : b.rot),
    flipH: b.flipH !== g.flipH,
    flipV: b.flipV !== g.flipV,
  };
}

/** Axis-aligned bounds of a (rotated) box. */
function bounds(b: Box): { l: number; t: number; r: number; btm: number } {
  const t = (b.rot * Math.PI) / 180;
  const c = Math.abs(Math.cos(t));
  const s = Math.abs(Math.sin(t));
  const hx = (c * b.w + s * b.h) / 2;
  const hy = (s * b.w + c * b.h) / 2;
  return { l: b.cx - hx, t: b.cy - hy, r: b.cx + hx, btm: b.cy + hy };
}

/** Half a point: lines have a zero-size box but still cover pixels. */
const LINE_PAD = 6350;

type Bounds = ReturnType<typeof bounds>;

function overlaps(p: Bounds, q: Bounds): boolean {
  return p.l < q.r + LINE_PAD && q.l - LINE_PAD < p.r && p.t < q.btm + LINE_PAD && q.t - LINE_PAD < p.btm;
}

/** Give the extension host its thread back (between slides of a scan). */
const yieldToHost = (): Promise<void> => new Promise((resolve) => setImmediate(resolve));

function readRelsMap(xml: string | undefined, baseDir: string): Map<string, Rel> {
  const map = new Map<string, Rel>();
  if (xml === undefined) return map;
  for (const r of elementsNamed(xml, "Relationship")) {
    if (!r.Id) continue;
    const external = (r.TargetMode ?? "").toLowerCase() === "external";
    map.set(r.Id, { type: r.Type ?? "", target: external ? (r.Target ?? "") : resolvePart(baseDir, r.Target ?? ""), external });
  }
  return map;
}

const isGifRel = (r: Rel | undefined): boolean => !!r && !r.external && /\/image$/.test(r.type) && /\.gif$/i.test(r.target);
const isMediaRel = (r: Rel): boolean => /\/(video|audio|media)$/.test(r.type);

/** Parse one slide's shape tree. `truncated` when the token budget ran out first. */
function scanSlideXml(xml: string, maxTokens: number): { shapes: ScannedShape[]; tokens: number; truncated: boolean; leaves: Leaf[] } {
  const shapes: ScannedShape[] = [];
  const leaves: Leaf[] = [];
  const stack: string[] = [];
  let treeDepth = -1;
  let treeDone = false;
  const containers = new Set<number>();
  const groups: { depth: number; xfrm: Xfrm }[] = [];
  const alternates = new Map<number, boolean>(); // AlternateContent depth -> a Choice was taken
  let skipDepth = -1;
  let leaf: Leaf | undefined;
  let xfrm: { target: Xfrm; depth: number } | undefined;
  let blipDepth = -1;

  const result = scanXml(
    xml,
    {
      open(name, raw) {
        const depth = stack.length;
        stack.push(name);
        if (skipDepth >= 0 || treeDone) return;
        if (treeDepth < 0) {
          if (name === "spTree") {
            treeDepth = depth;
            containers.add(depth);
          }
          return;
        }
        const parent = stack[depth - 1];
        if (!leaf) {
          if (alternates.has(depth - 1)) {
            // Markup compatibility: the first Choice is read, every Fallback is skipped.
            if (name === "Choice" && !alternates.get(depth - 1)) {
              alternates.set(depth - 1, true);
              containers.add(depth);
            } else {
              skipDepth = depth;
            }
            return;
          }
          if (!containers.has(depth - 1)) {
            // Group properties: grpSp > grpSpPr > xfrm > off/ext/chOff/chExt.
            const g = groups[groups.length - 1];
            if (g && name === "xfrm" && parent === "grpSpPr" && depth === g.depth + 2) {
              Object.assign(g.xfrm, newXfrm(parseAttrs(raw)));
              xfrm = { target: g.xfrm, depth };
            } else if (xfrm && depth === xfrm.depth + 1) {
              readXfrmChild(xfrm.target, name, raw);
            }
            return;
          }
          if (name === "grpSp") {
            groups.push({ depth, xfrm: { rot: 0, flipH: false, flipV: false } });
            containers.add(depth);
          } else if (name === "AlternateContent") {
            alternates.set(depth, false);
          } else if (LEAVES.has(name)) {
            leaf = {
              depth,
              name,
              hidden: false,
              groups: groups.map((g) => g.xfrm).reverse(),
              cropped: false,
              styled: false,
              lineNoFill: false,
              styleRefs: false,
            };
          }
          return;
        }
        // Inside a shape.
        if (name === "Fallback") {
          skipDepth = depth;
          return;
        }
        const rel = depth - leaf.depth;
        const grand = stack[depth - 2];
        const a = (): Record<string, string> => parseAttrs(raw);
        if (xfrm && depth === xfrm.depth + 1 && parent === "xfrm") {
          readXfrmChild(xfrm.target, name, raw);
          return;
        }
        switch (name) {
          case "cNvPr":
            if (rel === 2 && isTrue(a().hidden)) leaf.hidden = true;
            break;
          case "ph":
            if (!leaf.ph) {
              const p = a();
              leaf.ph = { type: p.type ?? "obj", idx: p.idx };
            }
            break;
          case "videoFile":
          case "quickTimeFile":
            leaf.media = { ...leaf.media, kind: "video", link: attr(a(), "link") };
            break;
          case "audioFile":
          case "wavAudioFile":
            leaf.media = { ...leaf.media, kind: "audio", link: attr(a(), "link") ?? attr(a(), "embed") };
            break;
          case "media": {
            // p14:media, the embedded copy of the clip (newer PowerPoint).
            const p = a();
            leaf.media = { kind: leaf.media?.kind ?? "video", link: leaf.media?.link, embed: attr(p, "embed") ?? attr(p, "link") };
            break;
          }
          case "xfrm":
            if ((rel === 2 && parent === "spPr") || (rel === 1 && leaf.name === "graphicFrame")) {
              leaf.xfrm = newXfrm(a());
              xfrm = { target: leaf.xfrm, depth };
            }
            break;
          case "blip":
            if (parent === "blipFill" && rel === 2) {
              leaf.embed = attr(a(), "embed");
              blipDepth = depth;
            }
            break;
          case "srcRect":
            if (parent === "blipFill" && ["l", "t", "r", "b"].some((k) => (num(a()[k]) ?? 0) !== 0)) leaf.cropped = true;
            break;
          case "fillRect":
            if (parent === "stretch" && ["l", "t", "r", "b"].some((k) => (num(a()[k]) ?? 0) !== 0)) leaf.cropped = true;
            break;
          case "tile":
            if (parent === "blipFill") leaf.cropped = true;
            break;
          case "prstGeom":
            if (parent === "spPr" && (a().prst ?? "rect") !== "rect") leaf.styled = true;
            break;
          case "custGeom":
          case "effectDag":
          case "scene3d":
          case "sp3d":
            if (parent === "spPr") leaf.styled = true;
            break;
          case "solidFill":
          case "gradFill":
          case "pattFill":
            if (parent === "ln" && grand === "spPr") leaf.styled = true;
            break;
          case "noFill":
            if (parent === "ln" && grand === "spPr") leaf.lineNoFill = true;
            break;
          case "lnRef":
          case "effectRef":
            if (parent === "style" && rel === 2 && (num(a().idx) ?? 0) !== 0) leaf.styleRefs = true;
            break;
          case "imgProps":
          case "imgLayer":
          case "imgEffect":
            // Artistic effects (a14) live in the blip's extension list.
            if (blipDepth >= 0) leaf.styled = true;
            break;
          default:
            break;
        }
        // Any effect in the effect list; any colour or alpha change on the picture.
        if (parent === "effectLst" && grand === "spPr") leaf.styled = true;
        if (blipDepth >= 0 && depth === blipDepth + 1 && name !== "extLst") leaf.styled = true;
      },
      close() {
        const depth = stack.length - 1;
        if (depth < 0) return;
        stack.pop();
        if (skipDepth >= 0) {
          if (depth === skipDepth) skipDepth = -1;
          return;
        }
        if (xfrm && depth === xfrm.depth) xfrm = undefined;
        if (depth === blipDepth) blipDepth = -1;
        if (leaf && depth === leaf.depth) {
          finishLeaf(leaf);
          leaf = undefined;
          return;
        }
        if (groups.length && groups[groups.length - 1].depth === depth) groups.pop();
        containers.delete(depth);
        alternates.delete(depth);
        if (depth === treeDepth) {
          treeDepth = -1;
          treeDone = true;
        }
      },
      text() {},
    },
    maxTokens,
  );

  function finishLeaf(l: Leaf): void {
    if (l.hidden) return;
    let box = boxOf(l.xfrm);
    if (box) for (const g of l.groups) box = applyGroup(box, g);
    const shape: ScannedShape = { box, ph: box ? undefined : l.ph };
    if (l.name === "pic") {
      const styled = l.styled || (l.styleRefs && !l.lineNoFill);
      if (l.media) shape.item = { kind: l.media.kind, entry: l.media.embed ?? l.media.link ?? "", cropped: false, styled: false };
      else if (l.embed) shape.item = { kind: "gif", entry: l.embed, cropped: l.cropped, styled };
    }
    shapes.push(shape);
    leaves.push(l);
  }

  return { shapes, tokens: result.tokens, truncated: !result.complete, leaves };
}

function readXfrmChild(x: Xfrm, name: string, raw: string): void {
  const a = parseAttrs(raw);
  switch (name) {
    case "off":
      x.x = num(a.x);
      x.y = num(a.y);
      break;
    case "ext":
      x.w = num(a.cx);
      x.h = num(a.cy);
      break;
    case "chOff":
      x.chX = num(a.x);
      x.chY = num(a.y);
      break;
    case "chExt":
      x.chW = num(a.cx);
      x.chH = num(a.cy);
      break;
  }
}

/** Placeholder boxes of a layout or master, by idx and by type. */
function placeholderBoxes(xml: string | undefined, maxTokens: number): { byIdx: Map<string, Box>; byType: Map<string, Box>; tokens: number } {
  const byIdx = new Map<string, Box>();
  const byType = new Map<string, Box>();
  if (xml === undefined) return { byIdx, byType, tokens: 0 };
  const scanned = scanSlideXml(xml, maxTokens);
  for (const l of scanned.leaves) {
    const box = boxOf(l.xfrm);
    if (!box || !l.ph) continue;
    if (l.ph.idx !== undefined && !byIdx.has(l.ph.idx)) byIdx.set(l.ph.idx, box);
    if (!byType.has(l.ph.type)) byType.set(l.ph.type, box);
  }
  return { byIdx, byType, tokens: scanned.tokens };
}

/** The master's placeholder type that a slide placeholder inherits from. */
const masterType = (t: string): string => (t === "ctrTitle" ? "title" : t === "subTitle" || t === "obj" ? "body" : t);

/**
 * Every video, audio clip and GIF picture of each slide, in slide order (sldIdLst), with its
 * position as fractions of the slide. Reads only XML parts: media are never inflated.
 * Slides without a media relationship are not even parsed. A damaged or hostile deck gives
 * fewer items, never an exception. At most MAX_MEDIA_PER_SLIDE items per slide; yields to
 * the host between slides.
 */
export async function scanSlideMedia(deck: Uint8Array): Promise<SlideMediaItem[][]> {
  let index: Map<string, ZipEntry> | undefined;
  try {
    index = zipIndex(deck);
  } catch {
    return [];
  }
  if (!index) return [];
  const zip = index;
  let bytesLeft = MAX_TOTAL_BYTES;
  let tokensLeft = SCAN_TOKEN_BUDGET;
  const text = (name: string): string | undefined => {
    const e = zip.get(name);
    if (!e || e.size > MAX_PART_BYTES || e.size > bytesLeft) return undefined;
    bytesLeft -= e.size;
    const data = entryData(deck, e);
    return data ? utf8.decode(data) : undefined;
  };
  const relsOf = (part: string): Map<string, Rel> => {
    const dir = part.slice(0, part.lastIndexOf("/") + 1);
    return readRelsMap(text(`${dir}_rels/${part.slice(dir.length)}.rels`), dir);
  };
  const tokenLimit = (): number => Math.max(0, Math.min(MAX_XML_TOKENS, tokensLeft));
  // Layouts and masters are shared by many slides: each is read at most once per scan.
  const placeholderCache = new Map<string, ReturnType<typeof placeholderBoxes>>();
  const placeholdersOf = (part: string): ReturnType<typeof placeholderBoxes> => {
    let boxes = placeholderCache.get(part);
    if (!boxes) {
      boxes = placeholderBoxes(text(part), tokenLimit());
      tokensLeft -= boxes.tokens;
      placeholderCache.set(part, boxes);
    }
    return boxes;
  };
  const masters = new Map<string, string | undefined>();
  const masterOf = (layout: string): string | undefined => {
    if (!masters.has(layout)) {
      const rel = [...relsOf(layout).values()].find((r) => /\/slideMaster$/.test(r.type) && !r.external);
      masters.set(layout, rel?.target);
    }
    return masters.get(layout);
  };

  try {
    const pres = text("ppt/presentation.xml");
    if (pres === undefined) return [];
    const size = elementsNamed(pres, "sldSz")[0];
    const slideW = num(size?.cx) || 9144000;
    const slideH = num(size?.cy) || 6858000;
    const presRels = relsOf("ppt/presentation.xml");
    const out: SlideMediaItem[][] = [];
    let first = true;
    for (const sldId of elementsNamed(pres, "sldId")) {
      if (!first) await yieldToHost();
      first = false;
      const items: SlideMediaItem[] = [];
      out.push(items);
      // The relationship id is the attribute ending in ":id" (r:id); the bare "id" is the slide number.
      const rid = Object.entries(sldId).find(([k]) => k.endsWith(":id"))?.[1];
      const rel = rid ? presRels.get(rid) : undefined;
      if (!rel || rel.external || tokenLimit() === 0) continue;
      const slideRels = relsOf(rel.target);
      // Cheap first: only slides that link a GIF picture or a clip are parsed.
      if (![...slideRels.values()].some((r) => isGifRel(r) || isMediaRel(r))) continue;
      const xml = text(rel.target);
      if (xml === undefined) continue;
      const scanned = scanSlideXml(xml, tokenLimit());
      tokensLeft -= scanned.tokens;
      const shapes = scanned.shapes;

      // Placeholders without their own position take it from the layout, then the master.
      if (shapes.some((s) => !s.box && s.ph)) {
        const layoutRel = [...slideRels.values()].find((r) => /\/slideLayout$/.test(r.type) && !r.external);
        const layout = layoutRel ? placeholdersOf(layoutRel.target) : undefined;
        const masterPart = layoutRel ? masterOf(layoutRel.target) : undefined;
        const master = masterPart ? placeholdersOf(masterPart) : undefined;
        for (const s of shapes) {
          if (s.box || !s.ph) continue;
          const { idx, type } = s.ph;
          s.box =
            (idx !== undefined ? layout?.byIdx.get(idx) : undefined) ??
            layout?.byType.get(type) ??
            master?.byType.get(masterType(type));
        }
      }

      // Bounds of every shape, computed once; undefined where the position isn't known.
      let boundsOf: (Bounds | undefined)[] | undefined;
      for (let k = 0; k < shapes.length && items.length < MAX_MEDIA_PER_SLIDE; k++) {
        const s = shapes[k];
        if (!s.item || !s.box) continue;
        const r = slideRels.get(s.item.entry);
        let entry = "";
        if (s.item.kind === "gif") {
          if (!isGifRel(r)) continue;
          entry = r!.target;
        } else if (r && !r.external) {
          entry = r.target;
        }
        // Anything later in z-order that overlaps, or whose position isn't known, may cover it.
        let occluded = scanned.truncated;
        if (!occluded) {
          boundsOf ??= shapes.map((o) => (o.box ? bounds(o.box) : undefined));
          const mine = boundsOf[k]!;
          for (let j = k + 1; j < shapes.length; j++) {
            const o = boundsOf[j];
            if (!o || overlaps(mine, o)) {
              occluded = true;
              break;
            }
          }
        }
        const b = s.box;
        const rot = ((b.rot % 360) + 360) % 360;
        items.push({
          kind: s.item.kind,
          entry,
          x: (b.cx - b.w / 2) / slideW,
          y: (b.cy - b.h / 2) / slideH,
          w: b.w / slideW,
          h: b.h / slideH,
          rot: Math.round(rot * 1000) / 1000,
          flipH: b.flipH,
          flipV: b.flipV,
          cropped: s.item.cropped,
          styled: s.item.styled,
          occluded,
        });
      }
    }
    return out;
  } catch {
    return [];
  }
}

/** Per slide, the kinds of media on it ("gif", "video", "audio"): enough for thumbnail chips. */
export function mediaKinds(media: SlideMediaItem[][]): string[][] {
  return media.map((items) => [...new Set(items.map((i) => i.kind))]);
}

/** A scan result read back from a manifest: anything malformed counts as no media. */
export function asSlideMedia(value: unknown): SlideMediaItem[][] | undefined {
  if (!Array.isArray(value)) return undefined;
  const ok = (i: any): boolean =>
    !!i &&
    (i.kind === "gif" || i.kind === "video" || i.kind === "audio") &&
    typeof i.entry === "string" &&
    ["x", "y", "w", "h", "rot"].every((k) => typeof i[k] === "number" && Number.isFinite(i[k]));
  return value.every((s) => Array.isArray(s) && s.every(ok)) ? (value as SlideMediaItem[][]) : undefined;
}

/**
 * What the webview gets for one slide. A GIF plays in place only if it is animated, opaque,
 * not cropped, styled or covered, within the size limits, and among the first
 * GIF_MAX_PER_SLIDE that qualify; otherwise it gets a badge and stays the still image from
 * PowerPoint. A one-frame GIF needs nothing: the slide image already shows it. Video and
 * audio are badges and are never read. Returns undefined as soon as `current()` is false
 * (the user moved on), so no more GIFs are read for a slide nobody looks at.
 */
export async function resolveSlideMedia(
  items: SlideMediaItem[],
  read: (entry: string, maxBytes: number) => Promise<EntryRead>,
  current: () => boolean = () => true,
): Promise<SlideMediaOut[] | undefined> {
  const out: SlideMediaOut[] = [];
  let playing = 0;
  for (const it of items) {
    if (it.kind !== "gif") {
      out.push({ ...it, badge: it.kind });
      continue;
    }
    if (it.cropped || it.styled || it.occluded) {
      out.push({ ...it, badge: "gif-static" });
      continue;
    }
    if (playing >= GIF_MAX_PER_SLIDE) {
      out.push({ ...it, badge: "gif-too-big" });
      continue;
    }
    const bytes = await read(it.entry, GIF_MAX_BYTES);
    if (!current()) return undefined;
    if (bytes === "too-big") {
      out.push({ ...it, badge: "gif-too-big" });
      continue;
    }
    const info = bytes ? gifInfo(bytes) : undefined;
    if (!bytes || !info || info.frames < 2) continue;
    if (info.width > GIF_MAX_SIDE || info.height > GIF_MAX_SIDE) out.push({ ...it, badge: "gif-too-big" });
    else if (info.transparent) out.push({ ...it, badge: "gif-static" });
    else {
      out.push({ ...it, gif: bytes });
      playing++;
    }
  }
  return out;
}
