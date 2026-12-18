// Moving media on slides (plan Task 4): the scan that places every GIF, video and audio clip
// on its slide, the GIF header walk, single-entry zip reads, which GIFs may play in place,
// the host's wantMedia/slideMedia exchange, and the pptx webview CSP.
const { test, before, after } = require("node:test");
const assert = require("node:assert/strict");
const fs = require("fs");
const os = require("os");
const path = require("path");
const Module = require("module");
const { zipSync, strToU8 } = require("fflate");
const { loadTs } = require("./helpers/bundle");

const repo = path.join(__dirname, "..");
const tmpRoot = fs.mkdtempSync(path.join(os.tmpdir(), "sve-media-test-"));
after(() => fs.rmSync(tmpRoot, { recursive: true, force: true }));

const media = loadTs("src/preview/slideMedia.ts");

// ---------------------------------------------------------------------------
// A small GIF encoder: 4-colour palette, LZW codes kept at 3 bits by clearing every 2 pixels.
// ---------------------------------------------------------------------------

function lzw(pixels) {
  const codes = [];
  for (let i = 0; i < pixels.length; i += 2) codes.push(4, ...pixels.slice(i, i + 2));
  codes.push(5);
  const out = [];
  let bits = 0;
  let n = 0;
  for (const c of codes) {
    bits |= c << n;
    n += 3;
    while (n >= 8) {
      out.push(bits & 255);
      bits >>>= 8;
      n -= 8;
    }
  }
  if (n) out.push(bits & 255);
  const blocks = [];
  for (let i = 0; i < out.length; i += 255) blocks.push(Math.min(255, out.length - i), ...out.slice(i, i + 255));
  return [2, ...blocks, 0];
}

/** frames: [{ x, y, w, h, pixels, transparent?: index, disposal? }] */
function gif(width, height, frames) {
  const le = (v) => [v & 255, v >> 8];
  const bytes = [...Buffer.from("GIF89a"), ...le(width), ...le(height), 0x81, 0, 0];
  bytes.push(0, 0, 0, 255, 0, 0, 0, 255, 0, 0, 0, 255); // black, red, green, blue
  if (frames.length > 1) bytes.push(0x21, 0xff, 11, ...Buffer.from("NETSCAPE2.0"), 3, 1, 0, 0, 0);
  for (const f of frames) {
    const t = f.transparent;
    const packed = ((f.disposal ?? 1) << 2) | (t === undefined ? 0 : 1);
    bytes.push(0x21, 0xf9, 4, packed, 10, 0, t ?? 0, 0);
    bytes.push(0x2c, ...le(f.x ?? 0), ...le(f.y ?? 0), ...le(f.w ?? width), ...le(f.h ?? height), 0);
    bytes.push(...lzw(f.pixels ?? new Array((f.w ?? width) * (f.h ?? height)).fill(f.colour ?? 1)));
  }
  bytes.push(0x3b);
  return new Uint8Array(bytes);
}

const opaque3 = () => gif(4, 4, [{ colour: 1 }, { colour: 2 }, { colour: 3 }]);

// ---------------------------------------------------------------------------
// Generated decks.
// ---------------------------------------------------------------------------

const NS = 'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"';
const REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const SLIDE_W = 12192000;
const SLIDE_H = 6858000;

const xfrm = ({ x, y, w, h, rot, flipH, flipV }, tag = "a:xfrm", child) =>
  `<${tag}${rot ? ` rot="${rot * 60000}"` : ""}${flipH ? ' flipH="1"' : ""}${flipV ? ' flipV="1"' : ""}><a:off x="${x}" y="${y}"/><a:ext cx="${w}" cy="${h}"/>${child ?? ""}</${tag}>`;

let picId = 10;
function pic(rid, box, { blipExtra = "", fill = '<a:stretch><a:fillRect/></a:stretch>', spExtra = "", geom = "rect", nv = "", hidden = false } = {}) {
  return `<p:pic><p:nvPicPr><p:cNvPr id="${picId++}" name="Picture"${hidden ? ' hidden="1"' : ""}/><p:cNvPicPr/><p:nvPr>${nv}</p:nvPr></p:nvPicPr><p:blipFill><a:blip r:embed="${rid}">${blipExtra}</a:blip>${fill}</p:blipFill><p:spPr>${box ? xfrm(box) : ""}<a:prstGeom prst="${geom}"><a:avLst/></a:prstGeom>${spExtra}</p:spPr></p:pic>`;
}
const sp = (box, ph) =>
  `<p:sp><p:nvSpPr><p:cNvPr id="${picId++}" name="Shape"/><p:cNvSpPr/><p:nvPr>${ph ? `<p:ph ${ph}/>` : ""}</p:nvPr></p:nvSpPr><p:spPr>${box ? xfrm(box) : ""}</p:spPr><p:txBody><a:bodyPr/><a:p><a:r><a:t>x</a:t></a:r></a:p></p:txBody></p:sp>`;
const group = (g, inner) =>
  `<p:grpSp><p:nvGrpSpPr><p:cNvPr id="${picId++}" name="Group"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr>${xfrm(
    g,
    "a:xfrm",
    `<a:chOff x="${g.chX}" y="${g.chY}"/><a:chExt cx="${g.chW}" cy="${g.chH}"/>`,
  )}</p:grpSpPr>${inner}</p:grpSp>`;

const relsXml = (rels) =>
  `<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${rels
    .map((r) => `<Relationship Id="${r.id}" Type="${r.type}" Target="${r.target}"${r.external ? ' TargetMode="External"' : ""}/>`)
    .join("")}</Relationships>`;

const gifRel = (id, n) => ({ id, type: `${REL}/image`, target: `../media/image${n}.gif` });

/** slides: [{ tree, rels, layout? }] */
function deck(slides, files = {}) {
  const out = {
    "ppt/presentation.xml": strToU8(
      `<p:presentation ${NS}><p:sldIdLst>${slides.map((_, i) => `<p:sldId id="${256 + i}" r:id="rIdS${i + 1}"/>`).join("")}</p:sldIdLst><p:sldSz cx="${SLIDE_W}" cy="${SLIDE_H}"/></p:presentation>`,
    ),
    "ppt/_rels/presentation.xml.rels": strToU8(
      relsXml(slides.map((_, i) => ({ id: `rIdS${i + 1}`, type: `${REL}/slide`, target: `slides/slide${i + 1}.xml` }))),
    ),
  };
  slides.forEach((s, i) => {
    out[`ppt/slides/slide${i + 1}.xml`] = strToU8(
      `<p:sld ${NS}><p:cSld><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/>${s.tree}</p:spTree></p:cSld></p:sld>`,
    );
    out[`ppt/slides/_rels/slide${i + 1}.xml.rels`] = strToU8(relsXml(s.rels ?? []));
  });
  for (const [k, v] of Object.entries(files)) out[k] = typeof v === "string" ? strToU8(v) : v;
  const bytes = zipSync(out);
  // Every deck built here also has a zip layout the PowerPoint check accepts (fix round 1, item 1).
  assert.equal(require(path.join(__dirname, "..", "dist", "powerpoint.js")).zipLayoutProblem(bytes), undefined);
  return bytes;
}

const frac = (v, total) => v / total;
const close = (a, b, msg) => assert.ok(Math.abs(a - b) < 1e-9, `${msg}: ${a} vs ${b}`);

// ---------------------------------------------------------------------------
// Scan.
// ---------------------------------------------------------------------------

test("a GIF in a group with chOff/chExt at scale 2 lands on the hand-computed fractions", async () => {
  // Group: off (1e6, 5e5), ext (4e6, 2e6), child space chOff (0,0) chExt (2e6, 1e6): scale 2.
  // Picture in child space: off (5e5, 2.5e5) ext (1e6, 5e5) -> slide: off (2e6, 1e6) ext (2e6, 1e6).
  const tree = group({ x: 1e6, y: 5e5, w: 4e6, h: 2e6, chX: 0, chY: 0, chW: 2e6, chH: 1e6 }, pic("rIdG", { x: 5e5, y: 2.5e5, w: 1e6, h: 5e5 }));
  const [[item]] = await media.scanSlideMedia(deck([{ tree, rels: [gifRel("rIdG", 1)] }], { "ppt/media/image1.gif": opaque3() }));
  assert.equal(item.kind, "gif");
  assert.equal(item.entry, "ppt/media/image1.gif");
  close(item.x, frac(2e6, SLIDE_W), "x");
  close(item.y, frac(1e6, SLIDE_H), "y");
  close(item.w, frac(2e6, SLIDE_W), "w");
  close(item.h, frac(1e6, SLIDE_H), "h");
  assert.deepEqual([item.rot, item.flipH, item.flipV, item.cropped, item.styled, item.occluded], [0, false, false, false, false, false]);
});

test("group rotation turns the child's centre about the group centre; flips mirror it and reverse the child's rotation", async () => {
  const g = { x: 0, y: 0, w: 4e6, h: 4e6, chX: 0, chY: 0, chW: 4e6, chH: 4e6 };
  const child = { x: 5e5, y: 1.5e6, w: 1e6, h: 1e6 }; // centre (1e6, 2e6); group centre (2e6, 2e6)
  const rotated = group({ ...g, rot: 90 }, pic("rIdG", child));
  const flipped = group({ ...g, flipH: true }, pic("rIdG", { ...child, rot: 30 }));
  const both = group({ ...g, flipV: true }, pic("rIdG", { ...child, flipH: true }));
  const scan = await media.scanSlideMedia(
    deck(
      [rotated, flipped, both].map((tree) => ({ tree, rels: [gifRel("rIdG", 1)] })),
      { "ppt/media/image1.gif": opaque3() },
    ),
  );
  // 90 degrees clockwise: (-1e6, 0) from the centre becomes (0, -1e6): centre (2e6, 1e6).
  const r = scan[0][0];
  close(r.x, frac(1.5e6, SLIDE_W), "rotated x");
  close(r.y, frac(0.5e6, SLIDE_H), "rotated y");
  assert.equal(r.rot, 90);
  // Mirrored left-right: centre (3e6, 2e6), rotation 30 becomes -30 (330), flipH on.
  const f = scan[1][0];
  close(f.x, frac(2.5e6, SLIDE_W), "flipped x");
  close(f.y, frac(1.5e6, SLIDE_H), "flipped y");
  assert.deepEqual([f.rot, f.flipH, f.flipV], [330, true, false]);
  // A child flip combines with the group's: flipH from the child, flipV from the group.
  const b = scan[2][0];
  assert.deepEqual([b.flipH, b.flipV], [true, true]);
  close(b.y, frac(1.5e6, SLIDE_H), "flipV keeps a centred y");
});

test("nested groups compose, innermost first", async () => {
  const inner = group({ x: 0, y: 0, w: 2e6, h: 2e6, chX: 0, chY: 0, chW: 1e6, chH: 1e6 }, pic("rIdG", { x: 0, y: 0, w: 5e5, h: 5e5 }));
  const outer = group({ x: 1e6, y: 1e6, w: 2e6, h: 2e6, chX: 0, chY: 0, chW: 2e6, chH: 2e6 }, inner);
  const [[item]] = await media.scanSlideMedia(deck([{ tree: outer, rels: [gifRel("rIdG", 1)] }], { "ppt/media/image1.gif": opaque3() }));
  close(item.x, frac(1e6, SLIDE_W), "x");
  close(item.w, frac(1e6, SLIDE_W), "w (scaled by the inner group only)");
});

test("a child turned near 90 or 270 degrees in a non-uniformly scaled group swaps the scale factors (review finding: ghosting)", async () => {
  // Group scale sx = 2, sy = 1. PowerPoint draws a child within 45 degrees of vertical with the axes swapped.
  const g = { x: 0, y: 0, w: 4e6, h: 1e6, chX: 0, chY: 0, chW: 2e6, chH: 1e6 };
  const child = (rot) => ({ x: 5e5, y: 2.5e5, w: 1e6, h: 5e5, rot });
  const rots = [0, 44, 45, 46, 90, 134, 135, 180, 225, 270, 314, 315];
  const slides = rots.map((rot) => ({ tree: group(g, pic("rIdG", child(rot))), rels: [gifRel("rIdG", 1)] }));
  const scan = await media.scanSlideMedia(deck(slides, { "ppt/media/image1.gif": opaque3() }));
  rots.forEach((rot, k) => {
    const [item] = scan[k];
    const swap = (rot >= 45 && rot < 135) || (rot >= 225 && rot < 315);
    close(item.w, frac(swap ? 1e6 : 2e6, SLIDE_W), `w at ${rot} degrees`);
    close(item.h, frac(swap ? 1e6 : 5e5, SLIDE_H), `h at ${rot} degrees`);
    // The centre is the same either way: child centre (1e6, 5e5) scaled to (2e6, 5e5).
    close(item.x + item.w / 2, frac(2e6, SLIDE_W), `centre x at ${rot} degrees`);
    close(item.y + item.h / 2, frac(5e5, SLIDE_H), `centre y at ${rot} degrees`);
  });
  // The 90-degree child of the live case: PowerPoint drew 252x189 px, the overlay had drawn 126x378.
  const ninety = scan[rots.indexOf(90)][0];
  assert.ok(ninety.w * SLIDE_W > ninety.h * SLIDE_H - 1, "the box stays as wide as it is tall, not tall and thin");
});

test("a slide with thousands of GIF pictures keeps at most MAX_MEDIA_PER_SLIDE, each still checked against every later shape (review finding: 8 s block)", async () => {
  assert.equal(media.MAX_MEDIA_PER_SLIDE, 16);
  // 3000 small pictures in a grid, none overlapping, then one shape at the very end over the first picture.
  const pics = [];
  for (let i = 0; i < 3000; i++) pics.push(pic("rIdG", { x: (i % 60) * 200000, y: Math.floor(i / 60) * 130000, w: 100000, h: 60000 }));
  const cover = sp({ x: 0, y: 0, w: 100000, h: 60000 });
  const scan = await media.scanSlideMedia(deck([{ tree: pics.join("") + cover, rels: [gifRel("rIdG", 1)] }], { "ppt/media/image1.gif": opaque3() }));
  assert.equal(scan[0].length, 16, "only the first 16 in z-order are kept");
  assert.equal(scan[0][0].occluded, true, "the first picture is covered by the last shape on the slide");
  assert.ok(scan[0].slice(1).every((i) => !i.occluded), "the others are not");
});

test("the scan gives the extension host its thread back between slides", async () => {
  const slides = Array.from({ length: 6 }, () => ({ tree: pic("rIdG", { x: 0, y: 0, w: 1e6, h: 1e6 }), rels: [gifRel("rIdG", 1)] }));
  const bytes = deck(slides, { "ppt/media/image1.gif": opaque3() });
  let ticks = 0;
  let on = true;
  const tick = () => {
    ticks++;
    if (on) setImmediate(tick);
  };
  setImmediate(tick);
  const scan = await media.scanSlideMedia(bytes);
  on = false;
  assert.equal(scan.length, 6);
  assert.ok(ticks >= 5, `other work ran ${ticks} times during the scan`);
});

test("cropped, styled and covered GIFs are flagged; hidden pictures and mc:Fallback copies are skipped", async () => {
  const box = { x: 1e6, y: 1e6, w: 2e6, h: 2e6 };
  const away = { x: 8e6, y: 4e6, w: 1e6, h: 1e6 };
  const slides = [
    { tree: pic("rIdG", box, { fill: '<a:srcRect l="10000"/><a:stretch><a:fillRect/></a:stretch>' }) },
    { tree: pic("rIdG", box, { fill: '<a:srcRect l="0" t="0" r="0" b="0"/><a:stretch><a:fillRect/></a:stretch>' }) },
    { tree: pic("rIdG", box, { geom: "ellipse" }) },
    { tree: pic("rIdG", box, { blipExtra: '<a:alphaModFix amt="50000"/>' }) },
    { tree: pic("rIdG", box, { spExtra: '<a:effectLst><a:outerShdw blurRad="40000"/></a:effectLst>' }) },
    { tree: pic("rIdG", box, { spExtra: "<a:effectLst/>", blipExtra: '<a:extLst><a:ext uri="{28A0092B-C50C-407E-A947-70E740481C1C}"><a14:useLocalDpi xmlns:a14="x" val="0"/></a:ext></a:extLst>' }) },
    { tree: pic("rIdG", box, { spExtra: '<a:ln w="12700"><a:solidFill><a:srgbClr val="000000"/></a:solidFill></a:ln>' }) },
    { tree: pic("rIdG", box) + sp({ x: 2e6, y: 2e6, w: 3e6, h: 1e6 }) },
    { tree: sp({ x: 2e6, y: 2e6, w: 3e6, h: 1e6 }) + pic("rIdG", box) + sp(away) },
    { tree: pic("rIdG", box, { hidden: true }) },
    {
      tree: `<mc:AlternateContent xmlns:mc="mc"><mc:Choice Requires="p14">${pic("rIdG", box)}</mc:Choice><mc:Fallback>${pic("rIdG", box)}</mc:Fallback></mc:AlternateContent>`,
    },
  ].map((s) => ({ ...s, rels: [gifRel("rIdG", 1)] }));
  const scan = await media.scanSlideMedia(deck(slides, { "ppt/media/image1.gif": opaque3() }));
  const flags = (k) => scan[k].map((i) => [i.cropped, i.styled, i.occluded]);
  assert.deepEqual(flags(0), [[true, false, false]], "srcRect with an inset");
  assert.deepEqual(flags(1), [[false, false, false]], "an all-zero srcRect is not a crop");
  assert.deepEqual(flags(2), [[false, true, false]], "non-rect geometry");
  assert.deepEqual(flags(3), [[false, true, false]], "alpha on the blip");
  assert.deepEqual(flags(4), [[false, true, false]], "a shadow");
  assert.deepEqual(flags(5), [[false, false, false]], "empty effect list and useLocalDpi are harmless");
  assert.deepEqual(flags(6), [[false, true, false]], "an outline");
  assert.deepEqual(flags(7), [[false, false, true]], "a later shape overlaps");
  assert.deepEqual(flags(8), [[false, false, false]], "an earlier shape underneath and a later one elsewhere don't count");
  assert.deepEqual(scan[9], [], "a hidden picture isn't drawn");
  assert.equal(scan[10].length, 1, "the Fallback copy isn't counted twice");
});

test("a later placeholder without its own position takes it from the layout; one that can't be placed counts as covering", async () => {
  const box = { x: 1e6, y: 1e6, w: 2e6, h: 2e6 };
  const layout = `<p:sldLayout ${NS}><p:cSld><p:spTree>${sp({ x: 9e6, y: 6e6, w: 2e6, h: 5e5 }, 'type="sldNum" sz="quarter" idx="12"')}</p:spTree></p:cSld></p:sldLayout>`;
  const layoutRel = { id: "rIdL", type: `${REL}/slideLayout`, target: "../slideLayouts/slideLayout1.xml" };
  const scan = await media.scanSlideMedia(
    deck(
      [
        { tree: pic("rIdG", box) + sp(null, 'type="sldNum" sz="quarter" idx="12"'), rels: [gifRel("rIdG", 1), layoutRel] },
        { tree: pic("rIdG", box) + sp(null, 'type="body" idx="7"'), rels: [gifRel("rIdG", 1), layoutRel] },
      ],
      { "ppt/media/image1.gif": opaque3(), "ppt/slideLayouts/slideLayout1.xml": layout, "ppt/slideLayouts/_rels/slideLayout1.xml.rels": relsXml([]) },
    ),
  );
  assert.equal(scan[0][0].occluded, false, "the slide number sits bottom right, away from the GIF");
  assert.equal(scan[1][0].occluded, true, "unknown position: assume it covers");
});

test("a layout shared by many slides is read once per scan, so its placeholders resolve on every slide", async () => {
  // 150k tags of padding: read ten times it would use up the deck's token budget.
  const layout = `<p:sldLayout ${NS}><p:cSld><p:spTree>${"<a:b/>".repeat(150000)}${sp({ x: 9e6, y: 6e6, w: 2e6, h: 5e5 }, 'type="sldNum" idx="12"')}</p:spTree></p:cSld></p:sldLayout>`;
  const layoutRel = { id: "rIdL", type: `${REL}/slideLayout`, target: "../slideLayouts/slideLayout1.xml" };
  const slide = { tree: pic("rIdG", { x: 1e6, y: 1e6, w: 2e6, h: 2e6 }) + sp(null, 'type="sldNum" idx="12"'), rels: [gifRel("rIdG", 1), layoutRel] };
  const scan = await media.scanSlideMedia(
    deck(Array(10).fill(slide), { "ppt/media/image1.gif": opaque3(), "ppt/slideLayouts/slideLayout1.xml": layout, "ppt/slideLayouts/_rels/slideLayout1.xml.rels": relsXml([]) }),
  );
  assert.deepEqual(scan.map((s) => s[0].occluded), Array(10).fill(false));
});

test("video and audio are found through videoFile, audioFile and p14:media relationships", async () => {
  const box = { x: 1e6, y: 1e6, w: 2e6, h: 1e6 };
  const video = pic("rIdPoster", box, {
    nv: '<a:videoFile r:link="rIdV"/><p:extLst><p:ext uri="{DAA4B4D4-6D71-4841-9C94-3DE7FCFB9230}"><p14:media xmlns:p14="p14" r:embed="rIdM"/></p:ext></p:extLst>',
  });
  const audio = pic("rIdPoster", { ...box, x: 5e6 }, { nv: '<a:audioFile r:link="rIdA"/>' });
  const linked = pic("rIdPoster", { ...box, y: 4e6 }, { nv: '<a:videoFile r:link="rIdX"/>' });
  const rels = [
    { id: "rIdPoster", type: `${REL}/image`, target: "../media/image9.png" },
    { id: "rIdV", type: `${REL}/video`, target: "../media/media1.mp4" },
    { id: "rIdM", type: "http://schemas.microsoft.com/office/2007/relationships/media", target: "../media/media1.mp4" },
    { id: "rIdA", type: `${REL}/audio`, target: "../media/media2.m4a" },
    { id: "rIdX", type: `${REL}/video`, target: "https://example.com/v.mp4", external: true },
  ];
  const [items] = await media.scanSlideMedia(deck([{ tree: video + audio + linked, rels }]));
  assert.deepEqual(
    items.map((i) => [i.kind, i.entry]),
    [
      ["video", "ppt/media/media1.mp4"],
      ["audio", "ppt/media/media2.m4a"],
      ["video", ""],
    ],
  );
  close(items[1].x, frac(5e6, SLIDE_W), "audio x");
  assert.deepEqual(media.mediaKinds([items, []]), [["video", "audio"], []]);
});

test("the scan never inflates media: a corrupt or bomb-sized media entry changes nothing", async () => {
  const tree = pic("rIdG", { x: 0, y: 0, w: 1e6, h: 1e6 });
  const good = deck([{ tree, rels: [gifRel("rIdG", 1)] }], { "ppt/media/image1.gif": opaque3(), "ppt/media/media1.mp4": new Uint8Array(require("crypto").randomBytes(4096)) });
  // Corrupt the mp4's data and declare it as 4 GB - 2 in the central directory.
  const bad = Buffer.from(good);
  const cd = bad.lastIndexOf(Buffer.from("ppt/media/media1.mp4"));
  bad.writeUInt32LE(0xfffffffe, cd - 46 + 24);
  const local = bad.indexOf(Buffer.from("ppt/media/media1.mp4"));
  bad.fill(0xff, local + 20, local + 2000); // inside its 4 KB of (incompressible) data
  const t0 = process.hrtime.bigint();
  const scan = await media.scanSlideMedia(new Uint8Array(bad));
  const ms = Number(process.hrtime.bigint() - t0) / 1e6;
  assert.equal(scan[0].length, 1);
  assert.ok(ms < 200, `${ms} ms`);
  assert.equal(media.readZipEntry(new Uint8Array(bad), "ppt/media/media1.mp4", Infinity), undefined, "a lying header never inflates past its declared size");
});

test("slides follow sldIdLst order; a damaged deck gives no media instead of throwing; tag-dense XML is bounded", async () => {
  assert.deepEqual(await media.scanSlideMedia(new Uint8Array([0x50, 0x4b, 3, 4, 0, 0, 0, 0])), []);
  assert.deepEqual(await media.scanSlideMedia(new Uint8Array(0)), []);
  const files = deck([{ tree: "", rels: [] }, { tree: pic("rIdG", { x: 0, y: 0, w: 1, h: 1 }), rels: [gifRel("rIdG", 1)] }]);
  assert.deepEqual((await media.scanSlideMedia(files)).map((s) => s.length), [0, 1]);
  // 1.9 MB of empty tags on 20 slides that each link a GIF.
  const dense = "<a:b/>".repeat(330000);
  const slides = Array.from({ length: 20 }, () => ({ tree: dense + pic("rIdG", { x: 0, y: 0, w: 1, h: 1 }), rels: [gifRel("rIdG", 1)] }));
  const bomb = deck(slides);
  const t0 = Date.now();
  const scan = await media.scanSlideMedia(bomb);
  const ms = Date.now() - t0;
  assert.equal(scan.length, 20);
  assert.ok(ms < 3000, `${ms} ms`);
  assert.ok(scan.every((s) => s.every((i) => i.occluded)), "a truncated slide never claims a GIF is uncovered");
});

// ---------------------------------------------------------------------------
// GIF header walk.
// ---------------------------------------------------------------------------

test("gifInfo counts frames and reads the size; non-GIF bytes are undefined", () => {
  assert.deepEqual(media.gifInfo(gif(4, 3, [{ colour: 1 }])), { frames: 1, width: 4, height: 3, transparent: false });
  assert.deepEqual(media.gifInfo(opaque3()), { frames: 3, width: 4, height: 4, transparent: false });
  assert.equal(media.gifInfo(new Uint8Array([0x89, 0x50, 0x4e, 0x47])), undefined);
  assert.equal(media.gifInfo(new Uint8Array(Buffer.from("GIF89a"))), undefined);
  // Truncated in the second frame: one complete frame.
  const g = opaque3();
  assert.equal(media.gifInfo(g.subarray(0, g.length - 30)).frames, 2);
});

test("gifInfo 'transparent': see-through pixels a browser would show, not just a transparency flag", () => {
  const t = (frames) => media.gifInfo(gif(4, 4, frames)).transparent;
  assert.equal(t([{ colour: 0, transparent: 0 }, { colour: 2 }]), true, "frame 1 uses its transparent colour");
  assert.equal(t([{ colour: 1, transparent: 0 }, { colour: 2 }]), false, "flag set on frame 1 but the colour is unused");
  assert.equal(t([{ x: 1, y: 1, w: 2, h: 2, colour: 1 }, { colour: 2 }]), true, "frame 1 doesn't cover the canvas");
  assert.equal(t([{ colour: 1 }, { x: 1, y: 1, w: 2, h: 2, colour: 0, transparent: 0 }, { colour: 3 }]), false, "delta frames over an opaque picture");
  assert.equal(t([{ colour: 1, disposal: 2 }, { x: 1, y: 1, w: 2, h: 2, colour: 2 }]), true, "cleared to background, then a partial frame");
  assert.equal(t([{ colour: 1, disposal: 2 }, { colour: 2 }]), false, "cleared, then a full opaque frame");
  // Frame 1 uses the transparent index only in its last pixel.
  const px = new Array(16).fill(1);
  px[15] = 0;
  assert.equal(t([{ pixels: px, transparent: 0 }, { colour: 2 }]), true);
});

test("the test GIF encoder makes GIFs Pillow reads the same way (frames, size, pixels)", { skip: !havePillow() && "Pillow not installed" }, () => {
  const file = path.join(tmpRoot, "check.gif");
  const px = new Array(16).fill(1);
  px[15] = 3;
  fs.writeFileSync(file, gif(4, 4, [{ pixels: px }, { colour: 2 }, { colour: 3 }]));
  const out = require("child_process")
    .execFileSync("python3", ["-I", "-c", "import sys;from PIL import Image;im=Image.open(sys.argv[1]);print(im.n_frames,im.size[0],im.size[1],im.convert('RGB').getpixel((0,0)),im.convert('RGB').getpixel((3,3)))", file])
    .toString()
    .trim();
  assert.equal(out, "3 4 4 (255, 0, 0) (0, 0, 255)");
});

/** GIF LZW with code growth up to 12 bits and dictionary resets (giflib convention). */
function lzwFull(pixels, minCode) {
  const clear = 1 << minCode;
  let size = minCode + 1;
  let next = clear + 2;
  const dict = new Map();
  const out = [];
  let bits = 0;
  let n = 0;
  const emit = (c) => {
    bits |= c << n;
    n += size;
    while (n >= 8) {
      out.push(bits & 255);
      bits >>>= 8;
      n -= 8;
    }
  };
  emit(clear);
  let w = pixels[0];
  for (let i = 1; i < pixels.length; i++) {
    const key = w * 256 + pixels[i];
    const hit = dict.get(key);
    if (hit !== undefined) {
      w = hit;
      continue;
    }
    emit(w);
    if (next < 4096) {
      dict.set(key, next++);
      if (next > 1 << size && size < 12) size++;
    } else {
      emit(clear);
      dict.clear();
      size = minCode + 1;
      next = clear + 2;
    }
    w = pixels[i];
  }
  emit(w);
  emit(clear + 1);
  if (n) out.push(bits & 255);
  const blocks = [];
  for (let i = 0; i < out.length; i += 255) blocks.push(Math.min(255, out.length - i), ...out.slice(i, i + 255));
  return [minCode, ...blocks, 0];
}

/** One 96x96 frame of 256-colour noise; the transparent index (255) appears only where `used` puts it. */
function noiseGif(usedAtEnd) {
  let seed = 7;
  const px = Array.from({ length: 96 * 96 }, () => (seed = (seed * 1103515245 + 12345) & 0x7fffffff) % 255);
  if (usedAtEnd) px[px.length - 1] = 255;
  const b = [...Buffer.from("GIF89a"), 96, 0, 96, 0, 0xf7, 0, 0];
  for (let i = 0; i < 256; i++) b.push(i, 255 - i, (i * 7) & 255);
  b.push(0x21, 0xf9, 4, 5, 10, 0, 255, 0, 0x2c, 0, 0, 0, 0, 96, 0, 96, 0, 0, ...lzwFull(px, 8), 0x3b);
  return { bytes: new Uint8Array(b), px };
}

test("gifInfo reads frame 1 through 12-bit codes and dictionary resets: a transparent index used only by the last pixel is found", () => {
  assert.equal(media.gifInfo(noiseGif(false).bytes).transparent, false, "flag set, colour never used");
  assert.equal(media.gifInfo(noiseGif(true).bytes).transparent, true, "used once, in the very last pixel");
});

test("Pillow agrees: it decodes the test encoder's 256-colour frame pixel for pixel, and its own GIFs give the same 'transparent'", { skip: !havePillow() && "Pillow not installed" }, () => {
  const { bytes, px } = noiseGif(true);
  const file = path.join(tmpRoot, "noise.gif");
  fs.writeFileSync(file, bytes);
  const run = (code, ...args) => require("child_process").execFileSync("python3", ["-I", "-c", code, ...args]).toString().trim();
  const decoded = JSON.parse(run("import sys,json;from PIL import Image;im=Image.open(sys.argv[1]);im.load();print(json.dumps([im.getpixel((x,y)) for y in range(im.size[1]) for x in range(im.size[0])]))", file));
  assert.deepEqual(decoded, px);
  // Pillow's own encoder: 256 colours, frame 1 flagged transparent with index 255, used or not.
  const make = `import sys,random
from PIL import Image
random.seed(1)
def noise(used):
    im=Image.new("P",(96,96)); im.putpalette([random.randrange(256) for _ in range(768)])
    px=[random.randrange(255) for _ in range(96*96)]
    if used: px[-1]=255
    im.putdata(px); return im
for name,used in ((sys.argv[1],False),(sys.argv[2],True)):
    a=noise(used); b=noise(False)
    a.save(name,save_all=True,append_images=[b],transparency=255,duration=100,loop=0,optimize=False,disposal=1)
print("ok")`;
  const unused = path.join(tmpRoot, "pil-unused.gif");
  const used = path.join(tmpRoot, "pil-used.gif");
  assert.equal(run(make, unused, used), "ok");
  assert.deepEqual(media.gifInfo(new Uint8Array(fs.readFileSync(unused))), { frames: 2, width: 96, height: 96, transparent: false });
  assert.deepEqual(media.gifInfo(new Uint8Array(fs.readFileSync(used))), { frames: 2, width: 96, height: 96, transparent: true });
});

function havePillow() {
  try {
    require("child_process").execFileSync("python3", ["-I", "-c", "import PIL"], { stdio: "ignore" });
    return true;
  } catch {
    return false;
  }
}

// ---------------------------------------------------------------------------
// Zip reads.
// ---------------------------------------------------------------------------

test("readZipEntry reads one entry and refuses one whose declared size is over the limit", async () => {
  const big = new Uint8Array(media.GIF_MAX_BYTES + 1);
  const zip = zipSync({ "ppt/media/big.gif": big, "ppt/media/ok.gif": opaque3(), "ppt/media/stored.gif": [opaque3(), { level: 0 }] });
  assert.deepEqual(media.readZipEntry(zip, "ppt/media/ok.gif", media.GIF_MAX_BYTES), opaque3());
  assert.deepEqual(media.readZipEntry(zip, "ppt/media/stored.gif", media.GIF_MAX_BYTES), opaque3());
  assert.equal(media.readZipEntry(zip, "ppt/media/big.gif", media.GIF_MAX_BYTES), undefined);
  assert.equal(media.readZipEntryChecked(zip, "ppt/media/big.gif", media.GIF_MAX_BYTES), "too-big");
  assert.equal(media.readZipEntry(zip, "ppt/media/missing.gif", media.GIF_MAX_BYTES), undefined);
  // The same from a file on disk, reading only the directory and the entry.
  const file = path.join(tmpRoot, "entries.zip");
  fs.writeFileSync(file, zip);
  assert.deepEqual(await media.readZipEntryFromFile(file, "ppt/media/ok.gif", media.GIF_MAX_BYTES), opaque3());
  assert.equal(await media.readZipEntryFromFile(file, "ppt/media/big.gif", media.GIF_MAX_BYTES), "too-big");
  assert.equal(await media.readZipEntryFromFile(file, "nope", media.GIF_MAX_BYTES), undefined);
  assert.equal(await media.readZipEntryFromFile(path.join(tmpRoot, "absent.zip"), "x", 10), undefined);
});

// ---------------------------------------------------------------------------
// Which GIFs play.
// ---------------------------------------------------------------------------

const item = (over) => ({ kind: "gif", entry: "e", x: 0, y: 0, w: 0.1, h: 0.1, rot: 0, flipH: false, flipV: false, cropped: false, styled: false, occluded: false, ...over });

test("four animated GIFs on one slide: three play, the fourth gets the badge and is never read", async () => {
  const reads = [];
  const items = [1, 2, 3, 4].map((n) => item({ entry: `g${n}` }));
  const out = await media.resolveSlideMedia(items, async (e) => (reads.push(e), opaque3()));
  assert.deepEqual(out.map((o) => (o.gif ? "gif" : o.badge)), ["gif", "gif", "gif", "gif-too-big"]);
  assert.deepEqual(reads, ["g1", "g2", "g3"]);
});

test("transparent, covered, styled and cropped GIFs aren't sent and get gif-static; video and audio are badges, never read", async () => {
  const reads = [];
  const transparent = gif(4, 4, [{ colour: 0, transparent: 0 }, { colour: 1 }]);
  const tall = gif(4, media.GIF_MAX_SIDE + 1, [{ colour: 1 }, { colour: 2 }]);
  const still = gif(4, 4, [{ colour: 1 }]);
  const bytes = { t: transparent, tall, still, ok: opaque3() };
  const out = await media.resolveSlideMedia(
    [
      item({ entry: "t" }),
      item({ entry: "o", occluded: true }),
      item({ entry: "s", styled: true }),
      item({ entry: "c", cropped: true }),
      item({ entry: "tall" }),
      item({ entry: "big" }),
      item({ entry: "still" }),
      item({ kind: "video", entry: "v.mp4" }),
      item({ kind: "audio", entry: "a.m4a" }),
      item({ entry: "ok" }),
    ],
    async (e) => (reads.push(e), e === "big" ? "too-big" : bytes[e]),
  );
  assert.deepEqual(
    out.map((o) => [o.entry, o.gif ? "gif" : o.badge]),
    [
      ["t", "gif-static"],
      ["o", "gif-static"],
      ["s", "gif-static"],
      ["c", "gif-static"],
      ["tall", "gif-too-big"],
      ["big", "gif-too-big"],
      ["v.mp4", "video"],
      ["a.m4a", "audio"],
      ["ok", "gif"],
    ],
    "a one-frame GIF needs nothing: the slide image already shows it",
  );
  assert.deepEqual(reads, ["t", "tall", "big", "still", "ok"]);
  assert.ok(out.every((o) => !o.gif || o.entry === "ok"));
});

test("resolveSlideMedia stops reading as soon as the slide is no longer current", async () => {
  let live = true;
  const reads = [];
  const out = await media.resolveSlideMedia(
    [item({ entry: "a" }), item({ entry: "b" })],
    async (e) => {
      reads.push(e);
      live = false;
      return opaque3();
    },
    () => live,
  );
  assert.equal(out, undefined);
  assert.deepEqual(reads, ["a"]);
});

// ---------------------------------------------------------------------------
// Host: the panel controller with a stubbed vscode and a fake PowerShell.
// ---------------------------------------------------------------------------

class Uri {
  constructor(p, scheme = "file") {
    this.scheme = scheme;
    this.fsPath = p;
    this.path = p;
  }
  static file(p) {
    return new Uri(p);
  }
  static joinPath(base, ...parts) {
    return new Uri(path.join(base.fsPath, ...parts));
  }
  static parse(s) {
    return new Uri(s);
  }
  with({ path: p }) {
    return new Uri(p);
  }
  toString() {
    return `${this.scheme}://${this.fsPath}`;
  }
}
const vscodeStub = {
  Uri,
  RelativePattern: class {},
  workspace: {
    fs: {
      stat: async (u) => {
        const st = fs.statSync(u.fsPath);
        return { mtime: st.mtimeMs, size: st.size, type: 1 };
      },
      readFile: async (u) => new Uint8Array(fs.readFileSync(u.fsPath)),
      delete: async () => {},
    },
    createFileSystemWatcher: () => ({ onDidChange: () => {}, onDidCreate: () => {}, onDidDelete: () => {}, dispose: () => {} }),
  },
  window: { showErrorMessage: async () => {}, showInformationMessage: async () => {} },
  commands: { executeCommand: async () => {} },
  env: { openExternal: async () => true },
};

let host;
let restoreLoad;
const posixOnly = process.platform === "win32" ? { skip: "uses a POSIX shell as the PowerShell stand-in" } : {};
before(async () => {
  const out = path.join(tmpRoot, "media-under-test.js");
  await require("esbuild").build({
    stdin: {
      contents:
        'export * from "./src/preview/pptx"; export { setHostForTesting } from "./src/preview/powerpoint"; export { PreviewProvider } from "./src/preview/provider";',
      resolveDir: repo,
      loader: "ts",
    },
    bundle: true,
    platform: "node",
    format: "cjs",
    target: "node18",
    external: ["vscode"],
    outfile: out,
    logLevel: "error",
  });
  const original = Module._load;
  Module._load = function (request, ...rest) {
    return request === "vscode" ? vscodeStub : original.call(this, request, ...rest);
  };
  restoreLoad = () => (Module._load = original);
  // The provider loads the PowerPoint controller from pptx.js next to itself (dist/pptx.js);
  // here that is this same bundle, so the fake host set below applies to it.
  fs.writeFileSync(path.join(tmpRoot, "pptx.js"), 'module.exports = require("./media-under-test.js");');
  host = require(out);
});
after(() => restoreLoad?.());

test("the pptx webview CSP allows blob: images (GIF overlays) and fetches of its own slides, and nothing else new", async () => {
  const dir = fs.mkdtempSync(path.join(tmpRoot, "csp-"));
  const context = { globalStorageUri: Uri.file(path.join(dir, "gs")), extensionUri: Uri.file(path.join(dir, "ext")) };
  const panel = {
    webview: {
      html: "",
      options: {},
      cspSource: "vscode-resource:",
      postMessage: async () => true,
      asWebviewUri: (u) => ({ toString: () => `vscode-resource:${u.fsPath}` }),
      onDidReceiveMessage: () => ({ dispose() {} }),
    },
    onDidDispose: () => ({ dispose() {} }),
    onDidChangeViewState: () => ({ dispose() {} }),
  };
  const deckFile = path.join(dir, "deck.pptx");
  fs.writeFileSync(deckFile, deck([]));
  const provider = new host.PreviewProvider(context);
  await provider.resolveCustomEditor({ uri: Uri.file(deckFile) }, panel);
  const csp = /http-equiv="Content-Security-Policy" content="([^"]*)"/.exec(panel.webview.html)[1];
  const directives = Object.fromEntries(
    csp
      .split(";")
      .map((d) => d.trim())
      .filter(Boolean)
      .map((d) => [d.split(/\s+/)[0], d.split(/\s+/).slice(1)]),
  );
  assert.deepEqual(directives["img-src"], ["vscode-resource:", "blob:", "data:"]);
  assert.deepEqual(directives["default-src"], ["'none'"]);
  // default-src does not cover these two.
  assert.deepEqual(directives["form-action"], ["'none'"]);
  assert.deepEqual(directives["base-uri"], ["'none'"]);
  // Slides are fetched and decoded into ImageBitmaps: only from the webview's own resources.
  assert.deepEqual(directives["connect-src"], ["vscode-resource:"]);
  assert.equal(directives["frame-src"], undefined);
  assert.ok(directives["script-src"].every((s) => /^'nonce-/.test(s)), "scripts only by nonce");
  assert.ok(
    panel.webview.options.localResourceRoots.some((r) => r.fsPath.endsWith(path.join("pptx-cache", `s-${process.pid}`))),
    "the session's slide folder is a resource root",
  );
});

test("the pptx webview never puts a full-size slide through <img> or Image() (review finding: 500 MB decoded-image cache)", () => {
  const src = fs.readFileSync(path.join(repo, "src", "webview", "pptx.ts"), "utf8");
  // The current slide is a canvas; slides and their neighbours are ImageBitmaps that get closed.
  assert.match(src, /el\("canvas", \{ class: "pp-slide"/);
  assert.doesNotMatch(src, /el\("img", \{ class: "pp-slide"/);
  assert.doesNotMatch(src, /new Image\(/);
  assert.match(src, /createImageBitmap\(blob\)/);
  assert.ok((src.match(/\.close\(\)/g) || []).length >= 2, "bitmaps are closed when dropped (pptx-webview.test.js checks when)");
  // The only <img> elements are thumbnails (thumb URLs) and GIF overlays (blob URLs).
  const imgs = [...src.matchAll(/el\(\s*"img",\s*\{([^}]*)\}/g)].map((m) => m[1]);
  assert.equal(imgs.length, 2);
  assert.ok(imgs.some((a) => /src: info\.thumb/.test(a)));
  assert.ok(imgs.some((a) => /src: url/.test(a) && /pp-gif/.test(a)));
});

function mediaSetup(name, slides, files) {
  const dir = fs.mkdtempSync(path.join(tmpRoot, `${name}-`));
  fs.mkdirSync(path.join(dir, "ext", "dist"), { recursive: true });
  fs.copyFileSync(path.join(repo, "scripts", "export-slides.ps1"), path.join(dir, "ext", "dist", "export-slides.ps1"));
  const context = { globalStorageUri: Uri.file(path.join(dir, "gs")), extensionUri: Uri.file(path.join(dir, "ext")) };
  const file = path.join(dir, "deck.pptx");
  fs.writeFileSync(file, deck(slides, files));
  return { dir, context, file };
}

function fakePanel() {
  const posted = [];
  return {
    posted,
    webview: {
      postMessage: async (m) => (posted.push(m), true),
      asWebviewUri: (u) => ({ toString: () => `vscode-resource:${u.fsPath}` }),
    },
    types: () => posted.map((m) => m.type),
  };
}

const sleep = (ms) => new Promise((r) => setTimeout(r, ms));
const until = async (cond, ms = 5000) => {
  const end = Date.now() + ms;
  while (!cond()) {
    if (Date.now() > end) throw new Error("timed out");
    await sleep(10);
  }
};

test("host: the scan reaches the webview as per-slide kinds; wantMedia answers with GIF bytes read from the file, never logged for replay", posixOnly, async () => {
  const { writeFakes, withEnv } = require("./pptx-fakes");
  const fakes = writeFakes(fs.mkdtempSync(path.join(tmpRoot, "fakes-")));
  host.setHostForTesting({ kind: "win32", powershell: fakes.ok });
  const g = opaque3();
  const ctx = mediaSetup(
    "host",
    [
      { tree: "", rels: [] },
      { tree: pic("rIdG", { x: 1e6, y: 1e6, w: 2e6, h: 2e6 }) + pic("rIdV", { x: 6e6, y: 1e6, w: 2e6, h: 1e6 }, { nv: '<a:videoFile r:link="rIdMv"/>' }), rels: [gifRel("rIdG", 1), { id: "rIdV", type: `${REL}/image`, target: "../media/image2.png" }, { id: "rIdMv", type: `${REL}/video`, target: "../media/media1.mp4" }] },
      { tree: "", rels: [] },
    ],
    { "ppt/media/image1.gif": g, "ppt/media/media1.mp4": new Uint8Array(64) },
  );
  await withEnv({ FAKE_SLIDES: "3" }, async () => {
    const p = fakePanel();
    let reads = 0;
    const pv = new host.PptxPreview(ctx.context, p, Uri.file(ctx.file), async (u) => (reads++, new Uint8Array(fs.readFileSync(u.fsPath))));
    await pv.onMessage({ type: "ready" });
    await until(() => p.types().includes("slidesDone"));
    const kinds = p.posted.find((m) => m.type === "media");
    assert.deepEqual(kinds, { type: "media", slides: [[], ["gif", "video"], []] });
    assert.ok(p.types().indexOf("slidesStart") < p.types().indexOf("media"), "after slidesStart, so the webview keeps it");
    assert.equal(reads, 1, "one read, for the export (the scan uses the same bytes)");

    assert.equal(await pv.onMessage({ type: "wantMedia", index: 2 }), true);
    await until(() => p.types().includes("slideMedia"));
    const reply = p.posted.find((m) => m.type === "slideMedia");
    assert.equal(reply.index, 2);
    assert.deepEqual(reply.items.map((i) => (i.gif ? "gif" : i.badge)), ["gif", "video"]);
    assert.deepEqual(Buffer.from(reply.items[0].gif), Buffer.from(g));
    assert.equal(reads, 1, "the GIF came from a ranged read of the file, not a whole-deck read");

    // A rebuilt webview gets the kinds again, but never GIF bytes from the replay log.
    const before = p.posted.length;
    await pv.onMessage({ type: "ready" });
    const replay = p.posted.slice(before);
    assert.ok(replay.some((m) => m.type === "media"));
    assert.ok(!replay.some((m) => m.type === "slideMedia"));

    // A second panel is a cache hit: no deck read, and the kinds come from the manifest.
    const p2 = fakePanel();
    let reads2 = 0;
    const pv2 = new host.PptxPreview(ctx.context, p2, Uri.file(ctx.file), async () => (reads2++, new Uint8Array(0)));
    await pv2.onMessage({ type: "ready" });
    assert.equal(reads2, 0);
    assert.deepEqual(p2.posted.find((m) => m.type === "media").slides, [[], ["gif", "video"], []]);
    pv.dispose();
    pv2.dispose();
  });
});

test("host: only the latest wantMedia is answered, and a slide without media or out of range gets nothing", posixOnly, async () => {
  const { writeFakes, withEnv } = require("./pptx-fakes");
  const fakes = writeFakes(fs.mkdtempSync(path.join(tmpRoot, "fakes-")));
  host.setHostForTesting({ kind: "win32", powershell: fakes.ok });
  const slide = { tree: pic("rIdG", { x: 1e6, y: 1e6, w: 2e6, h: 2e6 }), rels: [gifRel("rIdG", 1)] };
  const ctx = mediaSetup("latest", [slide, slide, slide], { "ppt/media/image1.gif": opaque3() });
  await withEnv({ FAKE_SLIDES: "3" }, async () => {
    const p = fakePanel();
    const pv = new host.PptxPreview(ctx.context, p, Uri.file(ctx.file), async (u) => new Uint8Array(fs.readFileSync(u.fsPath)));
    await pv.onMessage({ type: "ready" });
    await until(() => p.types().includes("slidesDone"));
    // Paging quickly: 1, 2, 3 without waiting.
    await Promise.all([1, 2, 3].map((index) => pv.onMessage({ type: "wantMedia", index })));
    await sleep(200);
    assert.deepEqual(p.posted.filter((m) => m.type === "slideMedia").map((m) => m.index), [3]);
    await pv.onMessage({ type: "wantMedia", index: 99 });
    await pv.onMessage({ type: "wantMedia", index: "2" });
    await sleep(100);
    assert.equal(p.posted.filter((m) => m.type === "slideMedia").length, 1);
    // A deck changed on disk: a request for the old version is not answered from the new file.
    fs.appendFileSync(ctx.file, Buffer.from([0]));
    await pv.onMessage({ type: "wantMedia", index: 1 });
    await sleep(100);
    assert.equal(p.posted.filter((m) => m.type === "slideMedia").length, 1);
    pv.dispose();
  });
});
