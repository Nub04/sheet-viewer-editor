// Outline fallback: slide text and notes read from hand-built .pptx packages.
const test = require("node:test");
const assert = require("node:assert/strict");
const path = require("path");
const { zipSync, strToU8 } = require("fflate");
const { extractOutline, MAX_PART_BYTES, MAX_TOTAL_BYTES, zipLayoutProblem } = require(path.join(__dirname, "..", "dist", "powerpoint.js"));

const NS =
  'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" ' +
  'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" ' +
  'xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"';
const REL_SLIDE = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide";
const REL_NOTES = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/notesSlide";

const run = (text) => `<a:r><a:rPr lang="en-US"/><a:t>${text}</a:t></a:r>`;
const para = (inner) => `<a:p>${inner}</a:p>`;

function shape(ph, paragraphs) {
  const phXml = ph ? `<p:ph type="${ph}"/>` : "";
  return (
    `<p:sp><p:nvSpPr><p:cNvPr id="2" name="s"/><p:cNvSpPr/><p:nvPr>${phXml}</p:nvPr></p:nvSpPr>` +
    `<p:spPr/><p:txBody><a:bodyPr/><a:lstStyle/>${paragraphs.join("")}</p:txBody></p:sp>`
  );
}

function slide(shapes) {
  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><p:sld ${NS}><p:cSld><p:spTree>${shapes.join("")}</p:spTree></p:cSld></p:sld>`;
}

function rels(entries) {
  return (
    '<?xml version="1.0" encoding="UTF-8"?>' +
    '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
    entries.map(([id, type, target]) => `<Relationship Id="${id}" Type="${type}" Target="${target}"/>`).join("") +
    "</Relationships>"
  );
}

function presentation(rids) {
  return (
    `<?xml version="1.0" encoding="UTF-8"?><p:presentation ${NS}><p:sldIdLst>` +
    rids.map((rid, i) => `<p:sldId id="${256 + i}" r:id="${rid}"/>`).join("") +
    "</p:sldIdLst></p:presentation>"
  );
}

function pack(files) {
  const out = {};
  for (const [name, text] of Object.entries(files)) out[name] = typeof text === "string" ? strToU8(text) : text;
  const bytes = zipSync(out);
  // Every deck built here also has a zip layout the PowerPoint check accepts (fix round 1, item 1).
  assert.equal(zipLayoutProblem(bytes), undefined);
  return bytes;
}

test("slides follow sldIdLst order, not file numbering, and both target forms resolve", async () => {
  const bytes = pack({
    "ppt/presentation.xml": presentation(["rId9", "rId7"]),
    "ppt/_rels/presentation.xml.rels": rels([
      ["rId7", REL_SLIDE, "/ppt/slides/slide1.xml"], // absolute target
      ["rId9", REL_SLIDE, "slides/slide2.xml"], // relative target
    ]),
    "ppt/slides/slide1.xml": slide([
      shape("title", [para(run("First title"))]),
      shape(null, [para(run("Alpha")), para(run("Beta"))]),
    ]),
    "ppt/slides/slide2.xml": slide([shape("title", [para(run("Second title"))]), shape(null, [para(run("Gamma"))])]),
  });
  const slides = await extractOutline(bytes);
  assert.deepEqual(
    slides.map((s) => [s.index, s.title]),
    [
      [1, "Second title"],
      [2, "First title"],
    ],
  );
  assert.deepEqual(slides[0].paragraphs, ["Gamma"]);
  assert.deepEqual(slides[1].paragraphs, ["Alpha", "Beta"]);
});

test("notes come from the body placeholder and drop slide-number fields", async () => {
  const notesXml =
    `<?xml version="1.0" encoding="UTF-8"?><p:notes ${NS}><p:cSld><p:spTree>` +
    shape("sldImg", []) +
    shape("body", [
      para(run("Remember the demo")),
      para('<a:fld id="{1}" type="slidenum"><a:rPr/><a:t>1</a:t></a:fld>'),
    ]) +
    shape("sldNum", [para(run("7"))]) +
    "</p:spTree></p:cSld></p:notes>";
  const bytes = pack({
    "ppt/presentation.xml": presentation(["rId2"]),
    "ppt/_rels/presentation.xml.rels": rels([["rId2", REL_SLIDE, "slides/slide1.xml"]]),
    "ppt/slides/slide1.xml": slide([shape("title", [para(run("Demo"))])]),
    "ppt/slides/_rels/slide1.xml.rels": rels([["rId1", REL_NOTES, "../notesSlides/notesSlide1.xml"]]),
    "ppt/notesSlides/notesSlide1.xml": notesXml,
  });
  const [slide1] = await extractOutline(bytes);
  assert.equal(slide1.notes, "Remember the demo");
});

test("entities decode, a:br becomes a line break, tables are read, footer placeholders are skipped", async () => {
  const table =
    '<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="3" name="t"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr>' +
    '<p:xfrm/><a:graphic><a:graphicData><a:tbl><a:tr><a:tc><a:txBody><a:bodyPr/><a:lstStyle/>' +
    para(run("Cell A")) +
    "</a:txBody></a:tc></a:tr></a:tbl></a:graphicData></a:graphic></p:graphicFrame>";
  const bytes = pack({
    "ppt/presentation.xml": presentation(["rId2"]),
    "ppt/_rels/presentation.xml.rels": rels([["rId2", REL_SLIDE, "slides/slide1.xml"]]),
    "ppt/slides/slide1.xml": slide([
      shape("title", [para(run("Q&amp;A &#8212; &lt;3"))]),
      shape(null, [para(run("line1") + "<a:br/>" + run("line2")), para(run("Tom &amp; Jerry"))]),
      table,
      shape("sldNum", [para(run("42"))]),
      shape("ftr", [para(run("Footer text"))]),
    ]),
  });
  const [s] = await extractOutline(bytes);
  assert.equal(s.title, "Q&A — <3");
  assert.deepEqual(s.paragraphs, ["line1\nline2", "Tom & Jerry", "Cell A"]);
});

test("title placeholder is removed from the body text even when it comes later in the shape tree", async () => {
  const bytes = pack({
    "ppt/presentation.xml": presentation(["rId2"]),
    "ppt/_rels/presentation.xml.rels": rels([["rId2", REL_SLIDE, "slides/slide1.xml"]]),
    "ppt/slides/slide1.xml": slide([shape(null, [para(run("Body first"))]), shape("ctrTitle", [para(run("Late title"))])]),
  });
  const [s] = await extractOutline(bytes);
  assert.equal(s.title, "Late title");
  assert.deepEqual(s.paragraphs, ["Body first"]);
  assert.equal(s.notes, "");
});

test("a slide without a title placeholder gets an empty title and keeps all its text", async () => {
  const bytes = pack({
    "ppt/presentation.xml": presentation(["rId2"]),
    "ppt/_rels/presentation.xml.rels": rels([["rId2", REL_SLIDE, "slides/slide1.xml"]]),
    "ppt/slides/slide1.xml": slide([shape(null, [para(run("Only text"))])]),
  });
  const [s] = await extractOutline(bytes);
  assert.equal(s.title, "");
  assert.deepEqual(s.paragraphs, ["Only text"]);
});

test("an archive without ppt/presentation.xml is rejected with a clear message", async () => {
  const bytes = pack({ "word/document.xml": "<w:document/>" });
  await assert.rejects(extractOutline(bytes), /not a PowerPoint presentation/);
});

test("the exporter script is pure ASCII (Windows PowerShell 5.1 reads BOM-less files as ANSI)", async () => {
  const fs = require("fs");
  const text = fs.readFileSync(path.join(__dirname, "..", "scripts", "export-slides.ps1"), "utf8");
  assert.ok(/^[\x00-\x7f]*$/.test(text), "export-slides.ps1 contains non-ASCII characters");
});

test("an encrypted (OLE) deck and a non-zip file are refused with plain reasons", async () => {
  const ole = new Uint8Array([0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1, 0, 0, 0, 0]);
  await assert.rejects(extractOutline(ole), /password protected/);
  await assert.rejects(extractOutline(strToU8("not a zip at all")), /valid PowerPoint package/);
});

test("a slide part declared above the size cap is skipped, and the rest of the deck still reads", async () => {
  const huge = "a".repeat(MAX_PART_BYTES + 1024);
  const bytes = pack({
    "ppt/presentation.xml": presentation(["rId2", "rId3"]),
    "ppt/_rels/presentation.xml.rels": rels([
      ["rId2", REL_SLIDE, "slides/slide1.xml"],
      ["rId3", REL_SLIDE, "slides/slide2.xml"],
    ]),
    "ppt/slides/slide1.xml": slide([shape(null, [para(run(huge))])]),
    "ppt/slides/slide2.xml": slide([shape(null, [para(run("After the big part"))])]),
  });
  const slides = await extractOutline(bytes);
  assert.equal(slides.length, 2);
  assert.deepEqual(slides[0].paragraphs, []);
  assert.deepEqual(slides[1].paragraphs, ["After the big part"]);
});

test("parts beyond the total declared-size budget are skipped; the first ones still read", async () => {
  // Parts just under the per-part cap: the ones that fit in the total budget read, the rest are skipped.
  const chunk = "b".repeat(MAX_PART_BYTES - 64 * 1024);
  const fit = Math.floor(MAX_TOTAL_BYTES / (MAX_PART_BYTES - 64 * 1024 + 600)); // slide XML adds a few hundred bytes
  const total = fit + 3;
  const ids = Array.from({ length: total }, (_, k) => k + 2);
  const files = {
    "ppt/presentation.xml": presentation(ids.map((n) => `rId${n}`)),
    "ppt/_rels/presentation.xml.rels": rels(ids.map((n) => [`rId${n}`, REL_SLIDE, `slides/slide${n - 1}.xml`])),
  };
  for (let n = 1; n <= total; n++) {
    files[`ppt/slides/slide${n}.xml`] = slide([shape(null, [para(run(n === 1 ? "first" : chunk))])]);
  }
  const slides = await extractOutline(pack(files));
  assert.equal(slides.length, total, "every slide keeps its place in the outline");
  assert.deepEqual(slides[0].paragraphs, ["first"]);
  assert.equal(slides[1].paragraphs.length, 1, "an early big part is within budget");
  assert.deepEqual(slides[total - 1].paragraphs, [], "a late big part is over budget and skipped");
});

test("tag-dense XML under the caps is bounded in time and memory, and the host is not blocked (review finding)", async () => {
  // The review's deck: '<b/>' repeated up to the part cap, in several slides. It used to take
  // 10 s and 2.2 GB because every element became an object.
  const dense = "<b/>".repeat(Math.floor((MAX_PART_BYTES - 1024) / 4));
  const n = 4;
  const ids = Array.from({ length: n }, (_, k) => k + 2);
  const files = {
    "ppt/presentation.xml": presentation(ids.map((i) => `rId${i}`)),
    "ppt/_rels/presentation.xml.rels": rels(ids.map((i) => [`rId${i}`, REL_SLIDE, `slides/slide${i - 1}.xml`])),
  };
  for (let i = 1; i <= n; i++) {
    files[`ppt/slides/slide${i}.xml`] = slide([shape("title", [para(run(`T${i}`))]), `<p:sp>${dense}</p:sp>`]);
  }
  const bytes = pack(files);
  let ticks = 0;
  const ticker = setInterval(() => ticks++, 5);
  const rss0 = process.memoryUsage().rss;
  const started = Date.now();
  const slides = await extractOutline(bytes);
  const ms = Date.now() - started;
  clearInterval(ticker);
  const grewMb = (process.memoryUsage().rss - rss0) / 1024 / 1024;
  assert.deepEqual(slides.map((s) => s.title), ["T1", "T2", "T3", "T4"]);
  assert.ok(ms < 3000, `took ${ms} ms`);
  assert.ok(grewMb < 200, `RSS grew ${grewMb.toFixed(0)} MB`);
  assert.ok(ticks >= 1, "timers ran while the outline was read");
});

test("unterminated comments, CDATA and quotes end the scan instead of backtracking", async () => {
  const bad = "<!--".repeat(100_000) + '<a:t x="' + "<![CDATA[".repeat(50_000);
  const bytes = pack({
    "ppt/presentation.xml": presentation(["rId2"]),
    "ppt/_rels/presentation.xml.rels": rels([["rId2", REL_SLIDE, "slides/slide1.xml"]]),
    "ppt/slides/slide1.xml": slide([shape("title", [para(run("Kept"))])]).replace("</p:spTree>", bad + "</p:spTree>"),
  });
  const started = Date.now();
  const [s] = await extractOutline(bytes);
  assert.ok(Date.now() - started < 2000);
  assert.equal(s.title, "Kept");
});

test("a slide target named like an Object.prototype member reads as a missing slide", async () => {
  const bytes = pack({
    "ppt/presentation.xml": presentation(["rId1", "rId2", "rId3"]),
    "ppt/_rels/presentation.xml.rels": rels([
      ["rId1", REL_SLIDE, "/constructor"],
      ["rId2", REL_SLIDE, "/toString"],
      ["rId3", REL_SLIDE, "slides/slide1.xml"],
    ]),
    "ppt/slides/slide1.xml": slide([shape("title", [para(run("Real"))])]),
  });
  const slides = await extractOutline(bytes);
  assert.deepEqual(
    slides.map((s) => [s.index, s.title, s.paragraphs, s.notes]),
    [
      [1, "", [], ""],
      [2, "", [], ""],
      [3, "Real", [], ""],
    ],
  );
});
