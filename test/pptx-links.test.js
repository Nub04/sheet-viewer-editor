// Security review finding 1: a deck reached PowerPoint with no check for relationships to
// outside files, which PowerPoint fetches while it renders the slides (a network share or
// web address names the server it reaches). Such a deck is now shown as its slide text, with
// one notice, and never handed to PowerPoint; hyperlinks are allowed. The macro guard in
// export-slides.ps1 fails closed. Every deck is built here; PowerPoint is never started.
const { test, after } = require("node:test");
const assert = require("node:assert/strict");
const fs = require("fs");
const os = require("os");
const path = require("path");
const { zipSync, strToU8 } = require("fflate");
const lib = require(path.join(__dirname, "..", "dist", "powerpoint.js"));
const { writeFakes, withEnv, lines, recorder } = require("./pptx-fakes");

const posixOnly = process.platform === "win32" ? { skip: "uses a POSIX shell as the PowerShell stand-in" } : {};
const tmpRoot = fs.mkdtempSync(path.join(os.tmpdir(), "sve-links-test-"));
process.env.TMPDIR = tmpRoot; // the Windows-side work folder (os.tmpdir()/sve-pptx) lands here
after(() => fs.rmSync(tmpRoot, { recursive: true, force: true }));
const fakes = process.platform === "win32" ? {} : writeFakes(tmpRoot);
const scriptSource = path.join(__dirname, "..", "scripts", "export-slides.ps1");

const NOTICE = "This presentation links to outside files, so it is shown as text only.";
const PKG = "http://schemas.openxmlformats.org/package/2006/relationships";
const REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const P = "http://schemas.openxmlformats.org/presentationml/2006/main";
const A = "http://schemas.openxmlformats.org/drawingml/2006/main";
const HYPERLINK = `${REL}/hyperlink`;

// Outside addresses, all on reserved example names.
const SHARE_PICTURE = String.raw`\\files.example\share\logo.png`;
const WEB_VIDEO = "https://media.example/clip.mp4";
const SHARE_BOOK = "file://files.example/share/book.xlsx";

const relXml = (r) =>
  `<Relationship Id="${r.id}" Type="${r.type.includes("/") ? r.type : `${REL}/${r.type}`}" Target="${r.target}"${r.mode === undefined ? "" : ` TargetMode="${r.mode}"`}/>`;
const relsXml = (list) => `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Relationships xmlns="${PKG}">${list.map(relXml).join("")}</Relationships>`;

/** The parts of a one-slide deck, as text. Extra relationships go in the slide, layout, master or package. */
function deckParts({ slideRels = [], layoutRels = [], masterRels = [], rootRels = [], slideShapes = "" } = {}) {
  return {
    "[Content_Types].xml":
      '<?xml version="1.0" encoding="UTF-8"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' +
      '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/></Types>',
    "_rels/.rels": relsXml([{ id: "rId1", type: "officeDocument", target: "ppt/presentation.xml" }, ...rootRels]),
    "ppt/presentation.xml":
      `<p:presentation xmlns:p="${P}" xmlns:r="${REL}"><p:sldMasterIdLst><p:sldMasterId id="2147483648" r:id="rId2"/></p:sldMasterIdLst>` +
      '<p:sldIdLst><p:sldId id="256" r:id="rId1"/></p:sldIdLst></p:presentation>',
    "ppt/_rels/presentation.xml.rels": relsXml([
      { id: "rId1", type: "slide", target: "slides/slide1.xml" },
      { id: "rId2", type: "slideMaster", target: "slideMasters/slideMaster1.xml" },
    ]),
    "ppt/slides/slide1.xml":
      `<p:sld xmlns:p="${P}" xmlns:a="${A}" xmlns:r="${REL}"><p:cSld><p:spTree>` +
      '<p:sp><p:nvSpPr><p:cNvPr id="2" name="Title 1"/><p:cNvSpPr/><p:nvPr><p:ph type="title"/></p:nvPr></p:nvSpPr>' +
      `<p:txBody><a:bodyPr/><a:p><a:r><a:t>Quarterly plan</a:t></a:r></a:p></p:txBody></p:sp>${slideShapes}</p:spTree></p:cSld></p:sld>`,
    "ppt/slides/_rels/slide1.xml.rels": relsXml([{ id: "rId1", type: "slideLayout", target: "../slideLayouts/slideLayout1.xml" }, ...slideRels]),
    "ppt/slideLayouts/slideLayout1.xml": `<p:sldLayout xmlns:p="${P}"><p:cSld><p:spTree/></p:cSld></p:sldLayout>`,
    "ppt/slideLayouts/_rels/slideLayout1.xml.rels": relsXml([{ id: "rId1", type: "slideMaster", target: "../slideMasters/slideMaster1.xml" }, ...layoutRels]),
    "ppt/slideMasters/slideMaster1.xml": `<p:sldMaster xmlns:p="${P}"><p:cSld><p:spTree/></p:cSld></p:sldMaster>`,
    "ppt/slideMasters/_rels/slideMaster1.xml.rels": relsXml([{ id: "rId1", type: "slideLayout", target: "../slideLayouts/slideLayout1.xml" }, ...masterRels]),
  };
}
/** The parts as a zip; every deck built here has a zip layout with one reading (fix round 1, item 1). */
function pack(parts) {
  const bytes = zipSync(Object.fromEntries(Object.entries(parts).map(([k, v]) => [k, typeof v === "string" ? strToU8(v) : v])));
  assert.equal(lib.zipLayoutProblem(bytes), undefined);
  return bytes;
}
const deck = (opts) => pack(deckParts(opts));

/** A picture whose bytes PowerPoint would fetch through relationship `id`. */
const linkedPicture = (id) =>
  `<p:pic><p:nvPicPr><p:cNvPr id="3" name="Logo"/><p:cNvPicPr/><p:nvPr/></p:nvPicPr><p:blipFill><a:blip r:link="${id}"/></p:blipFill><p:spPr/></p:pic>`;
/** A text run with a click-through hyperlink on relationship `id`. */
const clickLink = (id) =>
  `<p:sp><p:nvSpPr><p:cNvPr id="4" name="Text 3"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:txBody><a:bodyPr/><a:p><a:r><a:rPr><a:hlinkClick r:id="${id}"/></a:rPr><a:t>Read more</a:t></a:r></a:p></p:txBody></p:sp>`;

const code = (bytes) => lib.checkPackage(bytes)?.code;

// ---------------------------------------------------------------------------- what is outside

test("a plain deck passes the check", () => {
  assert.equal(code(deck()), undefined);
});

test("an external picture keeps the deck from PowerPoint", () => {
  const bytes = deck({ slideRels: [{ id: "rId9", type: "image", target: SHARE_PICTURE, mode: "External" }], slideShapes: linkedPicture("rId9") });
  const err = lib.checkPackage(bytes);
  assert.equal(err?.code, "external-links");
  assert.equal(lib.describeExportError(err), "This presentation links to outside files");
  assert.equal(lib.outlineNotice(err), NOTICE);
});

test("external media (a linked video and its media part) keeps the deck from PowerPoint", () => {
  assert.equal(code(deck({ slideRels: [{ id: "rId9", type: "video", target: WEB_VIDEO, mode: "External" }] })), "external-links");
  const media = "http://schemas.microsoft.com/office/2007/relationships/media";
  assert.equal(code(deck({ slideRels: [{ id: "rId9", type: media, target: WEB_VIDEO, mode: "External" }] })), "external-links");
});

test("an external OLE object (a linked workbook) keeps the deck from PowerPoint", () => {
  assert.equal(code(deck({ slideRels: [{ id: "rId9", type: "oleObject", target: SHARE_BOOK, mode: "External" }] })), "external-links");
});

test("an external link in a slide layout or a slide master keeps the deck from PowerPoint", () => {
  const ext = [{ id: "rId9", type: "image", target: SHARE_PICTURE, mode: "External" }];
  assert.equal(code(deck({ layoutRels: ext })), "external-links");
  assert.equal(code(deck({ masterRels: ext })), "external-links");
});

test("an external link in the package's own relationships, or in a part outside ppt/, is found too", () => {
  assert.equal(code(deck({ rootRels: [{ id: "rId9", type: "image", target: SHARE_PICTURE, mode: "External" }] })), "external-links");
  const parts = deckParts();
  parts["customXml/item1.xml"] = "<x/>";
  parts["customXml/_rels/item1.xml.rels"] = relsXml([{ id: "rId1", type: "image", target: SHARE_PICTURE, mode: "External" }]);
  assert.equal(code(pack(parts)), "external-links");
});

test("a deck with only hyperlinks passes the check", () => {
  const bytes = deck({
    slideRels: [
      { id: "rId9", type: "hyperlink", target: "https://www.example.com/plan", mode: "External" },
      { id: "rId10", type: "http://purl.oclc.org/ooxml/officeDocument/relationships/hyperlink", target: "mailto:team@example.com", mode: "External" },
    ],
    slideShapes: clickLink("rId9"),
  });
  assert.equal(code(bytes), undefined);
});

test("only TargetMode left out or exactly Internal, with a target inside the package, counts as inside", () => {
  const image = (target, mode) => deck({ slideRels: [{ id: "rId9", type: "image", target, mode }] });
  // Inside.
  assert.equal(code(image("../media/image1.png")), undefined);
  assert.equal(code(image("/ppt/media/image1.png", "Internal")), undefined);
  // Any other spelling of the mode, decoded or not, is outside.
  for (const mode of ["external", " External", "Ext&#101;rnal", "EXTERNAL", "Internal ", "internal", "Linked"]) {
    assert.equal(code(image(SHARE_PICTURE, mode)), "external-links", `TargetMode="${mode}"`);
  }
  // A target that names a server or a scheme is outside whatever the mode says.
  for (const target of [SHARE_PICTURE, "//files.example/share/logo.png", "/\\files.example\\share\\logo.png", "https://files.example/logo.png", "file:logo.png", " \\\\files.example\\logo.png"]) {
    assert.equal(code(image(target)), "external-links", `Target="${target}"`);
    assert.equal(code(image(target, "Internal")), "external-links", `Target="${target}" Internal`);
  }
  // A hyperlink is only one of the two hyperlink types, spelled exactly.
  for (const type of [`${REL}/Hyperlink`, `${REL}/hyperlink `, "http://files.example/hyperlink"]) {
    assert.equal(code(deck({ slideRels: [{ id: "rId9", type, target: "https://www.example.com/", mode: "External" }] })), "external-links", type);
  }
});

// ---------------------------------------------------------------------------- hyperlinks used as something else

const outsideHyperlink = [{ id: "rId9", type: "hyperlink", target: "https://files.example/logo.png", mode: "External" }];

test("an outside hyperlink used by a picture, not clicked, keeps the deck from PowerPoint", () => {
  assert.equal(code(deck({ slideRels: outsideHyperlink, slideShapes: linkedPicture("rId9") })), "external-links");
  // Whatever prefix the relationships namespace has.
  const other = `<p:pic xmlns:zz="${REL}"><p:nvPicPr><p:cNvPr id="3" name="Logo"/><p:cNvPicPr/><p:nvPr/></p:nvPicPr><p:blipFill><a:blip zz:embed="rId9"/></p:blipFill><p:spPr/></p:pic>`;
  assert.equal(code(deck({ slideRels: outsideHyperlink, slideShapes: other })), "external-links");
});

test("an outside hyperlink used by hlinkClick or hlinkHover passes, and so does one no part uses", () => {
  assert.equal(code(deck({ slideRels: outsideHyperlink, slideShapes: clickLink("rId9") })), undefined);
  assert.equal(code(deck({ slideRels: outsideHyperlink, slideShapes: clickLink("rId9").replace("hlinkClick", "hlinkHover") })), undefined);
  assert.equal(code(deck({ slideRels: outsideHyperlink })), undefined);
  // A shape id that happens to read like the relationship id is not a use of it.
  assert.equal(code(deck({ slideRels: [{ ...outsideHyperlink[0], id: "3" }], slideShapes: clickLink("3") + linkedPicture("rId1").replace('r:link="rId1"', "") })), undefined);
});

test("a part with an outside hyperlink that is too large to read, or cut short, counts as linking to outside files", () => {
  const huge = `<p:sp><p:nvSpPr><p:cNvPr id="5" name="Text 4"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:txBody><a:bodyPr/><a:p><a:r><a:t>${"x".repeat(2_200_000)}</a:t></a:r></a:p></p:txBody></p:sp>`;
  assert.equal(code(deck({ slideRels: outsideHyperlink, slideShapes: clickLink("rId9") + huge })), "external-links");
  // The same large slide without an outside hyperlink is not read, and passes.
  assert.equal(code(deck({ slideShapes: huge })), undefined);
  const parts = deckParts({ slideRels: outsideHyperlink, slideShapes: clickLink("rId9") });
  parts["ppt/slides/slide1.xml"] = parts["ppt/slides/slide1.xml"].replace("</p:sld>", "");
  assert.equal(code(pack(parts)), "external-links");
});

// ---------------------------------------------------------------------------- read as PowerPoint reads

/** The deck with the slide's relationships part stored under another entry name, or with other bytes. */
function withSlideRels(entry, data) {
  const parts = deckParts();
  delete parts["ppt/slides/_rels/slide1.xml.rels"];
  parts[entry] = data;
  return pack(parts);
}
const externalSlideRels = () => relsXml([{ id: "rId1", type: "slideLayout", target: "../slideLayouts/slideLayout1.xml" }, { id: "rId9", type: "image", target: SHARE_PICTURE, mode: "External" }]);

test("part names are matched as the package format matches them: any case, percent-encoded, either slash", () => {
  for (const entry of ["PPT/Slides/_RELS/Slide1.xml.rels", "ppt/slides/%5Frels/slide1.xml.rels", "ppt\\slides\\_rels\\slide1.xml.rels", "/ppt/slides/_rels/slide1.xml.rels"]) {
    assert.equal(code(withSlideRels(entry, externalSlideRels())), "external-links", entry);
  }
});

/** The deck with its slide's relationships (holding an outside hyperlink the slide's picture uses) stored under `entry`. */
function hiddenHyperlink(entry) {
  const parts = deckParts({ slideShapes: linkedPicture("rId9") });
  delete parts["ppt/slides/_rels/slide1.xml.rels"];
  parts[entry] = relsXml([{ id: "rId1", type: "slideLayout", target: "../slideLayouts/slideLayout1.xml" }, ...outsideHyperlink]);
  return pack(parts);
}

test("a part name with a '.', '..' or empty segment is not read (fix round 1, item 2)", () => {
  // Each could name the slide's relationships part to PowerPoint and some other part to this check.
  for (const entry of [
    "./ppt/slides/_rels/slide1.xml.rels",
    "ppt//slides/_rels/slide1.xml.rels",
    "ppt/x/../slides/_rels/slide1.xml.rels",
    "ppt/slides/./_rels/slide1.xml.rels",
    "//ppt/slides/_rels/slide1.xml.rels",
    "ppt/slides/_rels/slide1.xml.rels/",
    "ppt/x/%2e%2e/slides/_rels/slide1.xml.rels",
    "ppt/x/%2E%2E%5Cslides/_rels/slide1.xml.rels",
    "ppt\\slides\\_rels\\.\\slide1.xml.rels",
  ]) {
    assert.equal(code(hiddenHyperlink(entry)), "invalid-package", entry);
  }
  // A folder entry with such a segment too.
  const parts = deckParts();
  parts["ppt/../"] = "";
  assert.equal(code(pack(parts)), "invalid-package");
  // One leading slash is how a part name is written, so it still names the part.
  assert.equal(code(hiddenHyperlink("/ppt/slides/_rels/slide1.xml.rels")), "external-links");
  assert.equal(code(hiddenHyperlink("ppt/slides/_rels/slide1.xml.rels")), "external-links");
});

test("part names also match when only a Unicode case mapping makes them equal", () => {
  // "\u017f" (long s) upper-cases to "S": a reader that compares names upper-cased puts these
  // relationships on ppt/slides/slide1.xml, whose picture uses the outside hyperlink.
  assert.equal(code(hiddenHyperlink("ppt/\u017flides/_rels/slide1.xml.rels")), "external-links");
});

test("a relationships part in UTF-16, with or without a byte order mark, is read", () => {
  const text = externalSlideRels().replace('encoding="UTF-8"', 'encoding="UTF-16"');
  const le = Buffer.from(text, "utf16le");
  assert.equal(code(withSlideRels("ppt/slides/_rels/slide1.xml.rels", new Uint8Array(Buffer.concat([Buffer.from([0xff, 0xfe]), le])))), "external-links");
  assert.equal(code(withSlideRels("ppt/slides/_rels/slide1.xml.rels", new Uint8Array(le))), "external-links");
  const be = Buffer.from(le).swap16();
  assert.equal(code(withSlideRels("ppt/slides/_rels/slide1.xml.rels", new Uint8Array(Buffer.concat([Buffer.from([0xfe, 0xff]), be])))), "external-links");
});

test("a package this check cannot read as PowerPoint does is not opened", () => {
  const unread = (bytes, why) => assert.equal(code(bytes), "invalid-package", why);
  // Two entries with one part name: this reader and PowerPoint might each take another.
  const twice = deckParts();
  twice["ppt/slides/_rels/Slide1.xml.rels"] = externalSlideRels();
  unread(pack(twice), "duplicate part name");
  // A part stored in pieces.
  const pieces = deckParts();
  pieces["ppt/slides/_rels/slide2.xml.rels/[0].piece"] = "<Relationships";
  pieces["ppt/slides/_rels/slide2.xml.rels/[1].last.piece"] = ` xmlns="${PKG}"/>`;
  unread(pack(pieces), "interleaved pieces");
  // Another encoding, or bytes that are not UTF-8.
  unread(withSlideRels("ppt/slides/_rels/slide1.xml.rels", externalSlideRels().replace('encoding="UTF-8"', 'encoding="ISO-8859-1"')), "declared encoding");
  unread(withSlideRels("ppt/slides/_rels/slide1.xml.rels", new Uint8Array([...strToU8(externalSlideRels().slice(0, 60)), 0xff, 0xfe, 0x41])), "bad UTF-8");
  // A document type declaration could define the word "External" as an entity.
  unread(withSlideRels("ppt/slides/_rels/slide1.xml.rels", externalSlideRels().replace("<Relationships", '<!DOCTYPE Relationships [<!ENTITY m "External">]><Relationships')), "DTD");
  // An attribute given twice.
  unread(withSlideRels("ppt/slides/_rels/slide1.xml.rels", externalSlideRels().replace('TargetMode="External"', 'TargetMode="External" TargetMode="Internal"')), "duplicate attribute");
  // XML that stops before its root element closes.
  unread(withSlideRels("ppt/slides/_rels/slide1.xml.rels", externalSlideRels().replace("</Relationships>", "")), "unclosed root");
  unread(withSlideRels("ppt/slides/_rels/slide1.xml.rels", externalSlideRels() + `<Relationships xmlns="${PKG}"/>`), "second root");
  unread(withSlideRels("ppt/slides/_rels/slide1.xml.rels", `<Other xmlns="${PKG}"/>`), "wrong root");
  // A relationships part too large to read.
  const big = relsXml(Array.from({ length: 20000 }, (_, i) => ({ id: `rId${i + 1}`, type: "image", target: `../media/image${i + 1}.png` })));
  assert.ok(big.length > lib.MAX_PART_BYTES);
  unread(withSlideRels("ppt/slides/_rels/slide1.xml.rels", big), "too large");
  // An unreadable zip.
  unread(new Uint8Array([0x50, 0x4b, 0x03, 0x04, 0, 0, 0, 0]), "zip header only");
});

test("an entry whose stated size cuts it before an external relationship is caught (fflate cuts it without an error)", () => {
  const text = externalSlideRels();
  const cut = text.indexOf('<Relationship Id="rId9"');
  const parts = deckParts();
  parts["ppt/slides/_rels/slide1.xml.rels"] = text;
  const bytes = new Uint8Array(pack(parts));
  // Set the uncompressed size of that entry, in its local header and its directory record, to `cut`.
  const view = new DataView(bytes.buffer);
  const name = strToU8("ppt/slides/_rels/slide1.xml.rels");
  const at = (sig, nameAt) => {
    for (let i = 0; i + nameAt + name.length <= bytes.length; i++) {
      if (view.getUint32(i, true) === sig && name.every((b, k) => bytes[i + nameAt + k] === b)) return i;
    }
    throw new Error("entry not found");
  };
  view.setUint32(at(0x04034b50, 30) + 22, cut, true);
  view.setUint32(at(0x02014b50, 46) + 24, cut, true);
  // What a reader sees now ends right before the external relationship, at a tag boundary.
  const { unzipSync, strFromU8 } = require("fflate");
  const seen = strFromU8(unzipSync(bytes)["ppt/slides/_rels/slide1.xml.rels"]);
  assert.equal(seen, text.slice(0, cut));
  assert.equal(code(bytes), "invalid-package");
});

// ---------------------------------------------------------------------------- the outline instead

test("the outline still reads a deck that is kept from PowerPoint", async () => {
  const bytes = deck({ slideRels: [{ id: "rId9", type: "image", target: SHARE_PICTURE, mode: "External" }], slideShapes: linkedPicture("rId9") });
  const slides = await lib.extractOutline(bytes);
  assert.equal(slides.length, 1);
  assert.equal(slides[0].title, "Quarterly plan");
});

test("DeckExport refuses an externally linked deck before PowerShell is started", posixOnly, async () => {
  const log = path.join(tmpRoot, "refused.log");
  await withEnv({ FAKE_LOG: log }, async () => {
    const job = new lib.DeckExport({
      bytes: deck({ slideRels: [{ id: "rId9", type: "oleObject", target: SHARE_BOOK, mode: "External" }] }),
      ext: "pptx",
      width: 1920,
      host: { kind: "win32", powershell: fakes.ok },
      scriptSource,
      onSlide: () => assert.fail("no slide is exported"),
    });
    await assert.rejects(job.run(), (err) => err.code === "external-links");
  });
  assert.deepEqual(lines(log), [], "PowerShell never ran");
});

let n = 0;
function newCache(fake) {
  return new lib.SlideCache({
    root: path.join(tmpRoot, `session-${++n}`),
    scriptSource,
    width: 1920,
    host: () => ({ kind: "win32", powershell: fakes[fake] }),
  });
}
const key = (s) => require("crypto").createHash("sha1").update(s).digest("hex");

test("the slide cache gives the outline and its notice for an externally linked deck, without PowerShell", posixOnly, async () => {
  const log = path.join(tmpRoot, "cache-refused.log");
  const bytes = deck({ layoutRels: [{ id: "rId9", type: "image", target: SHARE_PICTURE, mode: "External" }] });
  await withEnv({ FAKE_LOG: log }, async () => {
    const a = recorder();
    newCache("ok").open({ key: key("external"), ext: "pptx", force: false, read: async () => bytes }, a);
    assert.equal(await a.ended, "fail");
    const { err, outline } = a.events.at(-1);
    assert.equal(err.code, "external-links");
    assert.equal(lib.outlineNotice(err), NOTICE);
    const slides = await outline();
    assert.equal(slides[0].title, "Quarterly plan");
  });
  assert.deepEqual(lines(log), [], "PowerShell never ran");
});

test("a deck with only hyperlinks is still exported by PowerPoint", posixOnly, async () => {
  const log = path.join(tmpRoot, "hyperlinks.log");
  const bytes = deck({ slideRels: [{ id: "rId9", type: "hyperlink", target: "https://www.example.com/plan", mode: "External" }], slideShapes: clickLink("rId9") });
  await withEnv({ FAKE_LOG: log, FAKE_SLIDES: "1" }, async () => {
    const a = recorder();
    newCache("ok").open({ key: key("hyperlinks"), ext: "pptx", force: false, read: async () => bytes }, a);
    assert.equal(await a.ended, "done");
    assert.equal(a.slides().length, 1);
  });
  assert.deepEqual(lines(log), ["spawned"]);
});

// ---------------------------------------------------------------------------- macros

test("export-slides.ps1 opens a deck only once PowerPoint reports AutomationSecurity back as 3", () => {
  const text = fs.readFileSync(scriptSource, "utf8");
  const open = text.indexOf("$app.Presentations.Open(");
  assert.ok(open > 0);
  const before = text.slice(0, open);
  // The old guard set it only when the old value could be read, and went on when setting failed.
  assert.doesNotMatch(text, /if \(\$null -ne \$oldSecurity\) \{ try \{ \$app\.AutomationSecurity = 3 \} catch \{ \} \}/);
  const guard = before.slice(before.lastIndexOf("$app.AutomationSecurity = 3"));
  assert.ok(guard.length < before.length, "AutomationSecurity is set before the deck is opened");
  assert.match(guard, /-eq 3/, "and read back");
  assert.match(guard, /code = 'macro-guard'/);
  assert.match(guard, /throw 'handled'/, "a failed guard stops before Presentations.Open");
  // An unreadable old value is a failed guard too: it could not be put back afterwards.
  assert.match(before, /\$null -eq \$oldSecurity/);
});

test("a failed macro guard gives the outline with its reason", posixOnly, async () => {
  const a = recorder();
  newCache("macroGuard").open({ key: key("macro"), ext: "pptm", force: false, read: async () => deck() }, a);
  assert.equal(await a.ended, "fail");
  const { err, outline } = a.events.at(-1);
  assert.equal(err.code, "macro-guard");
  assert.equal(lib.describeExportError(err), "PowerPoint couldn't be set to keep macros off, so the deck wasn't opened");
  assert.equal(lib.outlineNotice(err), undefined);
  assert.equal((await outline())[0].title, "Quarterly plan");
});
