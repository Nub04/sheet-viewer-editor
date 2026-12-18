"use strict";
// Tests for the Word "Edit text" host code (src/docx/edit.ts, built to dist/docxedit.js).
const test = require("node:test");
const assert = require("node:assert/strict");
const { unzipSync } = require("fflate");
const edit = require("../dist/docxedit.js");
const { run, para, buildDocx, documentOf, documentXml } = require("./docx-fixtures.js");

const BOLD = "<w:b/>";
const LINK_RPR = '<w:rStyle w:val="Hyperlink"/>';
const textsOf = async (bytes) => (await edit.listParas(bytes)).map((p) => p.text);

/** The hyperlink XML used by several fixtures. */
const link = (text) =>
  `<w:hyperlink r:id="rId9"><w:r><w:rPr>${LINK_RPR}</w:rPr><w:t xml:space="preserve">${text}</w:t></w:r></w:hyperlink>`;

/** A run holding a drawing whose text box contains `innerParagraph`. */
const textBoxRun = (innerParagraph) =>
  `<w:r><w:drawing><wp:inline><a:graphic><a:graphicData><wps:wsp><wps:txbx><w:txbxContent>${innerParagraph}` +
  "</w:txbxContent></wps:txbx></wps:wsp></a:graphicData></a:graphic></wp:inline></w:drawing></w:r>";

test("bold run outside the change stays byte-identical and the edit keeps the other runs", async () => {
  const bytes = buildDocx(para(run("Hello ") + run("brave", BOLD) + run(" world")));
  const out = await edit.applyEdits(bytes, { 0: "Hello brave earth" });
  assert.equal(documentOf(out), documentXml(para(run("Hello ") + run("brave", BOLD) + run(" earth"))));
});

test("editing inside a bold word keeps the bold formatting", async () => {
  const bytes = buildDocx(para(run("Hello ") + run("brave", BOLD) + run(" world")));
  const out = await edit.applyEdits(bytes, { 0: "Hello brove world" });
  assert.equal(documentOf(out), documentXml(para(run("Hello ") + run("brove", BOLD) + run(" world"))));
});

test("an insertion at a run boundary takes the formatting of the run before it", async () => {
  const bytes = buildDocx(para(run("Hello ", "<w:i/>") + run("world")));
  const out = await edit.applyEdits(bytes, { 0: "Hello X world" });
  assert.equal(documentOf(out), documentXml(para(run("Hello ", "<w:i/>") + run("X ", "<w:i/>") + run("world"))));
});

test("a paragraph inside a text box is listed on its own and edits leave the outer paragraph alone", async () => {
  const outer = para(run("Outside") + textBoxRun(para(run("Inside"))));
  const bytes = buildDocx(outer);
  const paras = await edit.listParas(bytes);
  assert.deepEqual(
    paras.map((p) => [p.i, p.text, p.lock]),
    [
      [0, "Outside", false],
      [1, "Inside", false],
    ],
  );
  const inner = await edit.applyEdits(bytes, { 1: "Changed" });
  assert.equal(documentOf(inner), documentXml(outer.replace(run("Inside"), run("Changed"))));
  const both = await edit.applyEdits(bytes, { 0: "Outside!", 1: "Changed" });
  assert.equal(documentOf(both), documentXml(outer.replace(run("Outside"), run("Outside") + run("!")).replace(run("Inside"), run("Changed"))));
});

test("mc:AlternateContent: the fallback is not listed and its bytes are kept when saving", async () => {
  const choice = `<mc:Choice Requires="wps">${textBoxRun(para(run("Shape text")))}</mc:Choice>`;
  const fallback = `<mc:Fallback><w:pict>${para(run("Shape text"))}</w:pict></mc:Fallback>`;
  const shape = `<mc:AlternateContent>${choice}${fallback}</mc:AlternateContent>`;
  const bytes = buildDocx(para(run("Before ") + shape) + para(run("After")));

  assert.deepEqual(await textsOf(bytes), ["Before ", "Shape text", "After"]);
  const saved = await edit.applyEdits(bytes, { 1: "Shape changed" });
  assert.ok(documentOf(saved).includes(fallback), "the fallback must be byte-identical");
  assert.deepEqual(await textsOf(saved), ["Before ", "Shape changed", "After"]);
});

test("hyperlink text is edited in place and keeps the hyperlink", async () => {
  const bytes = buildDocx(para(run("Go ") + link("click here") + run(" for info")));
  const out = await edit.applyEdits(bytes, { 0: "Go click there for info" });
  assert.equal(documentOf(out), documentXml(para(run("Go ") + link("click there") + run(" for info"))));
});

// Boundary rule: an insertion right after a run goes after that run, so text
// typed at the end of a link stays in the link and copies the link's formatting.
test("text typed right after a hyperlink joins the link, with the link's formatting", async () => {
  const bytes = buildDocx(para(run("Go ") + link("click here") + run(" for info")));
  const out = await edit.applyEdits(bytes, { 0: "Go click here!! for info" });
  const inLink = `<w:hyperlink r:id="rId9"><w:r><w:rPr>${LINK_RPR}</w:rPr><w:t xml:space="preserve">click here</w:t></w:r>${run("!!", LINK_RPR)}</w:hyperlink>`;
  assert.equal(documentOf(out), documentXml(para(run("Go ") + inLink + run(" for info"))));
});

test("tracked insertions are visible and edited in place; tracked deletions are invisible and untouched", async () => {
  const del = '<w:del w:id="1" w:author="Ann"><w:r><w:delText>old</w:delText></w:r></w:del>';
  const ins = '<w:ins w:id="2" w:author="Ann"><w:r><w:t xml:space="preserve">new</w:t></w:r></w:ins>';
  const bytes = buildDocx(para(run("Keep ") + del + ins + run(" end")));

  assert.deepEqual(await textsOf(bytes), ["Keep new end"]);
  const grown = documentOf(await edit.applyEdits(bytes, { 0: "Keep newer end" }));
  assert.ok(grown.includes(del), "the tracked deletion must be byte-identical");
  assert.equal(
    grown,
    documentXml(
      para(
        run("Keep ") +
          del +
          '<w:ins w:id="2" w:author="Ann"><w:r><w:t xml:space="preserve">new</w:t></w:r>' +
          run("er") +
          "</w:ins>" +
          run(" end"),
      ),
    ),
  );

  const removed = await edit.applyEdits(bytes, { 0: "Keep  end" });
  assert.deepEqual(await textsOf(removed), ["Keep  end"]);
  assert.ok(documentOf(removed).includes(del));
});

test("a paragraph whose only text is a tracked deletion shows no text and accepts new text", async () => {
  const bytes = buildDocx(para('<w:del w:id="3"><w:r><w:t>gone</w:t></w:r></w:del>'));
  const [p] = await edit.listParas(bytes);
  assert.deepEqual([p.text, p.lock], ["", false]);
  const out = documentOf(await edit.applyEdits(bytes, { 0: "New" }));
  assert.ok(out.includes('<w:del w:id="3"><w:r><w:t>gone</w:t></w:r></w:del>'));
  assert.deepEqual(await textsOf(await edit.applyEdits(bytes, { 0: "New" })), ["New"]);
});

test("a paragraph nested inside a tracked deletion is listed as locked", async () => {
  // Not something Word writes, but the lock must still hold if it appears.
  const bytes = buildDocx('<w:del w:id="4"><w:p><w:r><w:t>gone</w:t></w:r></w:p></w:del>');
  const [p] = await edit.listParas(bytes);
  assert.equal(p.lock, true);
  assert.match(p.reason, /tracked deletion/);
});

test("field codes lock the paragraph and saving it is refused", async () => {
  const field =
    '<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve"> PAGE </w:instrText></w:r>' +
    '<w:r><w:fldChar w:fldCharType="separate"/></w:r>' +
    run("1") +
    '<w:r><w:fldChar w:fldCharType="end"/></w:r>';
  const bytes = buildDocx(para(run("Page ") + field) + para('<w:fldSimple w:instr=" DATE "><w:r><w:t>2026</w:t></w:r></w:fldSimple>'));
  const paras = await edit.listParas(bytes);
  assert.equal(paras[0].lock, true);
  assert.match(paras[0].reason, /field/);
  assert.equal(paras[1].lock, true);
  assert.match(paras[1].reason, /field/);
  await assert.rejects(edit.applyEdits(bytes, { 0: "Page 2" }), /can't be edited/);
});

test("tabs and line breaks round-trip and an edit keeps them", async () => {
  const original = para('<w:r><w:t>A</w:t><w:tab/><w:t>B</w:t><w:br/><w:t>C</w:t></w:r>');
  const bytes = buildDocx(original);
  assert.deepEqual(await textsOf(bytes), ["A\tB\nC"]);
  const out = await edit.applyEdits(bytes, { 0: "A\tBX\nC" });
  assert.equal(
    documentOf(out),
    documentXml(
      para(
        '<w:r><w:t xml:space="preserve">A</w:t><w:tab/><w:t xml:space="preserve">BX</w:t><w:br/><w:t xml:space="preserve">C</w:t></w:r>',
      ),
    ),
  );
});

test("a page break mixed with text locks the paragraph instead of losing the break", async () => {
  const bytes = buildDocx(para(run("x") + '<w:r><w:t>y</w:t><w:br w:type="page"/></w:r>'));
  const [p] = await edit.listParas(bytes);
  assert.equal(p.lock, true);
  assert.match(p.reason, /shares a run/);
});

test("leading and trailing spaces are preserved", async () => {
  const bytes = buildDocx(para(run("  padded  ")));
  const out = await edit.applyEdits(bytes, { 0: "   padded   " });
  assert.deepEqual(await textsOf(out), ["   padded   "]);
  assert.ok(documentOf(out).includes('<w:t xml:space="preserve">   padded   </w:t>'));
});

test("XML special characters and numeric references are escaped and decoded", async () => {
  const bytes = buildDocx(
    para('<w:r><w:t>R&amp;D &lt;tag&gt; &amp; "q"</w:t></w:r>') + para("<w:r><w:t>it&#x2019;s &#8212; fine</w:t></w:r>"),
  );
  assert.deepEqual(await textsOf(bytes), ['R&D <tag> & "q"', "it’s — fine"]);
  const out = await edit.applyEdits(bytes, { 0: 'R&D <tag> & "q" <ok>&' });
  assert.deepEqual(await textsOf(out), ['R&D <tag> & "q" <ok>&', "it’s — fine"]);
  assert.ok(documentOf(out).includes("&lt;ok&gt;&amp;"));
});

test("illegal control characters are dropped and CRLF becomes a line break", async () => {
  const bytes = buildDocx(para(run("a")));
  const out = await edit.applyEdits(bytes, { 0: "a\r\nb\u000Bc" });
  assert.deepEqual(await textsOf(out), ["a\nbc"]);
  assert.ok(documentOf(out).includes("<w:br/>"));
});

test("empty paragraphs (with and without properties) accept text", async () => {
  const bytes = buildDocx(para("", '<w:pStyle w:val="Heading1"/>') + "<w:p/>");
  const paras = await edit.listParas(bytes);
  assert.deepEqual(
    paras.map((p) => [p.text, p.style]),
    [
      ["", "Heading1"],
      ["", ""],
    ],
  );
  const out = await edit.applyEdits(bytes, { 0: "Title", 1: "Body" });
  assert.deepEqual(await textsOf(out), ["Title", "Body"]);
  const xml = documentOf(out);
  assert.ok(xml.includes('<w:pPr><w:pStyle w:val="Heading1"/></w:pPr><w:r><w:t xml:space="preserve">Title</w:t></w:r></w:p>'));
  assert.ok(xml.includes('<w:p><w:r><w:t xml:space="preserve">Body</w:t></w:r></w:p>'));
});

test("a picture-only paragraph is listed as locked with a reason", async () => {
  const picture = `<w:r><w:drawing><wp:inline><a:graphic/></wp:inline></w:drawing></w:r>`;
  const bytes = buildDocx(para(picture));
  const [p] = await edit.listParas(bytes);
  assert.equal(p.lock, true);
  assert.match(p.reason, /picture/);
  await assert.rejects(edit.applyEdits(bytes, { 0: "Caption" }), /can't be edited/);
});

test("untouched zip entries keep their bytes and only word/document.xml changes", async () => {
  const media = new Uint8Array(Array.from({ length: 4096 }, (_, i) => (i * 97) & 0xff));
  const bytes = buildDocx(para(run("Text")), {
    "word/media/image1.png": media,
    "docProps/core.xml": "<cp:coreProperties>kept</cp:coreProperties>",
  });
  const out = await edit.applyEdits(bytes, { 0: "Changed" });
  const before = unzipSync(bytes);
  const after = unzipSync(out);
  assert.deepEqual(Object.keys(after).sort(), Object.keys(before).sort());
  for (const name of Object.keys(before)) {
    if (name === "word/document.xml") {
      assert.notDeepEqual(after[name], before[name]);
    } else {
      assert.deepEqual(after[name], before[name], `${name} changed`);
    }
  }
});

test("saving with no changes returns the original bytes", async () => {
  const bytes = buildDocx(para(run("Same")));
  const out = await edit.applyEdits(bytes, { 0: "Same" });
  assert.equal(out, bytes);
});

test("an edit for a paragraph index that does not exist is refused", async () => {
  const bytes = buildDocx(para(run("One")));
  await assert.rejects(edit.applyEdits(bytes, { 5: "x" }), /does not exist/);
  await assert.rejects(edit.applyEdits(bytes, { "-1": "x" }), /does not exist/);
  await assert.rejects(edit.applyEdits(bytes, { 0: 42 }), /not text/);
});

test("a file without word/document.xml is refused", async () => {
  const { zipSync, strToU8 } = require("fflate");
  const bytes = zipSync({ "other.txt": strToU8("x") });
  await assert.rejects(edit.listParas(bytes), /not a Word document/);
});

test("the document digest changes when the bytes change", () => {
  const a = buildDocx(para(run("one")));
  const b = buildDocx(para(run("two")));
  assert.equal(edit.documentDigest(a), edit.documentDigest(a));
  assert.notEqual(edit.documentDigest(a), edit.documentDigest(b));
});

test("several paragraphs can be edited in one save and indices agree with the listing", async () => {
  const body =
    para(run("First ") + run("bold", BOLD)) +
    para(run("Second") + textBoxRun(para(run("Nested")))) +
    para("") +
    para(run("Fourth"));
  const bytes = buildDocx(body);
  assert.deepEqual(await textsOf(bytes), ["First bold", "Second", "Nested", "", "Fourth"]);
  const out = await edit.applyEdits(bytes, { 0: "First plain", 2: "Inner", 4: "Last" });
  assert.deepEqual(await textsOf(out), ["First plain", "Second", "Inner", "", "Last"]);
});

// Every unlocked paragraph of this document is edited with an insertion, a
// deletion and a replacement at every offset. The listing after each save must
// show exactly the intended text, every other paragraph unchanged, and the
// same paragraph count and lock state.
test("round trip: insert, delete and replace at every offset of every paragraph", async () => {
  const fallback = `<mc:Fallback><w:pict>${para(run("Shape text"))}</w:pict></mc:Fallback>`;
  const shape = `<mc:AlternateContent><mc:Choice Requires="wps">${textBoxRun(para(run("Shape text")))}</mc:Choice>${fallback}</mc:AlternateContent>`;
  const body = [
    para(run("Plain ") + run("bold", BOLD) + run(" tail")),
    para(run("Go ") + link("click here") + run(" for info")),
    para('<w:r><w:t>A</w:t><w:tab/><w:t>B</w:t><w:br/><w:t>C</w:t></w:r>'),
    para(run("R&D & <x>") + '<w:ins w:id="2" w:author="A"><w:r><w:t>new</w:t></w:r></w:ins>' + run(" end")),
    para(run("Outside ") + shape),
    para('<w:r><w:t>Tail </w:t></w:r><w:r><w:fldChar w:fldCharType="begin"/></w:r>'),
  ].join("");
  const bytes = buildDocx(body);
  const originals = await edit.listParas(bytes);
  const originalTexts = originals.map((p) => p.text);
  const fallbackBytes = fallback;

  const replacements = ["Z", "Ω", "\t"];
  let checks = 0;
  for (const p of originals) {
    if (p.lock) continue;
    const text = p.text;
    const variants = [];
    for (let k = 0; k <= text.length; k++) {
      for (const s of replacements) variants.push(text.slice(0, k) + s + text.slice(k));
      if (k < text.length) {
        variants.push(text.slice(0, k) + text.slice(k + 1));
        for (const s of replacements) variants.push(text.slice(0, k) + s + text.slice(k + 1));
      }
    }
    for (const next of variants) {
      const out = await edit.applyEdits(bytes, { [p.i]: next });
      const after = await edit.listParas(out);
      assert.equal(after.length, originals.length, `paragraph count after editing ${p.i} to ${JSON.stringify(next)}`);
      assert.deepEqual(
        after.map((q) => q.text),
        originalTexts.map((t, i) => (i === p.i ? next : t)),
        `texts after editing paragraph ${p.i} to ${JSON.stringify(next)}`,
      );
      assert.deepEqual(after.map((q) => q.lock), originals.map((q) => q.lock));
      assert.ok(documentOf(out).includes(fallbackBytes), "fallback bytes must survive every edit");
      checks++;
    }
  }
  assert.ok(checks > 100, `expected many round-trip checks, ran ${checks}`);
});

// ---------------------------------------------------------------------------
// Regression tests for the verifier findings.
// ---------------------------------------------------------------------------

const DRAWING = '<w:r><w:drawing><wp:inline/></w:drawing></w:r>';
const FOOTNOTE_REF = '<w:r><w:footnoteReference w:id="1"/></w:r>';
const DELETION = '<w:del w:id="7" w:author="Ann"><w:r><w:delText>old</w:delText></w:r></w:del>';

test("an edit that spans a picture is refused, and edits on either side still work", async () => {
  const bytes = buildDocx(para(run("Before ") + DRAWING + run(" after")));
  await assert.rejects(edit.applyEdits(bytes, { 0: "Earlier later" }), /across a picture, equation, footnote mark, comment, bookmark or tracked deletion/);

  // Text on either side of the picture is edited in place, and the picture stays where it was.
  const before = documentOf(await edit.applyEdits(bytes, { 0: "Earlier  after" }));
  assert.equal(before, documentXml(para(run("Earlier ") + DRAWING + run(" after"))));
  const insideBefore = documentOf(await edit.applyEdits(bytes, { 0: "Before X after" }));
  assert.equal(insideBefore, documentXml(para(run("Before ") + run("X") + DRAWING + run(" after"))));
});

test("a footnote mark keeps its place when the text before or after it is edited", async () => {
  const bytes = buildDocx(para(run("The claim") + FOOTNOTE_REF + run(" is wrong here.")));
  await assert.rejects(edit.applyEdits(bytes, { 0: "The statement is incorrect." }), /can't be edited across/);
  const out = documentOf(await edit.applyEdits(bytes, { 0: "The claim is right here." }));
  assert.equal(out, documentXml(para(run("The claim") + FOOTNOTE_REF + run(" is right here."))));
});

test("a tracked deletion between edited words keeps its place at the edge of the change", async () => {
  const bytes = buildDocx(para(run("Hello ") + DELETION + run(" world")));
  const out = documentOf(await edit.applyEdits(bytes, { 0: "Hello  there world" }));
  // The change is entirely before the deletion's position, so the deletion still follows the text it followed.
  assert.ok(out.indexOf("Hello ") < out.indexOf(DELETION) && out.indexOf(DELETION) < out.indexOf(" world"));
});

test("fuzz: edits never move a footnote mark away from its text, and crossing edits are refused", async () => {
  const bytes = buildDocx(para(run("Alpha ") + FOOTNOTE_REF + run(" beta gamma")));
  const [p] = await edit.listParas(bytes);
  assert.equal(p.text, "Alpha  beta gamma");
  const MARK_AT = 6;
  let accepted = 0;
  let refused = 0;
  for (let from = 0; from <= p.text.length; from++) {
    for (let to = from; to <= p.text.length; to++) {
      for (const middle of ["", "X", "xyz"]) {
        const next = p.text.slice(0, from) + middle + p.text.slice(to);
        let out;
        try {
          out = documentOf(await edit.applyEdits(bytes, { 0: next }));
        } catch (err) {
          refused++;
          assert.match(err.message, /can't be edited across/);
          continue;
        }
        accepted++;
        const markAt = out.indexOf("<w:footnoteReference");
        const before = textBeforeXml(out.slice(0, markAt));
        const after = textBeforeXml(out.slice(markAt));
        // An accepted edit lies wholly before or wholly after the mark.
        assert.ok(
          before === p.text.slice(0, MARK_AT) || after === p.text.slice(MARK_AT),
          `edit ${from}-${to} ${JSON.stringify(middle)} moved the footnote mark`,
        );
        assert.equal(before + after, next);
      }
    }
  }
  assert.ok(accepted > 50 && refused > 20, `accepted ${accepted}, refused ${refused}`);
});

/** The text of the w:t elements in an XML fragment, in order. */
function textBeforeXml(fragment) {
  return [...fragment.matchAll(/<w:t(?: [^>]*)?>([^<]*)<\/w:t>|<w:tab\/>/g)].map((m) => (m[0] === "<w:tab/>" ? "\t" : m[1])).join("");
}

test("a symbol, special hyphen or positional tab in the paragraph locks it with a reason", async () => {
  for (const glyph of [
    '<w:sym w:font="Wingdings" w:char="F0E0"/>',
    "<w:noBreakHyphen/>",
    "<w:softHyphen/>",
    "<w:ptab w:relativeTo=\"margin\" w:alignment=\"right\" w:leader=\"none\"/>",
  ]) {
    const bytes = buildDocx(para(run("Foo") + `<w:r>${glyph}</w:r>` + run("bar")));
    const [p] = await edit.listParas(bytes);
    assert.equal(p.lock, true, glyph);
    assert.match(p.reason, /symbol, special hyphen or positional tab/);
    await assert.rejects(edit.applyEdits(bytes, { 0: "Foobaz" }), /can't be edited because/);
  }
});

test("a line break with settings such as clear locks the paragraph, so the setting is not lost", async () => {
  const bytes = buildDocx(para('<w:r><w:t>a</w:t><w:br w:clear="all"/><w:t>b</w:t></w:r>'));
  const [p] = await edit.listParas(bytes);
  assert.deepEqual([p.text, p.lock], ["a\nb", true]);
  assert.match(p.reason, /line break with settings/);
  await assert.rejects(edit.applyEdits(bytes, { 0: "a\nX" }), /can't be edited because/);
});

test("text with XML markup (CDATA) locks the paragraph even when the text is empty", async () => {
  const bytes = buildDocx(para("<w:r><w:t><![CDATA[a<b]]></w:t></w:r>"));
  const [p] = await edit.listParas(bytes);
  assert.equal(p.lock, true);
  assert.match(p.reason, /XML markup/);
  await assert.rejects(edit.applyEdits(bytes, { 0: "X" }), /can't be edited because/);
});

test("a literal carriage return in text locks the paragraph instead of turning into a line break", async () => {
  const bytes = buildDocx(para('<w:r><w:t>a&#13;b</w:t></w:r>'));
  const [p] = await edit.listParas(bytes);
  assert.equal(p.lock, true);
  assert.match(p.reason, /carriage return/);
  await assert.rejects(edit.applyEdits(bytes, { 0: "a\nbc" }), /can't be edited because/);
});

test("every paragraph inside a field result is locked, and the paragraph after the field is editable", async () => {
  const begin = '<w:r><w:fldChar w:fldCharType="begin"/></w:r>';
  const instr = '<w:r><w:instrText xml:space="preserve"> DATE </w:instrText></w:r>';
  const separate = '<w:r><w:fldChar w:fldCharType="separate"/></w:r>';
  const end = '<w:r><w:fldChar w:fldCharType="end"/></w:r>';
  const bytes = buildDocx(
    para(begin + instr + separate + run("first")) + para(run("middle result")) + para(run("last") + end) + para(run("after")),
  );
  const paras = await edit.listParas(bytes);
  assert.deepEqual(
    paras.map((p) => p.lock),
    [true, true, true, false],
  );
  assert.match(paras[1].reason, /field/);
  await assert.rejects(edit.applyEdits(bytes, { 1: "changed result" }), /can't be edited because/);
  assert.deepEqual(await textsOf(await edit.applyEdits(bytes, { 3: "after!" })), ["first", "middle result", "last", "after!"]);
});

test("only the first mc:Choice of an mc:AlternateContent is listed; the other choices and the fallback are kept", async () => {
  const choiceA = `<mc:Choice Requires="wps">${textBoxRun(para(run("Second choice")))}</mc:Choice>`;
  const choiceB = `<mc:Choice Requires="wpg">${textBoxRun(para(run("Third choice")))}</mc:Choice>`;
  const fallback = `<mc:Fallback><w:pict>${para(run("Fallback text"))}</w:pict></mc:Fallback>`;
  const alternate = `<mc:AlternateContent>${choiceA}${choiceB}${fallback}</mc:AlternateContent>`;
  const bytes = buildDocx(para(run("Lead ") + alternate));
  assert.deepEqual(await textsOf(bytes), ["Lead ", "Second choice"]);
  const out = documentOf(await edit.applyEdits(bytes, { 1: "Second changed" }));
  assert.ok(out.includes(choiceB) && out.includes(fallback));
  assert.deepEqual(await textsOf(await edit.applyEdits(bytes, { 1: "Second changed" })), ["Lead ", "Second changed"]);
});

test("a save larger than the limits is refused before anything is changed", async () => {
  const xml = documentXml(para(run("x")) + para(run("y")));
  assert.throws(
    () => edit.applyParagraphEdits(xml, { 0: "a".repeat(edit.MAX_PARAGRAPH_CHARS + 1) }),
    /longer than/,
  );
  const big = "a".repeat(edit.MAX_PARAGRAPH_CHARS);
  const total = Math.floor(edit.MAX_EDITED_CHARS / edit.MAX_PARAGRAPH_CHARS) + 1;
  const manyEdits = Object.fromEntries(Array.from({ length: total }, (_, i) => [i, big]));
  assert.throws(() => edit.applyParagraphEdits(documentXml(para(run("x")).repeat(total)), manyEdits), /larger than/);
});

// ---------------------------------------------------------------------------
// Saving, undo and the failure paths, against a fake file.
// ---------------------------------------------------------------------------

/** A file in memory. A write fails for the first `failures` calls and leaves only `partial` bytes behind. */
function fakeFile(initial, { failures = 0, partial = 0 } = {}) {
  const state = { content: initial, writes: 0 };
  return {
    state,
    file: {
      read: async () => state.content,
      write: async (bytes) => {
        state.writes++;
        if (state.writes <= failures) {
          state.content = bytes.slice(0, partial);
          throw new Error("disk full");
        }
        state.content = bytes;
      },
    },
  };
}

const sameBytes = (a, b) => Buffer.compare(Buffer.from(a), Buffer.from(b)) === 0;

test("a successful save reports the previous bytes, and restoring them brings the original back", async () => {
  const original = buildDocx(para(run("Hello world")));
  const { state, file } = fakeFile(original);
  const result = await edit.saveParagraphEdits(file, { 0: "Hello there" }, edit.documentDigest(original));
  assert.equal(result.status, "saved");
  assert.ok(sameBytes(result.version.previous, original));
  assert.ok(!sameBytes(state.content, original));
  assert.equal(await edit.restoreVersion(file, result.version), "restored");
  assert.ok(sameBytes(state.content, original));
});

test("a save is refused when the file changed after it was listed", async () => {
  const original = buildDocx(para(run("Hello world")));
  const { state, file } = fakeFile(original);
  const listed = edit.documentDigest(original);
  state.content = buildDocx(para(run("Someone else")));
  const result = await edit.saveParagraphEdits(file, { 0: "Hello there" }, listed);
  assert.equal(result.status, "stale");
  assert.ok(sameBytes(state.content, buildDocx(para(run("Someone else")))));
});

test("a failed write puts the previous bytes back, and the save reports the failure", async () => {
  const original = buildDocx(para(run("Hello world")));
  const { state, file } = fakeFile(original, { failures: 1, partial: 100 });
  const result = await edit.saveParagraphEdits(file, { 0: "Hello there" }, edit.documentDigest(original));
  assert.equal(result.status, "failed");
  assert.match(result.message, /^disk full\. The previous contents were written back\.$/);
  assert.equal(result.version, undefined);
  assert.ok(sameBytes(state.content, original));
});

test("when the write and the restore both fail, the previous bytes stay in memory for a later restore", async () => {
  const original = buildDocx(para(run("Hello world")));
  const { state, file } = fakeFile(original, { failures: 2, partial: 100 });
  const result = await edit.saveParagraphEdits(file, { 0: "Hello there" }, edit.documentDigest(original));
  assert.equal(result.status, "failed");
  assert.match(result.message, /Restore previous version/);
  assert.equal(state.content.length, 100, "the file is left partly written");
  assert.ok(sameBytes(result.version.previous, original));
  // The file holds the start of the write-back, which the version recognises as our own partial write.
  assert.ok(sameBytes(state.content, original.slice(0, 100)));
  assert.equal(await edit.restoreVersion(file, result.version), "restored");
  assert.ok(sameBytes(state.content, original));
});

test("restoring a version refuses when the file changed after the save", async () => {
  const original = buildDocx(para(run("Hello world")));
  const { state, file } = fakeFile(original);
  const result = await edit.saveParagraphEdits(file, { 0: "Hello there" }, edit.documentDigest(original));
  const elsewhere = buildDocx(para(run("Changed by someone else")));
  state.content = elsewhere;
  assert.equal(await edit.restoreVersion(file, result.version), "changed");
  assert.ok(sameBytes(state.content, elsewhere));
});

test("a save with no change writes nothing", async () => {
  const original = buildDocx(para(run("Hello world")));
  const { state, file } = fakeFile(original);
  const result = await edit.saveParagraphEdits(file, { 0: "Hello world" }, edit.documentDigest(original));
  assert.equal(result.status, "unchanged");
  assert.equal(state.writes, 0);
});
