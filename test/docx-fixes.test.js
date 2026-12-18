"use strict";
// Regression tests for the verification findings on the Word "Edit text"
// feature: several edits in one paragraph, changes beside anchors, typed text
// in repeated blocks, and saves that land while the page reloads.
const test = require("node:test");
const assert = require("node:assert/strict");
const edit = require("../dist/docxedit.js");
const { run, para, buildDocx, documentOf } = require("./docx-fixtures.js");

/** The body of the first paragraph, without xml:space noise. */
const firstPara = (bytes) => {
  const xml = documentOf(bytes);
  return xml.slice(xml.indexOf("<w:p>"), xml.indexOf("</w:p>") + 6).replace(/ xml:space="preserve"/g, "");
};
const FN = '<w:r><w:rPr><w:rStyle w:val="FootnoteReference"/></w:rPr><w:footnoteReference w:id="1"/></w:r>';
const plainRun = (text, rPr = "") => `<w:r>${rPr ? `<w:rPr>${rPr}</w:rPr>` : ""}<w:t>${text}</w:t></w:r>`;

// ---------------------------------------------------------------------------
// Several edits in one paragraph.
// ---------------------------------------------------------------------------

test("two edits in one paragraph leave the formatted runs between them untouched", async () => {
  const bold = '<w:b/><w:color w:val="FF0000"/>';
  const bytes = buildDocx(para(run("Fix teh ") + run("IMPORTANT", bold) + run(" clause and ") + run("see", "<w:i/>") + run(" teh end")));
  const out = await edit.applyEdits(bytes, { 0: "Fix the IMPORTANT clause and see the end" });
  assert.equal(
    firstPara(out),
    "<w:p>" + plainRun("Fix the ") + plainRun("IMPORTANT", bold) + plainRun(" clause and ") + plainRun("see", "<w:i/>") + plainRun(" the end") + "</w:p>",
  );
});

test("a change in each of two formatted runs keeps each run's own formatting", async () => {
  // Word-authored case: 'quick' (bold) -> 'quack', 'brown' (italic) -> 'brawn'.
  const bytes = buildDocx(para(run("The ") + run("quick", "<w:b/>") + run(" ") + run("brown", "<w:i/>") + run(" fox")));
  const out = await edit.applyEdits(bytes, { 0: "The quack brawn fox" });
  assert.equal(firstPara(out), "<w:p>" + plainRun("The ") + plainRun("quack", "<w:b/>") + plainRun(" ") + plainRun("brawn", "<w:i/>") + plainRun(" fox") + "</w:p>");
});

test("several edits inside one run rewrite that run once", async () => {
  const bytes = buildDocx(para(run("one two three four five")));
  const out = await edit.applyEdits(bytes, { 0: "1 two 3 four 5" });
  assert.equal(firstPara(out), "<w:p>" + plainRun("1 two 3 four 5") + "</w:p>");
});

test("two edits on either side of a picture both apply, and the picture stays", async () => {
  const PIC = '<w:r><w:drawing><wp:inline><wp:extent cx="1" cy="1"/><wp:docPr id="1" name="P"/></wp:inline></w:drawing></w:r>';
  const bytes = buildDocx(para(run("Left teh side ") + PIC + run(" right teh side")));
  const out = await edit.applyEdits(bytes, { 0: "Left the side  right the side" });
  assert.equal(firstPara(out), "<w:p>" + plainRun("Left the side ") + PIC + plainRun(" right the side") + "</w:p>");
});

test("words replaced on both sides of a short formatted word keep that word's run", async () => {
  const bytes = buildDocx(para(run("aaaaaa ") + run("X", "<w:b/>") + run(" bbbbbb")));
  const out = await edit.applyEdits(bytes, { 0: "cccccc X dddddd" });
  assert.equal(firstPara(out), "<w:p>" + plainRun("cccccc ") + plainRun("X", "<w:b/>") + plainRun(" dddddd") + "</w:p>");
});

test("text inserted at the end of a run next to an edit in the following run keeps the first run's formatting", async () => {
  const bytes = buildDocx(para(run("Hello") + run(" world", "<w:b/>")));
  const out = await edit.applyEdits(bytes, { 0: "HelloXY kxrld" });
  assert.equal(firstPara(out), "<w:p>" + plainRun("Hello") + plainRun("XY") + plainRun(" kxrld", "<w:b/>") + "</w:p>");
});

test("text inserted before a footnote mark next to an edit after it stays before the mark", async () => {
  const bytes = buildDocx(para(run("Hello") + FN + run(" world", "<w:b/>")));
  const out = await edit.applyEdits(bytes, { 0: "HelloXY kxrld" });
  assert.equal(firstPara(out), "<w:p>" + plainRun("Hello") + plainRun("XY") + FN + plainRun(" kxrld", "<w:b/>") + "</w:p>");
});

test("many edits around a formatted run (well over a hundred characters changed) keep it", async () => {
  const words = (prefix) => Array.from({ length: 12 }, (_, i) => `${prefix}${String(i).padStart(2, "0")}xyzw`).join(" ");
  const left = words("left");
  const right = words("rite");
  const bytes = buildDocx(para(run(left + " ") + run("KEEP", "<w:i/>") + run(" " + right)));
  const newLeft = words("LEFT");
  const newRight = words("RITE");
  const out = await edit.applyEdits(bytes, { 0: `${newLeft} KEEP ${newRight}` });
  assert.equal(firstPara(out), "<w:p>" + plainRun(newLeft + " ") + plainRun("KEEP", "<w:i/>") + plainRun(" " + newRight) + "</w:p>");
});

test("a retyped phrase still counts as one change, so it is refused across an anchor", async () => {
  const bytes = buildDocx(para(run("See ") + '<w:bookmarkStart w:id="1" w:name="_Ref1"/>' + run("Figure 1") + '<w:bookmarkEnd w:id="1"/>' + run(" here")));
  await assert.rejects(edit.applyEdits(bytes, { 0: "Check Table 2 here" }), /can't be edited across/);
});

test("surrogate pairs are never split between hunks", async () => {
  const bytes = buildDocx(para(run("a😀b c😀d")));
  const out = await edit.applyEdits(bytes, { 0: "a😃b c😃d" });
  assert.deepEqual((await edit.listParas(out)).map((p) => p.text), ["a😃b c😃d"]);
});

test("a long paragraph retyped almost entirely is planned quickly as one change", async () => {
  let text = "";
  for (let i = 0; text.length < 90_000; i++) text += `word${i % 97} `;
  const bytes = buildDocx(para(run(text.slice(0, 45_000), "<w:b/>") + run(text.slice(45_000))));
  const next = text.split("").reverse().join("");
  const started = process.hrtime.bigint();
  const out = await edit.applyEdits(bytes, { 0: next });
  const ms = Number(process.hrtime.bigint() - started) / 1e6;
  assert.equal((await edit.listParas(out))[0].text, next);
  assert.ok(ms < 1000, `took ${ms} ms`);
});

// ---------------------------------------------------------------------------
// Changes beside an anchor go to the text before it, whatever the typed text starts with.
// ---------------------------------------------------------------------------


test("text appended right after a footnote's text goes before the mark, whether or not it starts with the next character", async () => {
  const bytes = buildDocx(para(run("Claim here") + FN + run(" continues.")));
  for (const typed of [" and more", "X and more"]) {
    const out = await edit.applyEdits(bytes, { 0: `Claim here${typed} continues.` });
    const xml = firstPara(out);
    assert.ok(xml.indexOf(typed) < xml.indexOf("footnoteReference"), `${JSON.stringify(typed)} lands before the footnote mark: ${xml}`);
    assert.equal((await edit.listParas(out))[0].text, `Claim here${typed} continues.`);
  }
});

test("text appended to a bookmarked word is treated the same whether or not it starts with the next character", async () => {
  const start = '<w:bookmarkStart w:id="0" w:name="mark"/>';
  const end = '<w:bookmarkEnd w:id="0"/>';
  const bytes = buildDocx(para(run("A ") + start + run("marked") + end + run(" text follows.")));
  const where = [];
  for (const typed of [" text", "X text"]) {
    const xml = firstPara(await edit.applyEdits(bytes, { 0: `A marked${typed} text follows.` }));
    where.push(xml.indexOf(typed) < xml.indexOf("bookmarkEnd"));
  }
  assert.equal(where[0], where[1], "both land on the same side of the bookmark end");
});

test("a letter typed at a picture whose next text starts with that letter goes before the picture", async () => {
  const PIC = '<w:r><w:drawing><wp:inline><wp:extent cx="1" cy="1"/><wp:docPr id="1" name="P"/></wp:inline></w:drawing></w:r>';
  const bytes = buildDocx(para(run("ab") + PIC + run("ac")));
  const out = await edit.applyEdits(bytes, { 0: "abaac" });
  const xml = firstPara(out);
  assert.equal(xml, "<w:p>" + plainRun("ab") + plainRun("a") + PIC + plainRun("ac") + "</w:p>");
});

test("without an anchor nearby, a change is not moved", async () => {
  const bytes = buildDocx(para(run("aaa bbb")));
  const out = await edit.applyEdits(bytes, { 0: "aaaa bbb" });
  assert.equal(firstPara(out), "<w:p>" + plainRun("aaaa bbb") + "</w:p>");
});

// ---------------------------------------------------------------------------
// Typed text in repeated blocks, and saves that land during a reload.
// ---------------------------------------------------------------------------

const listed = (texts, ids) => texts.map((text, i) => ({ i, text, lock: false, ...(ids ? { id: ids[i] } : {}) }));
const SIGNATURES = ["Signed:", "", "Date:", "Signed:", "", "Date:"];

test("typed text in a repeated block is never placed by context after the file changed", () => {
  const before = listed(SIGNATURES);
  const typed = edit.typedEdit(before, 1, "John Smith");
  assert.equal(typed.unique, false);
  // A colleague filled the first block: the second block now matches the context uniquely, but it is not where the user typed.
  const after = listed(["Signed:", "Jane Doe", "Date:", "Signed:", "", "Date:"]);
  const result = edit.carryEdits([typed], after, false);
  assert.equal(result.placed.size, 0);
  assert.deepEqual(result.unplaced, [typed]);
});

test("uniqueness is judged against the listing the edit was typed in", () => {
  const before = listed(["Signed:", "", "Date:", "Notes", "", "End"]);
  const typed = edit.typedEdit(before, 1, "John Smith");
  assert.equal(typed.unique, true);
  const after = listed(["Title", "Signed:", "", "Date:", "Notes", "", "End"]);
  assert.deepEqual([...edit.carryEdits([typed], after, false).placed], [[2, "John Smith"]]);
});

test("a stored draft without the uniqueness flag (an older draft) is not placed by context", () => {
  const before = listed(["Dear Sir,", "", "Regards"]);
  const { unique, ...old } = edit.typedEdit(before, 1, "Thanks");
  const draft = edit.readDraft({ digest: "d1", edits: [old], stray: [] });
  const result = edit.carryDraft(draft, listed(["MEMO", "Dear Sir,", "", "Regards"]), "d2");
  assert.equal(result.placed.size, 0);
  assert.equal(result.unplaced.length, 1);
});

test("a Word paragraph id places typed text in its own paragraph, even in a repeated block", () => {
  const ids = ["1A", "1B", "1C", "2A", "2B", "2C"];
  const before = listed(SIGNATURES, ids);
  const typed = edit.typedEdit(before, 4, "John Smith"); // the second signature line
  assert.equal(typed.id, "2B");
  // A colleague filled the first block and added a heading.
  const after = listed(["Heading", "Signed:", "Jane Doe", "Date:", "Signed:", "", "Date:"], ["00", ...ids]);
  assert.deepEqual([...edit.carryEdits([typed], after, false).placed], [[5, "John Smith"]]);
  // If the colleague filled that very line, the id finds it and the changed text keeps it unplaced: no fallback elsewhere.
  const filled = listed(["Signed:", "", "Date:", "Signed:", "Jane Doe", "Date:"], ids);
  const result = edit.carryEdits([typed], filled, false);
  assert.equal(result.placed.size, 0);
  assert.equal(result.unplaced.length, 1);
});

test("the listing carries Word's paragraph ids", async () => {
  const W14 = 'xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml"';
  const bytes = buildDocx(`<w:p w14:paraId="1A2B3C4D" ${W14}>${run("One")}</w:p>` + para(run("Two")));
  const paras = await edit.listParas(bytes);
  assert.equal(paras[0].id, "1A2B3C4D");
  assert.equal(paras[1].id, undefined);
});

test("after a reload during a save that landed, the saved text is not carried again", () => {
  const before = listed(SIGNATURES);
  const typed = edit.typedEdit(before, 1, "John Smith");
  const draft = edit.readDraft(
    JSON.parse(JSON.stringify({ digest: "d1", edits: [typed], stray: [], posted: { digest: "d1", edits: { 1: "John Smith" } } })),
  );
  assert.ok(draft.posted, "the posted record survives the webview state");
  const saved = listed(["Signed:", "John Smith", "Date:", "Signed:", "", "Date:"]);
  const settled = edit.settlePosted(draft, saved, "d2");
  assert.deepEqual(settled.edits, []);
  assert.equal(settled.posted, undefined);
  const result = edit.carryDraft(settled, saved, "d2");
  assert.equal(result.placed.size, 0);
  assert.deepEqual(result.unplaced, []);
});

test("after a reload during a save that did not land, the typed text is kept", () => {
  const before = listed(["Intro", "", "End"]);
  const typed = edit.typedEdit(before, 1, "Body\r\ntext");
  const draft = { digest: "d1", edits: [typed], stray: [], posted: { digest: "d1", edits: { 1: "Body\r\ntext" } } };
  // Same file: the save never happened, so the edit goes back to its index.
  const same = edit.settlePosted(draft, before, "d1");
  assert.deepEqual([...edit.carryDraft(same, before, "d1").placed], [[1, "Body\r\ntext"]]);
  // A colleague's change instead of ours: the posted text is not in the file, so the edit is carried by context.
  const other = listed(["Title", "Intro", "", "End"]);
  const settled = edit.settlePosted(draft, other, "d3");
  assert.deepEqual([...edit.carryDraft(settled, other, "d3").placed], [[2, "Body\r\ntext"]]);
  // The host normalises line endings, and the check does too.
  const landed = listed(["Intro", "Body\ntext", "End"]);
  assert.deepEqual(edit.settlePosted(draft, landed, "d2").edits, []);
});
