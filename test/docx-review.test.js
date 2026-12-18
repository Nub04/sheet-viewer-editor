"use strict";
// Regression tests for the next-pass review of the Word "Edit text" feature
// (src/docx/edit.ts, src/docx/draft.ts and src/docx/zip.ts, built to dist/docxedit.js).
const test = require("node:test");
const assert = require("node:assert/strict");
const { unzipSync, zipSync, strToU8, Zip, ZipDeflate, ZipPassThrough } = require("fflate");
const edit = require("../dist/docxedit.js");
const { run, para, buildDocx, documentOf, documentXml } = require("./docx-fixtures.js");

const textsOf = async (bytes) => (await edit.listParas(bytes)).map((p) => p.text);
const sameBytes = (a, b) => Buffer.compare(Buffer.from(a), Buffer.from(b)) === 0;

// ---------------------------------------------------------------------------
// Failed writes, undo and the per-document queue.
// ---------------------------------------------------------------------------

/**
 * A file in memory. `onWrite(bytes, state)` decides what a write does: return
 * normally to store the bytes, or throw. `delay` adds latency to reads and writes.
 */
function memoryFile(initial, { onWrite, delay = 0, readFails } = {}) {
  const state = { content: initial, writes: 0, reads: 0 };
  const pause = () => (delay ? new Promise((r) => setTimeout(r, delay)) : Promise.resolve());
  return {
    state,
    file: {
      read: async () => {
        await pause();
        state.reads++;
        if (readFails && readFails(state)) throw new Error("EACCES: cannot read");
        return state.content;
      },
      write: async (bytes) => {
        await pause();
        state.writes++;
        if (onWrite) onWrite(bytes, state);
        state.content = bytes;
      },
    },
  };
}

const LOCKED = () => {
  throw new Error("EBUSY: resource busy or locked");
};

test("a write refused by a locked file reports a plain failure, offers no restore and leaves the file alone", async () => {
  const original = buildDocx(para(run("Version zero")));
  const { state, file } = memoryFile(original, { onWrite: LOCKED });
  const result = await edit.saveParagraphEdits(file, { 0: "Version one" }, edit.documentDigest(original));
  assert.equal(result.status, "failed");
  assert.equal(result.message, "EBUSY: resource busy or locked. The file was not changed.");
  assert.equal(result.version, undefined);
  assert.equal(state.writes, 1, "the previous bytes are not written back over an unchanged file");
  assert.ok(sameBytes(state.content, original));
});

test("a locked-file failure does not cancel the undo of the previous good save", async () => {
  const original = buildDocx(para(run("Version zero")));
  let locked = false;
  const { state, file } = memoryFile(original, { onWrite: (b) => locked && LOCKED() });
  const session = new edit.EditSession(file);
  const a = await session.save({ 0: "Version one" }, (await session.list()).digest);
  assert.equal(a.status, "saved");
  locked = true;
  const b = await session.save({ 0: "Version two" }, (await session.list()).digest);
  assert.equal(b.status, "failed");
  assert.equal(b.ticket, undefined);
  locked = false;
  assert.equal(await session.restore(a.ticket), "restored");
  assert.deepEqual(await textsOf(state.content), ["Version zero"]);
});

test("after a write and its undo both fail, a restore refuses to overwrite a later change by someone else", async () => {
  const original = buildDocx(para(run("Version zero")));
  const { state, file } = memoryFile(original, {
    onWrite: (bytes, s) => {
      if (s.writes <= 2) {
        s.content = bytes.slice(0, 50); // partly written
        throw new Error("disk full");
      }
    },
  });
  const result = await edit.saveParagraphEdits(file, { 0: "Version one" }, edit.documentDigest(original));
  assert.equal(result.status, "failed");
  assert.match(result.message, /^disk full\. The file may be incomplete\. Use "Restore previous version"/);
  assert.ok(result.version);
  const colleague = buildDocx(para(run("Colleague's version three")));
  state.content = colleague;
  assert.equal(await edit.restoreVersion(file, result.version), "changed");
  assert.ok(sameBytes(state.content, colleague));
});

test("when the file cannot be read back after a failed write, a restore still replaces our own partial write", async () => {
  const original = buildDocx(para(run("Version zero")));
  const edited = await edit.applyEdits(original, { 0: "Version one" });
  let unreadable = false;
  const { state, file } = memoryFile(original, {
    onWrite: (bytes, s) => {
      if (s.writes <= 2) {
        // The save's own write leaves the end of the new file cut off; the write-back fails before writing anything.
        if (s.writes === 1) s.content = bytes.slice(0, bytes.length - 40);
        unreadable = true;
        throw new Error("network drive lost");
      }
    },
    readFails: () => unreadable,
  });
  const result = await edit.saveParagraphEdits(file, { 0: "Version one" }, edit.documentDigest(original));
  assert.equal(result.status, "failed");
  assert.ok(result.version);
  assert.equal(result.version.unseen, true);
  assert.ok(sameBytes(state.content, edited.slice(0, edited.length - 40)));
  unreadable = false;
  // The file is not a complete zip, so it is our own cut-short write, and the restore goes ahead.
  assert.equal(await edit.restoreVersion(file, result.version), "restored");
  assert.ok(sameBytes(state.content, original));
});

test("when the file cannot be read back after a failed write, a restore still refuses a complete file saved by someone else", async () => {
  const original = buildDocx(para(run("Version zero")));
  let unreadable = false;
  const { state, file } = memoryFile(original, {
    onWrite: (bytes, s) => {
      if (s.writes <= 2) {
        s.content = bytes.slice(0, 50);
        unreadable = true;
        throw new Error("network drive lost");
      }
    },
    readFails: () => unreadable,
  });
  const result = await edit.saveParagraphEdits(file, { 0: "Version one" }, edit.documentDigest(original));
  assert.equal(result.status, "failed");
  unreadable = false;
  const colleague = buildDocx(para(run("Colleague's version three")));
  state.content = colleague;
  assert.equal(await edit.restoreVersion(file, result.version), "changed");
  assert.ok(sameBytes(state.content, colleague));
});

test("an undo whose write is cut short (disk full) can be tried again and restores the file", async () => {
  const original = buildDocx(para(run("Version zero")));
  let full = false;
  const { state, file } = memoryFile(original, {
    onWrite: (bytes, s) => {
      if (full) {
        s.content = bytes.slice(0, Math.floor(bytes.length / 2));
        throw new Error("ENOSPC: no space left on device");
      }
    },
  });
  const session = new edit.EditSession(file);
  const saved = await session.save({ 0: "Version one" }, (await session.list()).digest);
  assert.equal(saved.status, "saved");
  full = true;
  await assert.rejects(session.restore(saved.ticket), /ENOSPC/);
  assert.equal(state.content.length, Math.floor(original.length / 2), "the failed undo left a cut-short file");
  full = false; // the user frees some space and clicks "Try again"
  assert.equal(await session.restore(saved.ticket), "restored");
  assert.ok(sameBytes(state.content, original));
});

test("a save whose write and write-back are both cut short can be restored even when the file could not be read in between", async () => {
  const original = buildDocx(para(run("Version zero")));
  let reads = 0;
  let failReads = 0;
  const { state, file } = memoryFile(original, {
    onWrite: (bytes, s) => {
      if (s.writes === 1) {
        s.content = bytes.slice(0, Math.floor(bytes.length / 2));
        failReads = 2; // the next two reads fail
        throw new Error("ENOSPC");
      }
      if (s.writes === 2) {
        s.content = bytes.slice(0, 30);
        throw new Error("ENOSPC");
      }
      if (s.writes === 3) {
        s.content = bytes.slice(0, 70);
        throw new Error("ENOSPC");
      }
    },
    readFails: () => (reads++, failReads > 0 ? failReads-- > 0 : false),
  });
  const result = await edit.saveParagraphEdits(file, { 0: "Version one" }, edit.documentDigest(original));
  assert.equal(result.status, "failed");
  assert.ok(result.version);
  await assert.rejects(edit.restoreVersion(file, result.version), /ENOSPC/);
  assert.equal(await edit.restoreVersion(file, result.version), "restored");
  assert.ok(sameBytes(state.content, original));
});

test("saves and undos of one document run in order: an undo clicked during a later save is refused", async () => {
  const original = buildDocx(para(run("Version zero")));
  const { state, file } = memoryFile(original, { delay: 15 });
  const session = new edit.EditSession(file);
  const a = await session.save({ 0: "Version one" }, (await session.list()).digest);
  const listedB = (await session.list()).digest;
  const savingB = session.save({ 0: "Version two" }, listedB);
  await new Promise((r) => setTimeout(r, 5)); // the user clicks "Undo save" on A while B is being written
  const undoA = session.restore(a.ticket);
  const b = await savingB;
  assert.equal(b.status, "saved");
  assert.equal(await undoA, "superseded");
  assert.deepEqual(await textsOf(state.content), ["Version two"]);
  // B's own undo still works.
  assert.equal(await session.restore(b.ticket), "restored");
  assert.deepEqual(await textsOf(state.content), ["Version one"]);
  // And an undo can be used only once.
  assert.equal(await session.restore(b.ticket), "superseded");
});

test("closing the preview keeps the previous bytes of a save that failed partway, so the file can still be restored", async () => {
  const original = buildDocx(para(run("Version zero")));
  const { state, file } = memoryFile(original, {
    onWrite: (bytes, s) => {
      if (s.writes <= 2) {
        s.content = bytes.slice(0, 60);
        throw new Error("disk full");
      }
    },
  });
  const session = new edit.EditSession(file);
  const failed = await session.save({ 0: "Version one" }, (await session.list()).digest);
  assert.equal(failed.status, "failed");
  assert.ok(failed.ticket);
  session.dispose();
  assert.equal(await session.restore(failed.ticket), "restored");
  assert.ok(sameBytes(state.content, original));
  assert.equal(await session.restore(failed.ticket), "closed", "and then the bytes are released");
});

test("an undo offer holds no file bytes; the session keeps only the latest save's and drops them on dispose", async () => {
  const original = buildDocx(para(run("Version zero")));
  const { file } = memoryFile(original);
  const session = new edit.EditSession(file);
  const tickets = [];
  for (let k = 1; k <= 3; k++) {
    const r = await session.save({ 0: `Version ${k}` }, (await session.list()).digest);
    assert.equal(r.status, "saved");
    tickets.push(r.ticket);
  }
  // What the notifications capture: a plain id, no bytes.
  for (const t of tickets) assert.deepEqual(Object.keys(t), ["id"]);
  // Only the latest save's previous bytes are held.
  const held = (s) => Object.values(s).filter((v) => v && typeof v === "object" && "version" in v);
  assert.equal(held(session).length, 1);
  assert.equal(await session.restore(tickets[0]), "superseded");
  session.dispose();
  assert.equal(held(session).length, 0, "closing the preview releases the kept bytes");
  assert.equal(await session.restore(tickets[2]), "closed");
});

// ---------------------------------------------------------------------------
// Typed text carried across a reload of the list.
// ---------------------------------------------------------------------------

const listed = (texts) => texts.map((text, i) => ({ i, text, lock: false }));

test("typed text into an empty paragraph follows its neighbours after paragraphs were inserted above it", () => {
  const before = listed(["Dear Sir,", "", "Regards"]);
  const typed = [edit.typedEdit(before, 1, "Thank you for the offer.")];
  const after = listed(["MEMO", "", "Dear Sir,", "", "Regards"]);
  const { placed, unplaced } = edit.carryEdits(typed, after, false);
  assert.deepEqual([...placed], [[3, "Thank you for the offer."]]);
  assert.deepEqual(unplaced, []);
});

test("typed text is not guessed into a paragraph when its surroundings are ambiguous or changed", () => {
  const before = listed(["A", "", "B"]);
  const typed = [edit.typedEdit(before, 1, "typed")];
  // Two places match: neither is chosen.
  const twice = edit.carryEdits(typed, listed(["A", "", "B", "A", "", "B"]), false);
  assert.equal(twice.placed.size, 0);
  assert.equal(twice.unplaced.length, 1);
  // A neighbour changed: not matched.
  const changed = edit.carryEdits(typed, listed(["A", "", "C"]), false);
  assert.equal(changed.placed.size, 0);
  assert.equal(changed.unplaced[0].value, "typed");
  // A paragraph that became read-only is not a target.
  const locked = edit.carryEdits(typed, [{ i: 0, text: "A", lock: false }, { i: 1, text: "", lock: true }, { i: 2, text: "B", lock: false }], false);
  assert.equal(locked.placed.size, 0);
});

test("for the same file, typed text goes back to its own index", () => {
  const paras = listed(["x", "", "", "y"]);
  const typed = [edit.typedEdit(paras, 1, "one"), edit.typedEdit(paras, 2, "two")];
  const { placed, unplaced } = edit.carryEdits(typed, paras, true);
  assert.deepEqual([...placed].sort(), [[1, "one"], [2, "two"]]);
  assert.deepEqual(unplaced, []);
});

test("a stored draft is read back only when it is well formed", () => {
  const paras = listed(["a", "b"]);
  const draft = { digest: "d1", edits: [edit.typedEdit(paras, 0, "A")], stray: [] };
  assert.deepEqual(edit.readDraft(JSON.parse(JSON.stringify(draft))), draft);
  assert.deepEqual(edit.readDraft({ digest: "d1", edits: draft.edits }), draft, "older drafts without stray edits");
  assert.equal(edit.readDraft(undefined), undefined);
  assert.equal(edit.readDraft({ digest: 3, edits: [] }), undefined);
  assert.equal(edit.readDraft({ digest: "d", edits: [{ i: "x" }] }), undefined);
});

test("a stray edit from an earlier reload is matched only by context, never by its old index", () => {
  const old = listed(["Dear Sir,", "", "Regards"]);
  const stray = edit.typedEdit(old, 1, "Thank you.");
  // Same digest, and index 1 is again an empty paragraph, but its neighbours differ: not placed.
  const paras = listed(["MEMO", "", "Dear Sir,", "", "Regards"]);
  const result = edit.carryDraft({ digest: "d2", edits: [], stray: [stray] }, paras, "d2");
  assert.deepEqual([...result.placed], [[3, "Thank you."]]);
  // A stray edit and a current edit that want the same paragraph: the current one wins, the stray stays unplaced.
  const current = edit.typedEdit(paras, 3, "Typed now");
  const clash = edit.carryDraft({ digest: "d2", edits: [current], stray: [stray] }, paras, "d2");
  assert.deepEqual([...clash.placed], [[3, "Typed now"]]);
  assert.deepEqual(clash.unplaced, [stray]);
});

// ---------------------------------------------------------------------------
// Content controls.
// ---------------------------------------------------------------------------

const sdt = (props, content) => `<w:sdt><w:sdtPr>${props}</w:sdtPr><w:sdtContent>${content}</w:sdtContent></w:sdt>`;

test("content controls: bound, content-locked and placeholder text is read-only; plain and sdtLocked controls stay editable", async () => {
  const cases = [
    ['<w:dataBinding w:xpath="/root[1]/name[1]" w:storeItemID="{X}"/>', true, /document properties or form data/],
    ['<w15:dataBinding w:xpath="/a" w:storeItemID="{Y}"/>', true, /document properties or form data/],
    ["<w:lock w:val='contentLocked'/>", true, /locked against editing/],
    ['<w:lock w:val="sdtContentLocked"/>', true, /locked against editing/],
    ['<w:showingPlcHdr/>', true, /placeholder/],
    ['<w:lock w:val="sdtLocked"/>', false],
    ['<w:alias w:val="Customer"/><w:tag w:val="c"/>', false],
    ['<w:showingPlcHdr w:val="0"/>', false],
  ];
  for (const [props, locked, reason] of cases) {
    // Block-level control around a paragraph, and an inline control inside one.
    for (const bytes of [
      buildDocx(sdt(props, para(run("Customer: Alice")))),
      buildDocx(para(run("Customer: ") + sdt(props, run("Alice")))),
    ]) {
      const [p] = await edit.listParas(bytes);
      assert.equal(p.lock, locked, props);
      if (locked) {
        assert.match(p.reason, reason);
        await assert.rejects(edit.applyEdits(bytes, { 0: "Customer: Bob" }), /can't be edited because/);
      } else {
        assert.deepEqual(await textsOf(await edit.applyEdits(bytes, { 0: "Customer: Bob" })), ["Customer: Bob"]);
      }
    }
  }
});

// ---------------------------------------------------------------------------
// Formatting of new text.
// ---------------------------------------------------------------------------

test("text typed into an empty paragraph takes the paragraph mark's formatting, without its revision or hiding marks", async () => {
  const markProps =
    '<w:rPr><w:ins w:id="1" w:author="A"/><w:b/><w:sz w:val="40"/><w:color w:val="FF0000"/><w:vanish/>' +
    '<w:rPrChange w:id="2" w:author="B"><w:rPr/></w:rPrChange></w:rPr>';
  const bytes = buildDocx(para("", `<w:pStyle w:val="Heading1"/>${markProps}`));
  const out = documentOf(await edit.applyEdits(bytes, { 0: "Typed title" }));
  assert.ok(
    out.includes(`</w:pPr><w:r><w:rPr><w:b/><w:sz w:val="40"/><w:color w:val="FF0000"/></w:rPr><w:t xml:space="preserve">Typed title</w:t></w:r></w:p>`),
    out,
  );
});

test("an insertion at a run boundary does not copy a tracked formatting change, but the rewritten run keeps its own", async () => {
  const change = '<w:rPrChange w:id="5" w:author="Other" w:date="2026-01-01T00:00:00Z"><w:rPr><w:i/></w:rPr></w:rPrChange>';
  const bytes = buildDocx(para(run("Hello", `<w:b/>${change}`) + run(" world")));
  const inserted = documentOf(await edit.applyEdits(bytes, { 0: "Hello!! world" }));
  assert.equal(inserted, documentXml(para(run("Hello", `<w:b/>${change}`) + run("!!", "<w:b/>") + run(" world"))));
  const rewritten = documentOf(await edit.applyEdits(bytes, { 0: "Help world" }));
  assert.equal(rewritten, documentXml(para(run("Help", `<w:b/>${change}`) + run(" world"))));
});

test("a paragraph with hidden text is read-only, so typed text cannot become hidden", async () => {
  for (const hidden of ["<w:vanish/>", "<w:specVanish/>", "<w:vanish w:val='true'/>"]) {
    const bytes = buildDocx(para(run("Visible") + run("HIDDEN", hidden)));
    const [p] = await edit.listParas(bytes);
    assert.equal(p.lock, true, hidden);
    assert.match(p.reason, /hidden text/);
  }
  // Switched off, or only in an old tracked formatting: not hidden.
  for (const props of ['<w:vanish w:val="0"/>', '<w:rPrChange w:id="1"><w:rPr><w:vanish/></w:rPr></w:rPrChange>']) {
    const [p] = await edit.listParas(buildDocx(para(run("Visible") + run("shown", props))));
    assert.equal(p.lock, false, props);
  }
});

// ---------------------------------------------------------------------------
// Equations and range markers.
// ---------------------------------------------------------------------------

const MATH = "<m:oMath><m:r><m:t>x=2</m:t></m:r></m:oMath>";

test("an inline equation is an anchor: edits across it are refused, edits beside it keep it in place", async () => {
  const bytes = buildDocx(para(run("Solve ") + MATH + run(" now")));
  const [p] = await edit.listParas(bytes);
  assert.deepEqual([p.text, p.lock], ["Solve  now", false]);
  await assert.rejects(edit.applyEdits(bytes, { 0: "Done" }), /across a picture, equation/);
  const out = documentOf(await edit.applyEdits(bytes, { 0: "Solve  today" }));
  assert.equal(out, documentXml(para(run("Solve ") + MATH + run(" today"))));
});

test("a display equation paragraph is read-only", async () => {
  const bytes = buildDocx(para(`<m:oMathPara>${MATH}</m:oMathPara>`));
  const [p] = await edit.listParas(bytes);
  assert.deepEqual([p.text, p.lock], ["", true]);
  assert.match(p.reason, /equation/);
  await assert.rejects(edit.applyEdits(bytes, { 0: "typed" }), /can't be edited because/);
});

test("comment, bookmark and permission ranges are anchors, so an edit cannot collapse them", async () => {
  const ranges = [
    ['<w:commentRangeStart w:id="0"/>', '<w:commentRangeEnd w:id="0"/><w:r><w:commentReference w:id="0"/></w:r>'],
    ['<w:bookmarkStart w:id="1" w:name="_Ref1"/>', '<w:bookmarkEnd w:id="1"/>'],
    ['<w:permStart w:id="2" w:edGrp="everyone"/>', '<w:permEnd w:id="2"/>'],
  ];
  for (const [start, end] of ranges) {
    const bytes = buildDocx(para(run("See ") + start + run("Figure 1") + end + run(" here")));
    await assert.rejects(edit.applyEdits(bytes, { 0: "Check Table 2 here" }), /can't be edited across/, start);
    // Inside the range, and outside it, edits are fine and the markers stay around the text.
    const inside = documentOf(await edit.applyEdits(bytes, { 0: "See Figure 2 here" }));
    assert.ok(inside.includes(start + run("Figure 2") + end), start);
    const outside = documentOf(await edit.applyEdits(bytes, { 0: "Look: Figure 1 here" }));
    assert.ok(outside.includes(start + run("Figure 1") + end), start);
  }
});

test("Word's _GoBack bookmark and empty ranges are not anchors", async () => {
  const goBack = '<w:bookmarkStart w:id="0" w:name="_GoBack"/>';
  const empty = '<w:bookmarkStart w:id="3" w:name="_Toc9"/><w:bookmarkEnd w:id="3"/>';
  const bytes = buildDocx(para(run("Hello ") + goBack + run("wor") + '<w:bookmarkEnd w:id="0"/>' + run("ld") + empty + run(" foo")));
  assert.deepEqual(await textsOf(await edit.applyEdits(bytes, { 0: "Hi globe" })), ["Hi globe"]);
});

// ---------------------------------------------------------------------------
// Whitespace and attribute quoting.
// ---------------------------------------------------------------------------

test("a literal line feed or tab character in w:t is read-only instead of turning into a break or tab element", async () => {
  for (const raw of ["line one&#10;line two", "a&#9;b", "a\nb"]) {
    const bytes = buildDocx(para(`<w:r><w:t xml:space="preserve">${raw}</w:t></w:r>`));
    const [p] = await edit.listParas(bytes);
    assert.equal(p.lock, true, raw);
    assert.match(p.reason, /line feed or tab/);
  }
});

test("edge spaces in w:t without xml:space=preserve make the paragraph read-only; ordinary text without it stays editable", async () => {
  const edged = buildDocx(para(run("Hello") + "<w:r><w:t> world</w:t></w:r>"));
  const [p] = await edit.listParas(edged);
  assert.equal(p.lock, true);
  assert.match(p.reason, /spaces at the start or end/);
  const plain = buildDocx(para("<w:r><w:t>Hello world</w:t></w:r>"));
  const [q] = await edit.listParas(plain);
  assert.equal(q.lock, false);
  const single = buildDocx(para("<w:r><w:t xml:space='preserve'> padded </w:t></w:r>"));
  assert.equal((await edit.listParas(single))[0].lock, false);
});

test("single-quoted attributes are read: page breaks, field marks and style names", async () => {
  const pageBreak = buildDocx(para("<w:r><w:t>Page one</w:t><w:br w:type='page'/><w:t>Page two</w:t></w:r>"));
  const [p] = await edit.listParas(pageBreak);
  assert.equal(p.lock, true, "a page break is not a line break");
  await assert.rejects(edit.applyEdits(pageBreak, { 0: "Page one\nPage 2" }), /can't be edited because/);

  const begin = "<w:r><w:fldChar w:fldCharType='begin'/></w:r><w:r><w:instrText> DATE </w:instrText></w:r><w:r><w:fldChar w:fldCharType='separate'/></w:r>";
  const end = "<w:r><w:fldChar w:fldCharType='end'/></w:r>";
  const field = buildDocx(para(begin + run("first")) + para(run("middle")) + para(run("last") + end) + para(run("after")));
  assert.deepEqual((await edit.listParas(field)).map((q) => q.lock), [true, true, true, false]);

  const styled = buildDocx(para(run("Title"), "<w:pStyle w:val='Heading1'/>"));
  assert.equal((await edit.listParas(styled))[0].style, "Heading1");
});

// ---------------------------------------------------------------------------
// Document protection and track changes.
// ---------------------------------------------------------------------------

const settings = (inner) =>
  `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<w:settings xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">${inner}</w:settings>`;

test("an enforced document protection locks every paragraph and refuses the save", async () => {
  for (const [protection, reason] of [
    ['<w:documentProtection w:edit="readOnly" w:enforcement="1"/>', /read-only/],
    ["<w:documentProtection w:edit='trackedChanges' w:enforcement='true'/>", /tracked/],
    ['<w:documentProtection w:edit="forms" w:enforcement="1"/>', /form fields/],
  ]) {
    const bytes = buildDocx(para(run("Contract text")), { "word/settings.xml": settings(protection) });
    const [p] = await edit.listParas(bytes);
    assert.equal(p.lock, true, protection);
    assert.match(p.reason, reason);
    await assert.rejects(edit.applyEdits(bytes, { 0: "Altered contract text" }), /can't be edited because the document is protected/);
  }
  // Protection that is not enforced, or allows everything, changes nothing.
  for (const protection of ['<w:documentProtection w:edit="readOnly" w:enforcement="0"/>', '<w:documentProtection w:edit="none" w:enforcement="1"/>']) {
    const bytes = buildDocx(para(run("Text")), { "word/settings.xml": settings(protection) });
    assert.equal((await edit.listParas(bytes))[0].lock, false, protection);
  }
});

test("track changes on gives a warning in the listing; off gives none", async () => {
  const on = await edit.listDocument(buildDocx(para(run("x")), { "word/settings.xml": settings("<w:trackRevisions/>") }));
  assert.match(on.warning, /Track changes is on/);
  assert.equal(on.paras[0].lock, false);
  const off = await edit.listDocument(buildDocx(para(run("x")), { "word/settings.xml": settings('<w:trackRevisions w:val="false"/>') }));
  assert.equal(off.warning, undefined);
  assert.equal((await edit.listDocument(buildDocx(para(run("x"))))).warning, undefined);
});

// ---------------------------------------------------------------------------
// Saving rewrites only word/document.xml.
// ---------------------------------------------------------------------------

/** Each entry's compressed bytes, read straight from the archive. */
function rawEntries(bytes) {
  const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
  let end = bytes.length - 22;
  while (view.getUint32(end, true) !== 0x06054b50) end--;
  const count = view.getUint16(end + 10, true);
  let at = view.getUint32(end + 16, true);
  const out = {};
  for (let k = 0; k < count; k++) {
    const nameLength = view.getUint16(at + 28, true);
    const name = new TextDecoder().decode(bytes.subarray(at + 46, at + 46 + nameLength));
    const size = view.getUint32(at + 20, true);
    const local = view.getUint32(at + 42, true);
    const dataAt = local + 30 + view.getUint16(local + 26, true) + view.getUint16(local + 28, true);
    out[name] = {
      method: view.getUint16(at + 10, true),
      data: bytes.subarray(dataAt, dataAt + size),
      central: { flags: view.getUint16(at + 8, true), method: view.getUint16(at + 10, true), crc: view.getUint32(at + 16, true), csize: size, usize: view.getUint32(at + 24, true) },
      local: {
        signature: view.getUint32(local, true),
        flags: view.getUint16(local + 6, true),
        method: view.getUint16(local + 8, true),
        crc: view.getUint32(local + 14, true),
        csize: view.getUint32(local + 18, true),
        usize: view.getUint32(local + 22, true),
        name: new TextDecoder().decode(bytes.subarray(local + 30, local + 30 + view.getUint16(local + 26, true))),
      },
    };
    at += 46 + nameLength + view.getUint16(at + 30, true) + view.getUint16(at + 32, true);
  }
  return out;
}

test("a save copies every other entry's compressed bytes unchanged and only re-deflates word/document.xml", async () => {
  const media = new Uint8Array(200_000).map((_, i) => (i * 7919) % 251);
  // The picture is stored uncompressed, as Word does for already-compressed images; a full re-zip would deflate it.
  const bytes = buildDocx(para(run("Text")) + para(run("More")), { "word/media/image1.png": [media, { level: 0 }] });
  const out = await edit.applyEdits(bytes, { 1: "Changed" });
  const before = rawEntries(bytes);
  const after = rawEntries(out);
  assert.deepEqual(Object.keys(after), Object.keys(before));
  for (const name of Object.keys(before)) {
    if (name === "word/document.xml") continue;
    assert.equal(after[name].method, before[name].method, `${name} changed compression method`);
    assert.ok(sameBytes(after[name].data, before[name].data), `${name} was recompressed`);
  }
  // The rewritten entry's local header agrees with its central record, and the stored CRC is right.
  const doc = after["word/document.xml"];
  const { signature, name, ...localFields } = doc.local;
  assert.equal(signature, 0x04034b50);
  assert.equal(name, "word/document.xml");
  assert.deepEqual(localFields, doc.central);
  assert.equal(doc.central.crc, edit.crc32(unzipSync(out)["word/document.xml"]));
  assert.equal(doc.central.flags & 0x0008, 0, "no data descriptor follows the rewritten entry");
  // A standard reader opens the result and sees the new text.
  const files = unzipSync(out);
  assert.ok(sameBytes(files["word/media/image1.png"], media));
  assert.deepEqual(await textsOf(out), ["Text", "Changed"]);
});

test("archives written with data descriptors and stored entries are rewritten correctly", async () => {
  const chunks = [];
  const zip = new Zip((err, chunk) => {
    if (err) throw err;
    chunks.push(chunk);
  });
  const add = (name, data, stored) => {
    const entry = stored ? new ZipPassThrough(name) : new ZipDeflate(name, { level: 6 });
    zip.add(entry);
    entry.push(data, true);
  };
  const base = unzipSync(buildDocx(para(run("Streamed"))));
  for (const [name, data] of Object.entries(base)) add(name, data, name.endsWith(".rels"));
  add("word/media/raw.bin", new Uint8Array(5000).fill(9), true);
  zip.end();
  const bytes = new Uint8Array(Buffer.concat(chunks.map((c) => Buffer.from(c))));
  const out = await edit.applyEdits(bytes, { 0: "Streamed and edited" });
  const files = unzipSync(out);
  assert.equal(files["word/media/raw.bin"].length, 5000);
  assert.deepEqual(await textsOf(out), ["Streamed and edited"]);
  assert.ok(sameBytes(files["_rels/.rels"], base["_rels/.rels"]));
});

test("an archive the fast path does not handle still saves through the full rebuild", async () => {
  // A trailing byte after the end record makes the end record unfindable by the fast path's strict check.
  const good = buildDocx(para(run("Odd archive")));
  const odd = new Uint8Array(good.length + 1);
  odd.set(good);
  const out = await edit.applyEdits(odd, { 0: "Odd archive edited" });
  assert.deepEqual(await textsOf(out), ["Odd archive edited"]);
});

test("crc32 matches the zip standard", () => {
  // Known value: CRC-32 of "123456789" is 0xCBF43926.
  assert.equal(edit.crc32(strToU8("123456789")), 0xcbf43926);
});

test("crc32 gives the same values without the native zlib one", () => {
  const zlib = require("zlib");
  const data = new Uint8Array(70000).map((_, i) => (i * 131 + 7) & 0xff);
  const native = edit.crc32(data);
  const saved = Object.getOwnPropertyDescriptor(zlib, "crc32");
  Object.defineProperty(zlib, "crc32", { value: undefined, configurable: true, writable: true });
  try {
    assert.equal(edit.crc32(strToU8("123456789")), 0xcbf43926);
    assert.equal(edit.crc32(data), native);
    assert.equal(edit.crc32(new Uint8Array(0)), 0);
  } finally {
    if (saved) Object.defineProperty(zlib, "crc32", saved);
    else delete zlib.crc32;
  }
});
