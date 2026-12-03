// Paragraph-level text editing for Word documents. Lists the text of every
// paragraph in word/document.xml and writes edited text back.
//
// Editing is run-preserving: only the runs that overlap the changed characters
// are rewritten, and every other byte of the document (and every other zip
// entry) is left as it was. Paragraphs whose text cannot be rewritten without
// losing content (fields, pictures, tracked deletions) are listed with
// lock: true and a reason instead.
import { createHash } from "crypto";
import { unzipSync, zipSync } from "fflate";

const DOCUMENT_PATH = "word/document.xml";

/** Limits on one save, so a runaway request cannot write an enormous document. */
export const MAX_PARAGRAPH_CHARS = 100_000;
export const MAX_EDITED_CHARS = 1_000_000;

// ---------------------------------------------------------------------------
// A small XML tree. Only the tags are parsed; text between them is read from
// the source string by offset, so the original bytes are never re-encoded.
// ---------------------------------------------------------------------------

interface XmlNode {
  /** Qualified name as written, e.g. "w:p". */
  name: string;
  /** Offset of the "<" that opens the element. */
  start: number;
  /** Offset just past the ">" of the opening tag. */
  openEnd: number;
  /** Offset of the closing tag (equal to openEnd for self-closing elements). */
  closeStart: number;
  /** Offset just past the element (equal to openEnd for self-closing elements). */
  end: number;
  selfClosing: boolean;
  children: XmlNode[];
}

// Comments, CDATA, processing instructions and doctype are matched so that
// their contents are skipped; only real start and end tags produce nodes.
const TOKEN =
  /<!--[\s\S]*?-->|<!\[CDATA\[[\s\S]*?\]\]>|<\?[\s\S]*?\?>|<![^>]*>|<(\/?)([A-Za-z_][\w.-]*(?::[\w.-]+)?)(?:\s+[^\s=/>]+\s*=\s*(?:"[^"]*"|'[^']*'))*\s*(\/?)>/g;

function parseXml(xml: string): XmlNode {
  const root: XmlNode = { name: "", start: 0, openEnd: 0, closeStart: xml.length, end: xml.length, selfClosing: false, children: [] };
  const stack: XmlNode[] = [root];
  for (const match of xml.matchAll(TOKEN)) {
    const [token, closing, name, selfClosing] = match;
    const offset = match.index ?? 0;
    if (!name) continue; // comment, CDATA, processing instruction or doctype
    const parent = stack[stack.length - 1];
    if (closing) {
      if (parent === root || parent.name !== name) throw new Error(`Malformed document.xml: </${name}> does not match its opening tag.`);
      parent.closeStart = offset;
      parent.end = offset + token.length;
      stack.pop();
      continue;
    }
    const node: XmlNode = {
      name,
      start: offset,
      openEnd: offset + token.length,
      closeStart: offset + token.length,
      end: offset + token.length,
      selfClosing: selfClosing === "/",
      children: [],
    };
    parent.children.push(node);
    if (!node.selfClosing) stack.push(node);
  }
  if (stack.length > 1) throw new Error(`Malformed document.xml: <${stack[stack.length - 1].name}> is never closed.`);
  return root;
}

// ---------------------------------------------------------------------------
// Which paragraphs exist, and what text each one shows.
// ---------------------------------------------------------------------------

/** Subtrees that are never part of a paragraph's own content. */
const SKIPPED_CONTENT = new Set(["w:p", "w:pPr"]);
const DELETION = new Set(["w:del", "w:moveFrom"]);
const FIELD_ELEMENTS = new Set(["w:fldSimple"]);
const FIELD_RUN_CHILDREN = new Set(["w:fldChar", "w:instrText"]);
/** Elements that draw something. Their contents are not text of the paragraph. */
const OBJECT_ELEMENTS = new Set(["w:drawing", "w:pict", "w:object", "mc:AlternateContent"]);
/** Glyphs and hyphens that the text view does not show as text. */
const GLYPH_ELEMENTS = new Set(["w:sym", "w:noBreakHyphen", "w:softHyphen", "w:ptab", "w:cr"]);

/**
 * mc:Fallback repeats the content of mc:Choice, and a reader only uses the
 * first mc:Choice of an mc:AlternateContent, so the other branches are skipped.
 */
function isSkippedBranch(parent: XmlNode, child: XmlNode): boolean {
  if (child.name === "mc:Fallback") return true;
  return child.name === "mc:Choice" && parent.children.find((c) => c.name === "mc:Choice") !== child;
}

interface ParagraphNode {
  node: XmlNode;
  /** True inside a tracked deletion, whose text is not visible. */
  deleted: boolean;
}

/**
 * Every w:p in document order, a paragraph before the paragraphs nested in it
 * (text boxes, content controls). Both listing and saving use this, so indices agree.
 */
function findParagraphs(parent: XmlNode, deleted: boolean, out: ParagraphNode[]): ParagraphNode[] {
  for (const child of parent.children) {
    if (isSkippedBranch(parent, child)) continue;
    if (child.name === "w:p") out.push({ node: child, deleted });
    findParagraphs(child, deleted || DELETION.has(child.name), out);
  }
  return out;
}

/**
 * Visit the nodes that make up one paragraph's own content, in document order.
 * Nested paragraphs are skipped. Runs and deletions are visited but not entered,
 * because describeRun reads a run's children itself.
 */
function walkContent(parent: XmlNode, visit: (node: XmlNode) => void): void {
  for (const child of parent.children) {
    if (SKIPPED_CONTENT.has(child.name) || isSkippedBranch(parent, child)) continue;
    visit(child);
    if (child.name !== "w:r" && !DELETION.has(child.name)) walkContent(child, visit);
  }
}

const decodeXml = (text: string) =>
  text.replace(/&(#x[0-9a-fA-F]+|#[0-9]+|amp|lt|gt|quot|apos);/g, (whole, entity: string) => {
    if (entity[0] !== "#") return { amp: "&", lt: "<", gt: ">", quot: '"', apos: "'" }[entity] ?? whole;
    const code = entity[1] === "x" ? parseInt(entity.slice(2), 16) : parseInt(entity.slice(1), 10);
    return code <= 0x10ffff ? String.fromCodePoint(code) : whole;
  });

const escapeXml = (text: string) => text.replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;");

/** Characters XML 1.0 forbids. Text pasted from Word can carry them (for example vertical tabs). */
const ILLEGAL_XML_CHARS = /[\u0000-\u0008\u000B\u000C\u000E-\u001F￾￿]/g;

/** Line endings become "\n" (the model's line break) and illegal characters are dropped. */
const normalizeNewText = (text: string) => text.replace(/\r\n?/g, "\n").replace(ILLEGAL_XML_CHARS, "");

/** Attribute names written on a start tag, e.g. ["w:type", "w:clear"]. */
const attributeNames = (tag: string): string[] => [...tag.matchAll(/([\w:.-]+)\s*=/g)].map((m) => m[1]);

interface RunInfo {
  /** "text": rewritable text run. "mixed": text shares a run with other content, so the paragraph is locked. "other": no text. */
  kind: "text" | "mixed" | "other";
  text: string;
  rPr: string;
  /** The run has content the text model does not show (a picture, footnote mark, break and so on). */
  hasContent: boolean;
  hasField: boolean;
  hasObject: boolean;
  hasGlyph: boolean;
  /** Set when the rewrite could not reproduce the run exactly; the reason is shown to the user. */
  unmodelled: string | undefined;
}

function describeRun(xml: string, run: XmlNode): RunInfo {
  const info: RunInfo = {
    kind: "other",
    text: "",
    rPr: "",
    hasContent: false,
    hasField: false,
    hasObject: false,
    hasGlyph: false,
    unmodelled: undefined,
  };
  let special = false;
  for (const child of run.children) {
    switch (child.name) {
      case "w:rPr":
        info.rPr = xml.slice(child.start, child.end);
        break;
      case "w:t": {
        const raw = xml.slice(child.openEnd, child.closeStart);
        if (raw === "") break;
        info.hasContent = true;
        // Markup inside w:t (CDATA) is not modelled, so the whole paragraph is locked.
        if (raw.includes("<")) {
          info.unmodelled ??= "its text holds XML markup that the editor cannot read.";
          break;
        }
        const decoded = decodeXml(raw);
        // A literal carriage return would come back as a line break, so keep it locked.
        if (decoded.includes("\r")) info.unmodelled ??= "its text holds a carriage return that the editor cannot keep.";
        info.text += decoded;
        break;
      }
      case "w:tab":
        info.text += "\t";
        break;
      case "w:br": {
        const tag = xml.slice(child.start, child.openEnd);
        const type = /\bw:type="([^"]*)"/.exec(tag)?.[1] ?? "textWrapping";
        // A bare line break is rebuilt exactly; one with settings such as w:clear would lose them.
        if (attributeNames(tag).some((name) => name !== "w:type")) {
          info.unmodelled ??= "it has a line break with settings (such as clear) that the editor cannot keep.";
        }
        info.hasContent = true;
        if (type === "textWrapping") info.text += "\n";
        else special = true;
        break;
      }
      case "w:lastRenderedPageBreak":
      case "w:delText": // deleted text is never visible
        break;
      default:
        info.hasContent = true;
        special = true;
        if (GLYPH_ELEMENTS.has(child.name)) info.hasGlyph = true;
        if (FIELD_RUN_CHILDREN.has(child.name)) info.hasField = true;
        if (OBJECT_ELEMENTS.has(child.name)) info.hasObject = true;
    }
  }
  if (info.text === "") info.kind = "other";
  else info.kind = special ? "mixed" : "text";
  return info;
}

/** A rewritable text run. start is the offset of its first character in the paragraph text. */
interface Segment {
  run: XmlNode;
  openTag: string;
  rPr: string;
  text: string;
  start: number;
}

interface ParagraphModel {
  text: string;
  segments: Segment[];
  /**
   * Model offsets of content that is not text (pictures, footnote marks,
   * tracked deletions). An edit may not span one of these.
   */
  anchors: number[];
  /** Why the paragraph cannot be edited, or undefined when it can. */
  lock: string | undefined;
}

/** Field begin, separate and end marks, in document order, with their effect on the field depth. */
interface FieldMark {
  offset: number;
  delta: number;
}

function collectFieldMarks(parent: XmlNode, xml: string, out: FieldMark[]): FieldMark[] {
  for (const child of parent.children) {
    if (isSkippedBranch(parent, child) || DELETION.has(child.name)) continue;
    if (child.name === "w:fldChar") {
      const type = /\bw:fldCharType="([^"]*)"/.exec(xml.slice(child.start, child.openEnd))?.[1];
      if (type === "begin") out.push({ offset: child.start, delta: 1 });
      else if (type === "end") out.push({ offset: child.start, delta: -1 });
    }
    collectFieldMarks(child, xml, out);
  }
  return out;
}

function modelParagraph(xml: string, para: ParagraphNode, insideField: boolean): ParagraphModel {
  let text = "";
  const segments: Segment[] = [];
  const anchors: number[] = [];
  let fieldFound = false;
  let objectFound = false;
  let glyphFound = false;
  let mixedFound = false;
  let unmodelled: string | undefined;

  walkContent(para.node, (node) => {
    if (FIELD_ELEMENTS.has(node.name)) fieldFound = true;
    if (DELETION.has(node.name)) {
      anchors.push(text.length);
      return;
    }
    if (OBJECT_ELEMENTS.has(node.name)) {
      objectFound = true;
      anchors.push(text.length);
      return;
    }
    if (node.name !== "w:r") return;

    const info = describeRun(xml, node);
    fieldFound ||= info.hasField;
    objectFound ||= info.hasObject;
    glyphFound ||= info.hasGlyph;
    unmodelled ??= info.unmodelled;
    if (info.kind === "mixed") mixedFound = true;
    if (info.kind !== "text" && info.hasContent) anchors.push(text.length);
    if (info.kind === "text") {
      segments.push({ run: node, openTag: xml.slice(node.start, node.openEnd), rPr: info.rPr, text: info.text, start: text.length });
    }
    text += info.text;
  });

  let lock: string | undefined;
  if (para.deleted) lock = "its text is a tracked deletion.";
  else if (fieldFound) lock = "it contains a field (such as a page number, date or cross-reference) whose text Word generates.";
  else if (insideField) lock = "it is part of a field (such as a date or cross-reference) whose result Word regenerates.";
  else if (unmodelled) lock = unmodelled;
  else if (mixedFound) lock = "its text shares a run with a picture, shape, symbol or other special character.";
  else if (glyphFound) lock = "it contains a symbol, special hyphen or positional tab that the text view does not show.";
  else if (objectFound && text === "") lock = "it holds a picture, shape or text box and no text.";
  return { text, segments, anchors, lock };
}

interface AnalysedParagraph {
  para: ParagraphNode;
  model: ParagraphModel;
}

/** Every paragraph with its text model and lock state. Listing and saving both use this. */
function analyseParagraphs(xml: string): AnalysedParagraph[] {
  const root = parseXml(xml);
  const marks = collectFieldMarks(root, xml, []);
  let depth = 0;
  let nextMark = 0;
  return findParagraphs(root, false, []).map((para) => {
    // Marks are in document order, so every mark before this paragraph has been seen.
    while (nextMark < marks.length && marks[nextMark].offset < para.node.start) {
      depth = Math.max(0, depth + marks[nextMark].delta);
      nextMark++;
    }
    return { para, model: modelParagraph(xml, para, depth > 0) };
  });
}

function styleOf(xml: string, para: XmlNode): string {
  const props = para.children.find((c) => c.name === "w:pPr");
  const style = props?.children.find((c) => c.name === "w:pStyle");
  if (!style) return "";
  return /\bw:val="([^"]*)"/.exec(xml.slice(style.start, style.openEnd))?.[1] ?? "";
}

// ---------------------------------------------------------------------------
// Writing: each edit becomes a few splices of the original document string.
// ---------------------------------------------------------------------------

interface Splice {
  start: number;
  end: number;
  text: string;
}

/** A run with the given formatting and text, or "" when the text is empty. */
function runXml(openTag: string, rPr: string, text: string): string {
  if (text === "") return "";
  const body = text
    .split("\n")
    .map((line) =>
      line
        .split("\t")
        .map((part) => (part ? `<w:t xml:space="preserve">${escapeXml(part)}</w:t>` : ""))
        .join("<w:tab/>"),
    )
    .join("<w:br/>");
  return `${openTag}${rPr}${body}</w:r>`;
}

const replaceRun = (seg: Segment, text: string): Splice => ({
  start: seg.run.start,
  end: seg.run.end,
  text: runXml(seg.openTag, seg.rPr, text),
});

/**
 * Replace the model characters [from, to) with `middle`. The first and last
 * overlapping runs keep their outer characters with their own formatting; the
 * runs in between are removed; the middle text takes the first run's formatting.
 */
function replaceSpan(segments: Segment[], from: number, to: number, middle: string): Splice[] {
  const overlapping = segments.filter((s) => s.start < to && s.start + s.text.length > from);
  const first = overlapping[0];
  const last = overlapping[overlapping.length - 1];
  // Every changed character comes from a text run, so there is always a first run.
  if (!first) throw new Error("Internal error: the changed text does not belong to any run.");
  if (first === last) {
    return [replaceRun(first, first.text.slice(0, from - first.start) + middle + first.text.slice(to - first.start))];
  }
  const splices = [
    replaceRun(first, first.text.slice(0, from - first.start) + middle),
    replaceRun(last, last.text.slice(to - last.start)),
  ];
  for (const seg of overlapping.slice(1, -1)) splices.push({ start: seg.run.start, end: seg.run.end, text: "" });
  return splices;
}

/**
 * Insert `middle` at model offset `at`. Inside a run it splits that run. At a
 * boundary the new run goes after the run before it (so it takes that run's
 * formatting, and a link keeps the link), or before the run after it.
 */
function insertAt(xml: string, para: ParagraphNode, segments: Segment[], at: number, middle: string): Splice[] {
  const inside = segments.find((s) => s.start < at && at < s.start + s.text.length);
  if (inside) {
    const local = at - inside.start;
    return [replaceRun(inside, inside.text.slice(0, local) + middle + inside.text.slice(local))];
  }
  const before = segments.find((s) => s.start + s.text.length === at);
  if (before) return [{ start: before.run.end, end: before.run.end, text: runXml(before.openTag, before.rPr, middle) }];
  const after = segments.find((s) => s.start === at);
  if (after) return [{ start: after.run.start, end: after.run.start, text: runXml(after.openTag, after.rPr, middle) }];

  // The paragraph has no text yet: add a run at its end.
  const node = para.node;
  const run = runXml("<w:r>", "", middle);
  if (node.selfClosing) {
    const openTag = xml.slice(node.start, node.openEnd).replace(/\/>$/, ">");
    return [{ start: node.start, end: node.end, text: `${openTag}${run}</w:p>` }];
  }
  return [{ start: node.closeStart, end: node.closeStart, text: run }];
}

/** Common prefix and suffix lengths, never splitting a surrogate pair. */
function commonAffixes(a: string, b: string): { prefix: number; suffix: number } {
  const limit = Math.min(a.length, b.length);
  let prefix = 0;
  while (prefix < limit && a.charCodeAt(prefix) === b.charCodeAt(prefix)) prefix++;
  if (prefix > 0 && isHighSurrogate(a.charCodeAt(prefix - 1))) prefix--;
  let suffix = 0;
  while (suffix < limit - prefix && a.charCodeAt(a.length - 1 - suffix) === b.charCodeAt(b.length - 1 - suffix)) suffix++;
  if (suffix > 0 && isLowSurrogate(a.charCodeAt(a.length - suffix))) suffix--;
  return { prefix, suffix };
}

const isHighSurrogate = (code: number) => code >= 0xd800 && code <= 0xdbff;
const isLowSurrogate = (code: number) => code >= 0xdc00 && code <= 0xdfff;

function planParagraphEdit(xml: string, para: ParagraphNode, model: ParagraphModel, next: string, number: number): Splice[] {
  const { prefix, suffix } = commonAffixes(model.text, next);
  const oldEnd = model.text.length - suffix;
  // Content strictly inside the changed text would be lost or moved, so the edit is refused.
  if (model.anchors.some((at) => prefix < at && at < oldEnd)) {
    throw new Error(
      `Paragraph ${number} can't be edited across a picture, footnote mark or tracked deletion. Edit the text on each side of it separately.`,
    );
  }
  const middle = next.slice(prefix, next.length - suffix);
  if (prefix < oldEnd) return replaceSpan(model.segments, prefix, oldEnd, middle);
  return insertAt(xml, para, model.segments, prefix, middle);
}

/** Apply non-overlapping splices of the original string, in one pass. */
function applySplices(xml: string, splices: Splice[]): string {
  if (splices.length === 0) return xml;
  splices.sort((a, b) => a.start - b.start || a.end - b.end);
  let out = "";
  let pos = 0;
  for (const s of splices) {
    if (s.start < pos) throw new Error("Internal error: overlapping edits.");
    out += xml.slice(pos, s.start) + s.text;
    pos = s.end;
  }
  return out + xml.slice(pos);
}

/** Apply `edits` (paragraph index -> new text) to the document XML string. */
export function applyParagraphEdits(xml: string, edits: Record<string, unknown>): string {
  const paragraphs = analyseParagraphs(xml);
  const splices: Splice[] = [];
  let totalChars = 0;
  for (const [key, value] of Object.entries(edits)) {
    const index = Number(key);
    if (!Number.isInteger(index) || String(index) !== key || index < 0 || index >= paragraphs.length) {
      throw new Error(`Paragraph ${key} does not exist in this document.`);
    }
    if (typeof value !== "string") throw new Error(`The new text for paragraph ${index + 1} is not text.`);
    if (value.length > MAX_PARAGRAPH_CHARS) {
      throw new Error(`The new text for paragraph ${index + 1} is longer than ${MAX_PARAGRAPH_CHARS} characters.`);
    }
    totalChars += value.length;
    if (totalChars > MAX_EDITED_CHARS) throw new Error(`The edit is larger than ${MAX_EDITED_CHARS} characters in total.`);

    const { para, model } = paragraphs[index];
    const next = normalizeNewText(value);
    if (next === model.text) continue;
    if (model.lock) throw new Error(`Paragraph ${index + 1} can't be edited because ${model.lock}`);
    splices.push(...planParagraphEdit(xml, para, model, next, index + 1));
  }
  return applySplices(xml, splices);
}

// ---------------------------------------------------------------------------
// Public API: zip handling around the XML functions above.
// ---------------------------------------------------------------------------

export interface Paragraph {
  i: number;
  text: string;
  style: string;
  /** Paragraphs that cannot be edited safely are listed, but read-only. */
  lock: boolean;
  /** Why the paragraph is locked. */
  reason?: string;
}

function documentXmlOf(files: Record<string, Uint8Array>): string {
  const entry = files[DOCUMENT_PATH];
  if (!entry) throw new Error("This file has no word/document.xml, so it is not a Word document.");
  return new TextDecoder("utf-8", { fatal: true }).decode(entry);
}

/** Hash of the file bytes, used to detect a change on disk between listing and saving. */
export function documentDigest(bytes: Uint8Array): string {
  return createHash("sha256").update(bytes).digest("hex");
}

export async function listParas(bytes: Uint8Array): Promise<Paragraph[]> {
  const xml = documentXmlOf(unzipSync(bytes, { filter: (file) => file.name === DOCUMENT_PATH }));
  return analyseParagraphs(xml).map(({ para, model }, i) => ({
    i,
    text: model.text,
    style: styleOf(xml, para.node),
    lock: model.lock !== undefined,
    ...(model.lock !== undefined ? { reason: model.lock } : {}),
  }));
}

/** Apply `edits` and return the new file. Every other zip entry keeps its content. */
export async function applyEdits(bytes: Uint8Array, edits: Record<string, unknown>): Promise<Uint8Array> {
  const files = unzipSync(bytes);
  const xml = documentXmlOf(files);
  const next = applyParagraphEdits(xml, edits);
  if (next === xml) return bytes;
  files[DOCUMENT_PATH] = new TextEncoder().encode(next);
  return zipSync(files, { level: 6 });
}

// ---------------------------------------------------------------------------
// Saving to the file, with the old bytes kept so the save can be undone.
// ---------------------------------------------------------------------------

/** The file being edited, as the host reads and writes it. */
export interface DocumentFile {
  read(): Promise<Uint8Array>;
  write(bytes: Uint8Array): Promise<void>;
}

/** The bytes a save replaced. savedDigest is missing when the write failed part way, so it cannot be checked. */
export interface SavedVersion {
  previous: Uint8Array;
  savedDigest?: string;
}

export type SaveResult =
  /** The edits changed nothing. */
  | { status: "unchanged" }
  /** The file changed after the paragraphs were listed, so nothing was written. */
  | { status: "stale" }
  | { status: "saved"; version: SavedVersion }
  /** The write failed. The previous bytes were written back when `version` is undefined. */
  | { status: "failed"; message: string; version?: SavedVersion };

const errorMessage = (err: unknown) => (err instanceof Error ? err.message : String(err));

/**
 * Apply `edits` to the file, if it still matches `listedDigest`. A failed write
 * is undone by writing the previous bytes back.
 */
export async function saveParagraphEdits(file: DocumentFile, edits: Record<string, unknown>, listedDigest: unknown): Promise<SaveResult> {
  const before = await file.read();
  if (listedDigest !== documentDigest(before)) return { status: "stale" };
  const after = await applyEdits(before, edits);
  if (after === before) return { status: "unchanged" };
  try {
    await file.write(after);
  } catch (err) {
    try {
      await file.write(before);
      return { status: "failed", message: `${errorMessage(err)} The previous contents were restored.` };
    } catch {
      return {
        status: "failed",
        message: `${errorMessage(err)} The file may be incomplete. Use "Restore previous version" to bring back its earlier contents.`,
        version: { previous: before },
      };
    }
  }
  return { status: "saved", version: { previous: before, savedDigest: documentDigest(after) } };
}

/**
 * Write a saved version's previous bytes back. Refused when the file no longer
 * holds what was saved, so a later change by someone else is not overwritten.
 */
export async function restoreVersion(file: DocumentFile, version: SavedVersion): Promise<"restored" | "changed"> {
  if (version.savedDigest !== undefined && documentDigest(await file.read()) !== version.savedDigest) return "changed";
  await file.write(version.previous);
  return "restored";
}
