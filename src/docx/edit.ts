// Paragraph-level text editing for Word documents. Lists the text of every
// paragraph in word/document.xml and writes edited text back.
//
// Editing is run-preserving: only the runs that overlap the changed characters
// are rewritten, and every other byte of the document (and every other zip
// entry) is left as it was. Paragraphs whose text cannot be rewritten without
// losing content (fields, pictures, tracked deletions) are listed with
// lock: true and a reason instead.
import { createHash } from "crypto";
import { zipSync } from "fflate";
import { unzipSync } from "../zipGuard";
import { isCompleteZip, replaceEntries } from "./zip";

export { crc32 } from "./zip";

// The panel's draft logic lives in its own import-free module so the webview
// can bundle it; it is re-exported here so the tests reach it.
export * from "./draft";
import { normalizeNewText } from "./draft";

const DOCUMENT_PATH = "word/document.xml";
const SETTINGS_PATH = "word/settings.xml";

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
/** Office Math. Its text is not listed, and it is never entered. */
const MATH_ELEMENTS = new Set(["m:oMath", "m:oMathPara"]);
/** Elements that draw something. Their contents are not text of the paragraph. */
const OBJECT_ELEMENTS = new Set(["w:drawing", "w:pict", "w:object", "mc:AlternateContent", ...MATH_ELEMENTS]);
/** Glyphs and hyphens that the text view does not show as text. */
const GLYPH_ELEMENTS = new Set(["w:sym", "w:noBreakHyphen", "w:softHyphen", "w:ptab", "w:cr"]);
/**
 * Range markers. An edit that spans one would move its end and shrink or empty
 * the range (a comment, a bookmark that a cross-reference points to, an
 * editing permission), so a marker inside the range of text is an anchor.
 */
const RANGE_MARKERS: Record<string, { kind: string; start: boolean }> = {
  "w:bookmarkStart": { kind: "bookmark", start: true },
  "w:bookmarkEnd": { kind: "bookmark", start: false },
  "w:commentRangeStart": { kind: "comment", start: true },
  "w:commentRangeEnd": { kind: "comment", start: false },
  "w:permStart": { kind: "perm", start: true },
  "w:permEnd": { kind: "perm", start: false },
};

const ATTRIBUTE_PATTERNS = new Map<string, RegExp>();

/** The value of attribute `name` on a start tag, written with either quote style. */
function attr(tag: string, name: string): string | undefined {
  let pattern = ATTRIBUTE_PATTERNS.get(name);
  if (!pattern) {
    pattern = new RegExp(`\\s${name.replace(/[.:]/g, "\\$&")}\\s*=\\s*(?:"([^"]*)"|'([^']*)')`);
    ATTRIBUTE_PATTERNS.set(name, pattern);
  }
  const match = pattern.exec(tag);
  return match ? (match[1] ?? match[2]) : undefined;
}

/** An on/off property such as <w:vanish/>: on unless w:val says otherwise. */
const isOn = (tag: string) => !/^(0|false|off)$/i.test(attr(tag, "w:val") ?? "true");

const localName = (name: string) => name.slice(name.indexOf(":") + 1);

/**
 * mc:Fallback repeats the content of mc:Choice, and a reader only uses the
 * first mc:Choice of an mc:AlternateContent, so the other branches are skipped.
 */
function isSkippedBranch(parent: XmlNode, child: XmlNode): boolean {
  if (child.name.charCodeAt(0) !== 109 /* "m" */) return false; // called for every node, so the common case is cheap
  if (child.name === "mc:Fallback") return true;
  return child.name === "mc:Choice" && parent.children.find((c) => c.name === "mc:Choice") !== child;
}

interface ParagraphNode {
  node: XmlNode;
  /** True inside a tracked deletion, whose text is not visible. */
  deleted: boolean;
  /** Set inside a content control whose text must not be edited here. */
  controlLock: string | undefined;
}

/**
 * Why the text of a content control (w:sdt) must not be edited here, or
 * undefined when it may be: text bound to a data store (Word would put the
 * stored value back), a control locked against editing, or placeholder text.
 */
function contentControlLock(xml: string, sdt: XmlNode): string | undefined {
  const props = sdt.children.find((c) => c.name === "w:sdtPr");
  if (!props) return undefined;
  for (const child of props.children) {
    const tag = xml.slice(child.start, child.openEnd);
    switch (localName(child.name)) {
      case "dataBinding":
        return "its text comes from document properties or form data (a bound content control), and Word would put the stored value back.";
      case "lock": {
        const value = attr(tag, "w:val");
        if (value === "contentLocked" || value === "sdtContentLocked") return "it is in a content control that is locked against editing.";
        break;
      }
      case "showingPlcHdr":
        if (isOn(tag)) return "it shows the placeholder text of a content control. Fill it in in Word.";
        break;
    }
  }
  return undefined;
}

/**
 * Every w:p in document order, a paragraph before the paragraphs nested in it
 * (text boxes, content controls). Both listing and saving use this, so indices agree.
 */
function findParagraphs(
  xml: string,
  parent: XmlNode,
  deleted: boolean,
  controlLock: string | undefined,
  out: ParagraphNode[],
): ParagraphNode[] {
  for (const child of parent.children) {
    if (isSkippedBranch(parent, child)) continue;
    if (child.name === "w:p") out.push({ node: child, deleted, controlLock });
    const lock = child.name === "w:sdt" ? (controlLock ?? contentControlLock(xml, child)) : controlLock;
    findParagraphs(xml, child, deleted || DELETION.has(child.name), lock, out);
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
    if (child.name !== "w:r" && !DELETION.has(child.name) && !MATH_ELEMENTS.has(child.name)) walkContent(child, visit);
  }
}

const decodeXml = (text: string) =>
  text.replace(/&(#x[0-9a-fA-F]+|#[0-9]+|amp|lt|gt|quot|apos);/g, (whole, entity: string) => {
    if (entity[0] !== "#") return { amp: "&", lt: "<", gt: ">", quot: '"', apos: "'" }[entity] ?? whole;
    const code = entity[1] === "x" ? parseInt(entity.slice(2), 16) : parseInt(entity.slice(1), 10);
    return code <= 0x10ffff ? String.fromCodePoint(code) : whole;
  });

const escapeXml = (text: string) => text.replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;");

/** Attribute names written on a start tag, e.g. ["w:type", "w:clear"]. */
const attributeNames = (tag: string): string[] => [...tag.matchAll(/([\w:.-]+)\s*=/g)].map((m) => m[1]);

/** A tracked formatting change inside run properties. New text must not claim it. */
const RPR_CHANGE = /<w:rPrChange\b[^>]*\/>|<w:rPrChange\b[^>]*>[\s\S]*?<\/w:rPrChange>/g;
const HIDDEN = /<w:(?:vanish|specVanish)\b[^>]*>/g;

/** True when run properties hide the text (w:vanish or w:specVanish switched on). */
function isHidden(rPr: string): boolean {
  if (!rPr.includes("anish")) return false; // vanish or specVanish; most runs have neither
  for (const match of rPr.replace(RPR_CHANGE, "").matchAll(HIDDEN)) if (isOn(match[0])) return true;
  return false;
}

/** Run properties for a newly inserted run: a copy without the tracked formatting change. */
function newRunProperties(rPr: string): string {
  const stripped = rPr.replace(RPR_CHANGE, "");
  return /^<w:rPr\b[^>]*>\s*<\/w:rPr>$/.test(stripped) || /^<w:rPr\b[^>]*\/>$/.test(stripped) ? "" : stripped;
}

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
  /** The run's text is hidden (w:vanish), so it must not be the source of new text's formatting. */
  hidden: boolean;
  /** Set when the rewrite could not reproduce the run exactly; the reason is shown to the user. */
  unmodelled: string | undefined;
}

const isXmlSpace = (code: number) => code === 0x20 || code === 0x09 || code === 0x0a || code === 0x0d;
const hasEdgeSpace = (text: string) => text !== "" && (isXmlSpace(text.charCodeAt(0)) || isXmlSpace(text.charCodeAt(text.length - 1)));

function describeRun(xml: string, run: XmlNode): RunInfo {
  const info: RunInfo = {
    kind: "other",
    text: "",
    rPr: "",
    hasContent: false,
    hasField: false,
    hasObject: false,
    hasGlyph: false,
    hidden: false,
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
        // A literal carriage return, line feed or tab would come back as a line break or tab element, so keep it locked.
        if (decoded.includes("\r")) info.unmodelled ??= "its text holds a carriage return that the editor cannot keep.";
        else if (decoded.includes("\n") || decoded.includes("\t")) {
          info.unmodelled ??= "its text holds a line feed or tab written as a plain character, which the editor cannot keep.";
        }
        // Without xml:space="preserve", spaces at either end may not be shown, so the text the editor lists may not be what Word shows.
        if (hasEdgeSpace(decoded) && attr(xml.slice(child.start, child.openEnd), "xml:space") !== "preserve") {
          info.unmodelled ??= "its text has spaces at the start or end that the file does not mark to be kept, so Word may not show them.";
        }
        info.text += decoded;
        break;
      }
      case "w:tab":
        info.text += "\t";
        break;
      case "w:br": {
        const tag = xml.slice(child.start, child.openEnd);
        const type = attr(tag, "w:type") ?? "textWrapping";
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
  info.hidden = info.text !== "" && isHidden(info.rPr);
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
   * Model offsets of content that is not text (pictures, equations, footnote
   * marks, tracked deletions, comment and bookmark ends). An edit may not span one of these.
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
      const type = attr(xml.slice(child.start, child.openEnd), "w:fldCharType");
      if (type === "begin") out.push({ offset: child.start, delta: 1 });
      else if (type === "end") out.push({ offset: child.start, delta: -1 });
    }
    collectFieldMarks(child, xml, out);
  }
  return out;
}

/** A range marker met while walking a paragraph. */
interface RangeMark {
  key: string;
  start: boolean;
  offset: number;
  /** Word's own "last edit position" bookmark, which nothing refers to. */
  ignorable: boolean;
}

/**
 * Offsets of range markers that an edit must not cross. A range that opens and
 * closes at the same offset, or Word's _GoBack bookmark, holds no text and is not an anchor.
 */
function rangeAnchors(marks: RangeMark[]): number[] {
  const ignored = new Set<string>();
  for (const mark of marks) {
    if (!mark.start) continue;
    const end = marks.find((m) => !m.start && m.key === mark.key);
    if (mark.ignorable || (end && end.offset === mark.offset)) ignored.add(mark.key);
  }
  return marks.filter((m) => !ignored.has(m.key)).map((m) => m.offset);
}

function modelParagraph(xml: string, para: ParagraphNode, insideField: boolean): ParagraphModel {
  let text = "";
  const segments: Segment[] = [];
  const anchors: number[] = [];
  const marks: RangeMark[] = [];
  let fieldFound = false;
  let objectFound = false;
  let glyphFound = false;
  let mixedFound = false;
  let hiddenFound = false;
  let unmodelled: string | undefined;
  let controlLock = para.controlLock;

  walkContent(para.node, (node) => {
    if (FIELD_ELEMENTS.has(node.name)) fieldFound = true;
    if (node.name === "w:sdt") {
      controlLock ??= contentControlLock(xml, node);
      return;
    }
    const marker = RANGE_MARKERS[node.name];
    if (marker) {
      const tag = xml.slice(node.start, node.openEnd);
      marks.push({
        key: `${marker.kind}:${attr(tag, "w:id") ?? ""}`,
        start: marker.start,
        offset: text.length,
        ignorable: node.name === "w:bookmarkStart" && attr(tag, "w:name") === "_GoBack",
      });
      return;
    }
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
    hiddenFound ||= info.hidden;
    if (info.kind === "mixed") mixedFound = true;
    if (info.kind !== "text" && info.hasContent) anchors.push(text.length);
    if (info.kind === "text") {
      segments.push({ run: node, openTag: xml.slice(node.start, node.openEnd), rPr: info.rPr, text: info.text, start: text.length });
    }
    text += info.text;
  });

  // One by one: a paragraph can hold more marks than a call takes arguments.
  for (const a of rangeAnchors(marks)) anchors.push(a);

  let lock: string | undefined;
  if (para.deleted) lock = "its text is a tracked deletion.";
  else if (fieldFound) lock = "it contains a field (such as a page number, date or cross-reference) whose text Word generates.";
  else if (insideField) lock = "it is part of a field (such as a date or cross-reference) whose result Word regenerates.";
  else if (controlLock) lock = controlLock;
  else if (unmodelled) lock = unmodelled;
  else if (hiddenFound) lock = "it contains hidden text, which new text could take its formatting from and disappear.";
  else if (mixedFound) lock = "its text shares a run with a picture, shape, symbol or other special character.";
  else if (glyphFound) lock = "it contains a symbol, special hyphen or positional tab that the text view does not show.";
  else if (objectFound && text === "") lock = "it holds a picture, equation, shape or text box and no text.";
  return { text, segments, anchors, lock };
}

interface AnalysedParagraph {
  para: ParagraphNode;
  model: ParagraphModel;
}

/**
 * Every paragraph with its text model and lock state. Listing and saving both
 * use this. `documentLock` locks every paragraph (a protected document).
 */
function analyseParagraphs(xml: string, documentLock?: string): AnalysedParagraph[] {
  const root = parseXml(xml);
  const marks = collectFieldMarks(root, xml, []);
  let depth = 0;
  let nextMark = 0;
  return findParagraphs(xml, root, false, undefined, []).map((para) => {
    // Marks are in document order, so every mark before this paragraph has been seen.
    while (nextMark < marks.length && marks[nextMark].offset < para.node.start) {
      depth = Math.max(0, depth + marks[nextMark].delta);
      nextMark++;
    }
    const model = modelParagraph(xml, para, depth > 0);
    if (documentLock && !para.deleted) model.lock = documentLock;
    return { para, model };
  });
}

function styleOf(xml: string, para: XmlNode): string {
  const props = para.children.find((c) => c.name === "w:pPr");
  const style = props?.children.find((c) => c.name === "w:pStyle");
  if (!style) return "";
  return attr(xml.slice(style.start, style.openEnd), "w:val") ?? "";
}

/** Paragraph-mark properties that describe the mark itself (revisions, hiding), not the text typed into it. */
const MARK_ONLY_PROPERTIES = new Set(["w:ins", "w:del", "w:moveFrom", "w:moveTo", "w:rPrChange", "w:vanish", "w:specVanish", "w:webHidden"]);

/**
 * Run properties for text typed into an empty paragraph: the paragraph mark's
 * formatting (pPr/rPr), as Word applies it when typing on a blank formatted line.
 */
function paragraphMarkProperties(xml: string, para: XmlNode): string {
  const props = para.children.find((c) => c.name === "w:pPr");
  const markProps = props?.children.find((c) => c.name === "w:rPr");
  if (!markProps) return "";
  const kept = markProps.children
    .filter((c) => !MARK_ONLY_PROPERTIES.has(c.name))
    .map((c) => xml.slice(c.start, c.end))
    .join("");
  return kept ? `<w:rPr>${kept}</w:rPr>` : "";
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
  if (before) return [{ start: before.run.end, end: before.run.end, text: runXml(before.openTag, newRunProperties(before.rPr), middle) }];
  const after = segments.find((s) => s.start === at);
  if (after) return [{ start: after.run.start, end: after.run.start, text: runXml(after.openTag, newRunProperties(after.rPr), middle) }];

  // The paragraph has no text yet: add a run at its end, formatted like the paragraph mark.
  const node = para.node;
  const run = runXml("<w:r>", paragraphMarkProperties(xml, node), middle);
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
/** True when offset `at` falls between the two halves of a surrogate pair. */
const splitsPair = (s: string, at: number) => at > 0 && at < s.length && isHighSurrogate(s.charCodeAt(at - 1)) && isLowSurrogate(s.charCodeAt(at));

/** One change to a paragraph's text: old characters [from, to) become `text`. */
interface Hunk {
  from: number;
  to: number;
  text: string;
}

/**
 * Limits on the paragraph diff: the most single-character edits it looks for
 * (dozens of replaced words fit easily), and the most character comparisons
 * it makes. An edit beyond either (a long paragraph largely retyped) becomes
 * one change from the first to the last changed character. The trace kept
 * for the result grows with the square of the edits: at most about 4 MB.
 */
const MAX_DIFF_EDITS = 1000;
const MAX_DIFF_WORK = 20_000_000;

/**
 * The changes that turn `a` into `b`, as separate hunks with unchanged text
 * between them, so the characters between two edits are never rewritten.
 */
function diffHunks(a: string, b: string): Hunk[] {
  const { prefix, suffix } = commonAffixes(a, b);
  const aEnd = a.length - suffix;
  const bEnd = b.length - suffix;
  const whole: Hunk[] = [{ from: prefix, to: aEnd, text: b.slice(prefix, bEnd) }];
  if (prefix === aEnd || prefix === bEnd) return whole; // a plain insertion or deletion
  const inner = myersHunks(a, prefix, aEnd, b, prefix, bEnd, MAX_DIFF_EDITS, MAX_DIFF_WORK);
  if (!inner) return whole;
  // A hunk edge between the halves of a surrogate pair moves outwards (the text
  // beside it is equal in both strings), and hunks that then touch are merged.
  const hunks: { aFrom: number; aTo: number; bFrom: number; bTo: number }[] = [];
  for (const h of inner) {
    if (splitsPair(a, h.aFrom) || splitsPair(b, h.bFrom)) {
      h.aFrom--;
      h.bFrom--;
    }
    if (splitsPair(a, h.aTo) || splitsPair(b, h.bTo)) {
      h.aTo++;
      h.bTo++;
    }
    const last = hunks[hunks.length - 1];
    if (last && h.aFrom <= last.aTo) {
      last.aTo = h.aTo;
      last.bTo = h.bTo;
    } else hunks.push(h);
  }
  return hunks.map((h) => ({ from: h.aFrom, to: h.aTo, text: b.slice(h.bFrom, h.bTo) }));
}

/**
 * Myers' O(ND) difference of a[aStart, aEnd) and b[bStart, bEnd), as the
 * changed ranges between the runs of equal characters, in order. Undefined
 * when more than `maxEdits` single-character edits or more than `maxWork`
 * steps are needed.
 */
function myersHunks(
  a: string,
  aStart: number,
  aEnd: number,
  b: string,
  bStart: number,
  bEnd: number,
  maxEdits: number,
  maxWork: number,
): { aFrom: number; aTo: number; bFrom: number; bTo: number }[] | undefined {
  const n = aEnd - aStart;
  const m = bEnd - bStart;
  const max = Math.min(n + m, maxEdits);
  const offset = max + 1;
  const v = new Int32Array(2 * max + 3);
  // trace[d] is v for diagonals -d..d before step d, so it holds 2d+1 values.
  const trace: Int32Array[] = [];
  let work = 0;
  for (let d = 0; d <= max; d++) {
    trace.push(v.slice(offset - d, offset + d + 1));
    for (let k = -d; k <= d; k += 2) {
      let x = k === -d || (k !== d && v[offset + k - 1] < v[offset + k + 1]) ? v[offset + k + 1] : v[offset + k - 1] + 1;
      let y = x - k;
      const from = x;
      while (x < n && y < m && a.charCodeAt(aStart + x) === b.charCodeAt(bStart + y)) {
        x++;
        y++;
      }
      work += x - from + 1;
      v[offset + k] = x;
      if (x >= n && y >= m) return hunksFromTrace(trace, d, n, m, aStart, bStart);
    }
    if (work > maxWork) return undefined;
  }
  return undefined;
}

/** Walks the Myers trace back from the end and returns the gaps between the equal runs. */
function hunksFromTrace(
  trace: Int32Array[],
  edits: number,
  n: number,
  m: number,
  aStart: number,
  bStart: number,
): { aFrom: number; aTo: number; bFrom: number; bTo: number }[] {
  const equal: [number, number, number][] = []; // [a offset, b offset, length], last first
  let x = n;
  let y = m;
  for (let d = edits; d > 0; d--) {
    const v = trace[d]; // diagonal j is at v[j + d]
    const k = x - y;
    const prevK = k === -d || (k !== d && v[k - 1 + d] < v[k + 1 + d]) ? k + 1 : k - 1;
    const prevX = v[prevK + d];
    const snakeX = prevK === k + 1 ? prevX : prevX + 1; // where the equal run after this edit starts
    if (x > snakeX) equal.push([snakeX, snakeX - k, x - snakeX]);
    x = prevX;
    y = prevX - prevK;
  }
  if (x > 0) equal.push([0, 0, x]);
  equal.reverse();
  const hunks: { aFrom: number; aTo: number; bFrom: number; bTo: number }[] = [];
  let ax = 0;
  let by = 0;
  for (const [ea, eb, len] of [...equal, [n, m, 0] as [number, number, number]]) {
    if (ea > ax || eb > by) hunks.push({ aFrom: aStart + ax, aTo: aStart + ea, bFrom: bStart + by, bTo: bStart + eb });
    ax = ea + len;
    by = eb + len;
  }
  return hunks;
}

/** How far a hunk may slide while describing the same change; bounds the work on long runs of one character. */
const MAX_SLIDE = 256;

/**
 * The same change one character to the left: old [from-1, to-1) becomes the
 * character before plus the text minus its last character. Valid when the last
 * character of the change equals the old character at to-1 (for a deletion,
 * when the old characters at from-1 and to-1 are equal).
 */
function slideLeft(s: string, h: Hunk, lo: number): Hunk | undefined {
  if (h.from - 1 < lo) return undefined;
  const last = h.text === "" ? s.charCodeAt(h.from - 1) : h.text.charCodeAt(h.text.length - 1);
  if (last !== s.charCodeAt(h.to - 1)) return undefined;
  return { from: h.from - 1, to: h.to - 1, text: h.text === "" ? "" : s[h.from - 1] + h.text.slice(0, -1) };
}

/** The same change one character to the right (the mirror of slideLeft). */
function slideRight(s: string, h: Hunk, hi: number): Hunk | undefined {
  if (h.to + 1 > hi) return undefined;
  const first = h.text === "" ? s.charCodeAt(h.to) : h.text.charCodeAt(0);
  if (first !== s.charCodeAt(h.from)) return undefined;
  return { from: h.from + 1, to: h.to + 1, text: h.text === "" ? "" : h.text.slice(1) + s[h.to] };
}

/**
 * Where to put a change that could equally sit a few characters to the left or
 * right (typing " and" after "here" next to " continues" can be read as an
 * insertion on either side of the space). The text view does not show
 * pictures, footnote marks or bookmarks, so the change is moved to end right
 * at such an anchor when it can: it then attaches to the text before the
 * anchor, which is the panel's documented rule. Otherwise it stays where the
 * diff put it, or moves to the nearest place that does not cross an anchor.
 */
function placeHunk(s: string, h: Hunk, lo: number, hi: number, anchors: readonly number[]): Hunk {
  if (anchors.length === 0) return h;
  const candidates: Hunk[] = [h];
  for (let c: Hunk | undefined = h, i = 0; i < MAX_SLIDE && (c = slideLeft(s, c, lo)); i++) candidates.push(c);
  for (let c: Hunk | undefined = h, i = 0; i < MAX_SLIDE && (c = slideRight(s, c, hi)); i++) candidates.push(c);
  if (candidates.length === 1) return h;
  const usable = candidates.filter(
    (c) =>
      !anchors.some((at) => c.from < at && at < c.to) &&
      !splitsPair(s, c.from) &&
      !splitsPair(s, c.to) &&
      !isLowSurrogate(c.text.charCodeAt(0)) &&
      !isHighSurrogate(c.text.charCodeAt(c.text.length - 1)),
  );
  if (usable.length === 0) return h;
  const atAnchor = usable.filter((c) => anchors.includes(c.to));
  const pool = atAnchor.length > 0 ? atAnchor : usable.includes(h) ? [h] : usable;
  return pool.reduce((best, c) => (Math.abs(c.from - h.from) < Math.abs(best.from - h.from) ? c : best));
}

/**
 * Merges hunks split by a short run of equal characters, as diff tools do for
 * readability, when the run is no longer than the changes on both sides of it.
 * Only two kinds of merge happen, so no character ever moves into another run:
 * - two hunks that would each put their text into the same run on their own
 *   (an insertion at a run boundary belongs to the run before it, as insertAt
 *   places it), where merging changes nothing about formatting;
 * - across an anchor (a picture, footnote mark, comment or bookmark), so that
 *   retyping a phrase around one counts as one change and is refused, instead
 *   of a scatter of letters that happen to match leaving the anchor among them.
 * Two separate edits with real text between them always stay separate.
 */
function mergeCloseHunks(old: string, hunks: Hunk[], model: ParagraphModel): Hunk[] {
  const size = (h: Hunk) => Math.max(h.to - h.from, h.text.length);
  const { segments } = model;
  /** The one run whose formatting a hunk's text takes on its own, if there is one. */
  const runOf = (h: Hunk): Segment | undefined => {
    if (h.from < h.to) return segments.find((s) => s.start <= h.from && h.to <= s.start + s.text.length);
    return (
      segments.find((s) => s.start < h.from && h.from < s.start + s.text.length) ??
      segments.find((s) => s.start + s.text.length === h.from) ??
      segments.find((s) => s.start === h.from)
    );
  };
  const acrossAnchor = (from: number, to: number) => model.anchors.some((at) => from < at && at < to);
  const out: Hunk[] = [];
  for (const hunk of hunks) {
    let h = hunk;
    while (out.length > 0) {
      const last = out[out.length - 1];
      const gap = h.from - last.to;
      if (gap > size(last) || gap > size(h)) break;
      const run = runOf(last);
      if (!(run && run === runOf(h)) && !acrossAnchor(last.from, h.to)) break;
      out.pop();
      h = { from: last.from, to: h.to, text: last.text + old.slice(last.to, h.from) + h.text };
    }
    out.push(h);
  }
  return out;
}

/** The hunks of an edit, each moved next to an anchor where the text allows (see placeHunk). */
function planHunks(old: string, next: string, model: ParagraphModel): Hunk[] {
  const hunks = mergeCloseHunks(old, diffHunks(old, next), model);
  for (let i = 0; i < hunks.length; i++) {
    const lo = i > 0 ? hunks[i - 1].to + 1 : 0;
    const hi = i + 1 < hunks.length ? hunks[i + 1].from - 1 : old.length;
    hunks[i] = placeHunk(old, hunks[i], lo, hi, model.anchors);
  }
  return hunks;
}

function planParagraphEdit(xml: string, para: ParagraphNode, model: ParagraphModel, next: string, number: number): Splice[] {
  const { segments } = model;
  const splices: Splice[] = [];
  // Every change to one run is collected first, so the run is rewritten once.
  const runEdits = new Map<Segment, Hunk[]>();
  const editRun = (seg: Segment, from: number, to: number, text: string) => {
    const list = runEdits.get(seg) ?? [];
    list.push({ from: from - seg.start, to: to - seg.start, text });
    runEdits.set(seg, list);
  };
  for (const h of planHunks(model.text, next, model)) {
    // Content strictly inside the changed text would be lost or moved, so the edit is refused.
    if (model.anchors.some((at) => h.from < at && at < h.to)) {
      throw new Error(
        `Paragraph ${number} can't be edited across a picture, equation, footnote mark, comment, bookmark or tracked deletion. Edit the text on each side of it separately.`,
      );
    }
    if (h.from < h.to) {
      // The first overlapping run keeps its outer characters and takes the new
      // text with its own formatting; the other runs lose the changed characters.
      const overlapping = segments.filter((s) => s.start < h.to && s.start + s.text.length > h.from);
      // Every changed character comes from a text run, so there is always a first run.
      if (overlapping.length === 0) throw new Error("Internal error: the changed text does not belong to any run.");
      overlapping.forEach((s, j) => editRun(s, Math.max(h.from, s.start), Math.min(h.to, s.start + s.text.length), j === 0 ? h.text : ""));
      continue;
    }
    const inside = segments.find((s) => s.start < h.from && h.from < s.start + s.text.length);
    if (inside) editRun(inside, h.from, h.from, h.text);
    else for (const s of insertAt(xml, para, segments, h.from, h.text)) splices.push(s);
  }
  for (const [seg, edits] of runEdits) {
    let text = seg.text;
    // Right to left, so the offsets of the edits not yet applied stay valid.
    for (const e of edits.sort((p, q) => q.from - p.from)) text = text.slice(0, e.from) + e.text + text.slice(e.to);
    splices.push(replaceRun(seg, text));
  }
  return splices;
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

/**
 * Apply `edits` (paragraph index -> new text) to the document XML string.
 * `documentLock`, when set, refuses every change (a protected document).
 */
export function applyParagraphEdits(xml: string, edits: Record<string, unknown>, documentLock?: string): string {
  const paragraphs = analyseParagraphs(xml, documentLock);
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
    for (const s of planParagraphEdit(xml, para, model, next, index + 1)) splices.push(s);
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
  /** Word's paragraph id (w14:paraId), when the file has one, so typed text can follow its paragraph. */
  id?: string;
}

export interface DocumentListing {
  paras: Paragraph[];
  /** A note for the whole document, such as track changes being on. */
  warning?: string;
}

/** Inflates only the parts the editor reads. */
const readParts = (bytes: Uint8Array) =>
  unzipSync(bytes, { filter: (file) => file.name === DOCUMENT_PATH || file.name === SETTINGS_PATH });

function documentXmlOf(files: Record<string, Uint8Array>): string {
  const entry = files[DOCUMENT_PATH];
  if (!entry) throw new Error("This file has no word/document.xml, so it is not a Word document.");
  return new TextDecoder("utf-8", { fatal: true }).decode(entry);
}

const PROTECTION_REASONS: Record<string, string> = {
  readOnly: "the document is protected as read-only in Word.",
  comments: "the document is protected in Word so that only comments can be added.",
  trackedChanges: "the document is protected in Word so that every change is tracked, and edits saved here would not be.",
  forms: "the document is protected in Word so that only its form fields can be filled in.",
};

/** Document-wide restrictions from word/settings.xml: enforced protection locks everything; track changes gives a warning. */
export function documentRestrictions(settingsXml: string | undefined): { lock?: string; warning?: string } {
  if (!settingsXml) return {};
  const result: { lock?: string; warning?: string } = {};
  const protection = /<w:documentProtection\b[^>]*>/.exec(settingsXml)?.[0];
  if (protection) {
    const enforced = /^(1|true|on)$/i.test(attr(protection, "w:enforcement") ?? "");
    const kind = attr(protection, "w:edit") ?? "none";
    if (enforced && kind !== "none") result.lock = PROTECTION_REASONS[kind] ?? "the document is protected against editing in Word.";
  }
  const tracking = /<w:trackRevisions\b[^>]*>/.exec(settingsXml)?.[0];
  if (tracking && isOn(tracking)) {
    result.warning = "Track changes is on in this document, but edits saved here are written directly and are not tracked.";
  }
  return result;
}

const restrictionsOf = (files: Record<string, Uint8Array>) =>
  documentRestrictions(files[SETTINGS_PATH] ? new TextDecoder("utf-8").decode(files[SETTINGS_PATH]) : undefined);

/** Hash of the file bytes, used to detect a change on disk between listing and saving. */
export function documentDigest(bytes: Uint8Array): string {
  return createHash("sha256").update(bytes).digest("hex");
}

/** The paragraphs of the document and any document-wide warning. */
export async function listDocument(bytes: Uint8Array): Promise<DocumentListing> {
  const files = readParts(bytes);
  const xml = documentXmlOf(files);
  const { lock, warning } = restrictionsOf(files);
  const paras = analyseParagraphs(xml, lock).map(({ para, model }, i) => {
    const id = attr(xml.slice(para.node.start, para.node.openEnd), "w14:paraId");
    return {
      i,
      text: model.text,
      style: styleOf(xml, para.node),
      lock: model.lock !== undefined,
      ...(model.lock !== undefined ? { reason: model.lock } : {}),
      ...(id ? { id } : {}),
    };
  });
  return warning ? { paras, warning } : { paras };
}

export async function listParas(bytes: Uint8Array): Promise<Paragraph[]> {
  return (await listDocument(bytes)).paras;
}

/**
 * Apply `edits` and return the new file. Only word/document.xml is rewritten:
 * every other entry is copied byte for byte, still compressed.
 */
export async function applyEdits(bytes: Uint8Array, edits: Record<string, unknown>): Promise<Uint8Array> {
  const files = readParts(bytes);
  const xml = documentXmlOf(files);
  const next = applyParagraphEdits(xml, edits, restrictionsOf(files).lock);
  if (next === xml) return bytes;
  const documentBytes = new TextEncoder().encode(next);
  return replaceEntries(bytes, new Map([[DOCUMENT_PATH, documentBytes]])) ?? rebuildPackage(bytes, documentBytes);
}

/**
 * The slow path for archives replaceEntries does not handle: inflate everything and zip it again.
 * fflate holds the entries in a plain object keyed by name, where an entry named __proto__ would
 * become the object's prototype: it would be dropped and junk written in its place. Of two
 * entries with one name only the last would be kept. Such an archive is refused instead.
 */
function rebuildPackage(bytes: Uint8Array, documentBytes: Uint8Array): Uint8Array {
  const seen = new Set<string>();
  const files: Record<string, Uint8Array> = unzipSync(bytes, {
    filter: (f) => {
      if (f.name === "__proto__") {
        throw new Error(
          'This file has a part named "__proto__" in a zip layout that has to be rebuilt to save, and the rebuild would lose that part. It was not saved.',
        );
      }
      if (seen.has(f.name)) {
        throw new Error(
          "This file has two parts with the same name in a zip layout that has to be rebuilt to save, and the rebuild would keep only one of them. It was not saved.",
        );
      }
      seen.add(f.name);
      return true;
    },
  });
  files[DOCUMENT_PATH] = documentBytes;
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

/**
 * The bytes a save replaced, and how to tell that the file still holds what
 * our own writes left there (so writing them back overwrites nobody's work).
 */
export interface SavedVersion {
  previous: Uint8Array;
  /** Digests of the file states our own writes left: the saved bytes, and what was found after a write of ours failed. */
  ours: string[];
  /**
   * Set when a write of ours failed and the file could not be read back, so
   * what that write left is unknown. A file that is not a complete zip is then
   * taken to be that partial write: a save by anyone else leaves a complete one.
   */
  unseen: boolean;
}

export type SaveResult =
  /** The edits changed nothing. */
  | { status: "unchanged" }
  /** The file changed after the paragraphs were listed, so nothing was written. */
  | { status: "stale" }
  | { status: "saved"; version: SavedVersion }
  /** The write failed. `version` is set only when the file was left changed and the previous bytes can be put back. */
  | { status: "failed"; message: string; version?: SavedVersion };

const errorMessage = (err: unknown) => (err instanceof Error ? err.message : String(err));

/** The message as a sentence, so advice can follow it. */
function asSentence(message: string): string {
  const text = message.trim() || "The file could not be written.";
  return /[.!?]$/.test(text) ? text : `${text}.`;
}

/** The file as it is now, or undefined when it cannot be read. */
async function readOrUndefined(file: DocumentFile): Promise<Uint8Array | undefined> {
  try {
    return await file.read();
  } catch {
    return undefined;
  }
}

const sameBytes = (a: Uint8Array, b: Uint8Array) => a.length === b.length && isStartOf(a, b);

/** True when `bytes` is `whole` or the start of it: what a write of `whole` cut short leaves. */
function isStartOf(bytes: Uint8Array, whole: Uint8Array): boolean {
  if (bytes.length > whole.length) return false;
  return Buffer.from(bytes.buffer, bytes.byteOffset, bytes.byteLength).equals(Buffer.from(whole.buffer, whole.byteOffset, bytes.length));
}

/**
 * True when the file holds what our own writes left there: the saved bytes, a
 * state recorded after a failed write, or the previous bytes in full or in part
 * (a restore that was cut short). Anything else is someone else's change.
 */
function holdsOurWrite(bytes: Uint8Array, version: SavedVersion): boolean {
  if (isStartOf(bytes, version.previous)) return true;
  if (version.ours.includes(documentDigest(bytes))) return true;
  return version.unseen && !isCompleteZip(bytes);
}

/** After a write of ours threw: remember what it left on disk, so a later restore accepts it. Returns the file as read. */
async function noteFailedWrite(file: DocumentFile, version: SavedVersion): Promise<Uint8Array | undefined> {
  const now = await readOrUndefined(file);
  if (now === undefined) version.unseen = true;
  else if (!holdsOurWrite(now, version)) version.ours.push(documentDigest(now));
  return now;
}

/**
 * Apply `edits` to the file, if it still matches `listedDigest`.
 *
 * When the write fails, the file is read back first: a locked or read-only
 * file is usually left exactly as it was, and then nothing more is done. If
 * the file did change, the previous bytes are written back. Only when that
 * also fails is a version returned, which knows every state our writes left
 * (or that one could not be seen), so a later restore puts the previous bytes
 * back over our own partial write but never over a file someone else changed.
 */
export async function saveParagraphEdits(file: DocumentFile, edits: Record<string, unknown>, listedDigest: unknown): Promise<SaveResult> {
  const before = await file.read();
  const beforeDigest = documentDigest(before);
  if (listedDigest !== beforeDigest) return { status: "stale" };
  const after = await applyEdits(before, edits);
  if (after === before) return { status: "unchanged" };
  const version: SavedVersion = { previous: before, ours: [documentDigest(after)], unseen: false };
  try {
    await file.write(after);
  } catch (err) {
    const reason = asSentence(errorMessage(err));
    const left = await noteFailedWrite(file, version);
    if (left !== undefined && sameBytes(left, before)) return { status: "failed", message: `${reason} The file was not changed.` };
    try {
      await file.write(before);
      return { status: "failed", message: `${reason} The previous contents were written back.` };
    } catch {
      const now = await noteFailedWrite(file, version);
      if (now !== undefined && sameBytes(now, before)) return { status: "failed", message: `${reason} The file was not changed.` };
      return {
        status: "failed",
        message: `${reason} The file may be incomplete. Use "Restore previous version" to bring back its earlier contents.`,
        version,
      };
    }
  }
  return { status: "saved", version };
}

/**
 * Write a saved version's previous bytes back. Refused ("changed") when the
 * file holds something our own writes did not leave, so a later change by
 * someone else is not overwritten. A restore whose write fails records what it
 * left, so trying again works.
 */
export async function restoreVersion(file: DocumentFile, version: SavedVersion): Promise<"restored" | "changed"> {
  if (!holdsOurWrite(await file.read(), version)) return "changed";
  try {
    await file.write(version.previous);
  } catch (err) {
    await noteFailedWrite(file, version);
    throw err;
  }
  return "restored";
}

/**
 * A save that can be undone, as the editing session hands it out. It holds no
 * file bytes: the session keeps those for the latest save only, so an undo
 * offer that is never answered pins nothing.
 */
export interface SaveTicket {
  readonly id: number;
}

export type SessionSaveResult =
  | { status: "unchanged" }
  | { status: "stale" }
  | { status: "saved"; ticket: SaveTicket }
  | { status: "failed"; message: string; ticket?: SaveTicket };

/**
 * The editing session of one open document. Listing, saving and undoing run
 * one at a time, in order, so an undo cannot interleave with a save, and the
 * session keeps the previous bytes of the latest save only (the only one that
 * can be undone). Older saves answer "superseded"; after dispose(), "closed",
 * except a save that failed partway, or one whose undo failed: the file may be
 * incomplete, so its previous bytes are kept until they are restored.
 */
export class EditSession {
  private tail: Promise<unknown> = Promise.resolve();
  private latest: { id: number; version: SavedVersion; failed: boolean } | undefined;
  private nextId = 1;
  private closed = false;

  constructor(private readonly file: DocumentFile) {}

  private serial<T>(task: () => Promise<T>): Promise<T> {
    const result = this.tail.then(task, task);
    this.tail = result.catch(() => undefined);
    return result;
  }

  /** The paragraphs of the file as it is now, with the digest a save must quote. */
  list(): Promise<DocumentListing & { digest: string }> {
    return this.serial(async () => {
      const bytes = await this.file.read();
      return { ...(await listDocument(bytes)), digest: documentDigest(bytes) };
    });
  }

  save(edits: Record<string, unknown>, listedDigest: unknown): Promise<SessionSaveResult> {
    return this.serial(async (): Promise<SessionSaveResult> => {
      const result = await saveParagraphEdits(this.file, edits, listedDigest);
      if (result.status === "unchanged" || result.status === "stale") return result;
      if (result.status === "failed" && !result.version) return { status: "failed", message: result.message };
      // A newer save replaces the latest one, and with it the bytes the older one kept.
      const ticket = this.keep(result.version!, result.status === "failed");
      return result.status === "saved" ? { status: "saved", ticket } : { status: "failed", message: result.message, ticket };
    });
  }

  private keep(version: SavedVersion, failed: boolean): SaveTicket {
    const id = this.nextId++;
    if (!this.closed || failed) this.latest = { id, version, failed };
    return { id };
  }

  /** Undo the save `ticket` stands for. Only the latest save can be undone, and only once. */
  restore(ticket: SaveTicket): Promise<"restored" | "changed" | "superseded" | "closed"> {
    return this.serial(async () => {
      if (this.latest?.id !== ticket.id) return this.closed ? "closed" : "superseded";
      const latest = this.latest;
      let result: "restored" | "changed";
      try {
        result = await restoreVersion(this.file, latest.version);
      } catch (err) {
        // The write of the previous bytes failed, perhaps partway: the file may now be incomplete,
        // so they are kept as a failed save's are, past dispose(), until a restore succeeds.
        latest.failed = true;
        throw err;
      }
      if (result === "restored") this.latest = undefined;
      return result;
    });
  }

  /**
   * The preview closed: release the bytes kept for undoing a save, so pending
   * undo offers answer "closed". The bytes of a save that failed partway, or
   * of one whose undo failed, stay until restored, because the file may be
   * incomplete without them.
   */
  dispose(): void {
    this.closed = true;
    if (!this.latest?.failed) this.latest = undefined;
  }

  /** Whether it keeps the bytes of a save that failed partway, or of one whose undo failed, which only it can restore. */
  get keepsFailedSave(): boolean {
    return this.latest?.failed === true;
  }
}
