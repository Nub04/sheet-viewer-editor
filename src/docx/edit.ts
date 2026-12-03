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
import { replaceEntries } from "./zip";

export { crc32 } from "./zip";

// The panel's draft logic lives in its own import-free module so the webview
// can bundle it; it is re-exported here so the tests reach it.
export * from "./draft";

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

/** Characters XML 1.0 forbids. Text pasted from Word can carry them (for example vertical tabs). */
const ILLEGAL_XML_CHARS = /[\u0000-\u0008\u000B\u000C\u000E-\u001F￾￿]/g;

/** Line endings become "\n" (the model's line break) and illegal characters are dropped. */
const normalizeNewText = (text: string) => text.replace(/\r\n?/g, "\n").replace(ILLEGAL_XML_CHARS, "");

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

  anchors.push(...rangeAnchors(marks));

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

function planParagraphEdit(xml: string, para: ParagraphNode, model: ParagraphModel, next: string, number: number): Splice[] {
  const { prefix, suffix } = commonAffixes(model.text, next);
  const oldEnd = model.text.length - suffix;
  // Content strictly inside the changed text would be lost or moved, so the edit is refused.
  if (model.anchors.some((at) => prefix < at && at < oldEnd)) {
    throw new Error(
      `Paragraph ${number} can't be edited across a picture, equation, footnote mark, comment, bookmark or tracked deletion. Edit the text on each side of it separately.`,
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
  const paras = analyseParagraphs(xml, lock).map(({ para, model }, i) => ({
    i,
    text: model.text,
    style: styleOf(xml, para.node),
    lock: model.lock !== undefined,
    ...(model.lock !== undefined ? { reason: model.lock } : {}),
  }));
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
  return replaceEntries(bytes, { [DOCUMENT_PATH]: documentBytes }) ?? rebuildPackage(bytes, documentBytes);
}

/** The slow path for archives replaceEntries does not handle: inflate everything and zip it again. */
function rebuildPackage(bytes: Uint8Array, documentBytes: Uint8Array): Uint8Array {
  const files: Record<string, Uint8Array> = unzipSync(bytes);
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

/** The bytes a save replaced, and the digest the file must still have for them to be written back. */
export interface SavedVersion {
  previous: Uint8Array;
  savedDigest: string;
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

/** Digest of the file as it is now, or undefined when it cannot be read. */
async function digestOnDisk(file: DocumentFile): Promise<string | undefined> {
  try {
    return documentDigest(await file.read());
  } catch {
    return undefined;
  }
}

/**
 * Apply `edits` to the file, if it still matches `listedDigest`.
 *
 * When the write fails, the file is read back first: a locked or read-only
 * file is usually left exactly as it was, and then nothing more is done. If
 * the file did change, the previous bytes are written back. Only when that
 * also fails is a version returned, carrying the digest of what is on disk
 * now, so a later restore never overwrites a file that changed again.
 */
export async function saveParagraphEdits(file: DocumentFile, edits: Record<string, unknown>, listedDigest: unknown): Promise<SaveResult> {
  const before = await file.read();
  const beforeDigest = documentDigest(before);
  if (listedDigest !== beforeDigest) return { status: "stale" };
  const after = await applyEdits(before, edits);
  if (after === before) return { status: "unchanged" };
  try {
    await file.write(after);
  } catch (err) {
    const reason = asSentence(errorMessage(err));
    if ((await digestOnDisk(file)) === beforeDigest) return { status: "failed", message: `${reason} The file was not changed.` };
    try {
      await file.write(before);
      return { status: "failed", message: `${reason} The previous contents were written back.` };
    } catch {
      const onDisk = await digestOnDisk(file);
      if (onDisk === beforeDigest) return { status: "failed", message: `${reason} The file was not changed.` };
      return {
        status: "failed",
        message: `${reason} The file may be incomplete. Use "Restore previous version" to bring back its earlier contents.`,
        // When the file cannot even be read, a restore is allowed only if it turns out to hold the new bytes in full.
        version: { previous: before, savedDigest: onDisk ?? documentDigest(after) },
      };
    }
  }
  return { status: "saved", version: { previous: before, savedDigest: documentDigest(after) } };
}

/**
 * Write a saved version's previous bytes back. Refused when the file no longer
 * holds what the save left there, so a later change by someone else is not overwritten.
 */
export async function restoreVersion(file: DocumentFile, version: SavedVersion): Promise<"restored" | "changed"> {
  if (documentDigest(await file.read()) !== version.savedDigest) return "changed";
  await file.write(version.previous);
  return "restored";
}

/**
 * The editing session of one open document. Listing, saving and undoing run
 * one at a time, in order, so an undo cannot interleave with a save, and the
 * session remembers which save is the latest (the only one that can be undone).
 */
export class EditSession {
  private tail: Promise<unknown> = Promise.resolve();
  private latest: SavedVersion | undefined;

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

  save(edits: Record<string, unknown>, listedDigest: unknown): Promise<SaveResult> {
    return this.serial(async () => {
      const result = await saveParagraphEdits(this.file, edits, listedDigest);
      if (result.status === "saved") this.latest = result.version;
      else if (result.status === "failed" && result.version) this.latest = result.version;
      return result;
    });
  }

  /** Undo `version`. "superseded" when a later save has replaced it, so only the latest can be undone. */
  restore(version: SavedVersion): Promise<"restored" | "changed" | "superseded"> {
    return this.serial(async () => {
      if (this.latest !== version) return "superseded";
      const result = await restoreVersion(this.file, version);
      if (result === "restored") this.latest = undefined;
      return result;
    });
  }
}
