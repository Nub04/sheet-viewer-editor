// Paragraph-level text editing for .docx files. Lists the text of every
// paragraph in word/document.xml and writes edited text back, leaving styles,
// tables, images and everything outside the edited paragraphs untouched.
import JSZip from "jszip";

const PARAGRAPH = /<w:p[ >][\s\S]*?<\/w:p>/g;
const RUN = /<w:r[ >][\s\S]*?<\/w:r>/g;

const unescapeXml = (s: string) =>
  s
    .replace(/&lt;/g, "<")
    .replace(/&gt;/g, ">")
    .replace(/&quot;/g, '"')
    .replace(/&apos;/g, "'")
    .replace(/&amp;/g, "&");

const escapeXml = (s: string) => s.replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;");

/** The visible text of a paragraph: <w:t> text, tabs as \t, breaks as \n. */
function paragraphText(xml: string): string {
  let text = "";
  const token = /<w:t(?:\s[^>]*)?>([^<]*)<\/w:t>|<w:tab\/>|<w:br\/>|<w:br [^>]*\/>/g;
  let m: RegExpExecArray | null;
  while ((m = token.exec(xml))) {
    if (m[1] !== undefined) text += unescapeXml(m[1]);
    else text += m[0].startsWith("<w:tab") ? "\t" : "\n";
  }
  return text;
}

const styleOf = (xml: string) => /<w:pStyle w:val="([^"]+)"/.exec(xml)?.[1] ?? "";

/** Runs holding drawings or fields are never rewritten. */
const isSpecialRun = (xml: string) => /<w:drawing|<w:pict|<w:object|<w:fldChar|<w:instrText/.test(xml);

async function loadDocument(bytes: Uint8Array) {
  const zip = await JSZip.loadAsync(bytes);
  const entry = zip.file("word/document.xml");
  if (!entry) throw new Error("This file has no word/document.xml, so it is not a Word document.");
  return { zip, xml: await entry.async("string") };
}

export interface Paragraph {
  i: number;
  text: string;
  style: string;
  /** Paragraphs that are only a picture are not offered for editing. */
  lock: boolean;
}

export async function listParas(bytes: Uint8Array): Promise<Paragraph[]> {
  const { xml } = await loadDocument(bytes);
  return (xml.match(PARAGRAPH) || []).map((p, i) => {
    const text = paragraphText(p);
    return { i, text, style: styleOf(p), lock: /<w:drawing|<w:pict/.test(p) && text === "" };
  });
}

/** Replace a paragraph's text: the new text goes in the first text run (keeping its formatting) and the other text runs are removed. */
function replaceParagraphText(para: string, text: string): string {
  const runs = para.match(RUN) || [];
  const first = runs.findIndex((r) => /<w:t[ >]/.test(r) && !isSpecialRun(r));
  const lines = text.split("\n");
  const body = lines
    .map(
      (line, li) =>
        line
          .split("\t")
          .map((part, ti) => (ti ? "<w:tab/>" : "") + (part ? `<w:t xml:space="preserve">${escapeXml(part)}</w:t>` : ""))
          .join("") + (li < lines.length - 1 ? "<w:br/>" : ""),
    )
    .join("");
  if (first < 0) return para.replace(/<\/w:p>$/, `<w:r>${body}</w:r></w:p>`);
  const rPr = (/<w:rPr>[\s\S]*?<\/w:rPr>/.exec(runs[first]) || [""])[0];
  let placed = false;
  return para.replace(RUN, (run) => {
    if (!/<w:t[ >]/.test(run) || isSpecialRun(run)) return run;
    if (placed) return "";
    placed = true;
    return `<w:r>${rPr}${body}</w:r>`;
  });
}

/** Apply `edits` (paragraph index -> new text) and return the new file. */
export async function applyEdits(bytes: Uint8Array, edits: Record<string, unknown>): Promise<Uint8Array> {
  const { zip, xml } = await loadDocument(bytes);
  let index = -1;
  const out = xml.replace(PARAGRAPH, (para) => {
    index++;
    const text = edits[index];
    return typeof text !== "string" || text === paragraphText(para) ? para : replaceParagraphText(para, text);
  });
  zip.file("word/document.xml", out);
  return zip.generateAsync({ type: "uint8array", compression: "DEFLATE", compressionOptions: { level: 6 } });
}
