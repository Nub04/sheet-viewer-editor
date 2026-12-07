// How much formula text SheetJS would make of a workbook's shared formulas, counted before
// it reads the workbook (fix round 1 of the security review of 2026-12-06, finding 2).
import { inflateSync } from "fflate";
import { zipDirectory, type ZipDirectoryEntry } from "../zipGuard";
import { MAX_SHARED_FORMULA_CHARS, MAX_WORKBOOK_PART_BYTES, countText } from "./limits";

/** An <f> start tag, self-closing or not, under any prefix. */
const F_TAG = /<((?:[\w.-]+:)?)f\b([^<>]*?)(\/?)>/g;
/** The end tag SheetJS takes as the end of an <f> element's text. */
const F_END = /<\/(?:[\w.-]+:)?f\s*>/g;
/** The si attribute, quoted either way, under any prefix. */
const SI_ATTR = /(?:^|\s)(?:[\w.-]+:)?si\s*=\s*(?:"([^"]*)"|'([^']*)')/;
/** Anything that could be a cell reference SheetJS shifts (a superset of its own pattern). */
const CELL_REF = /\$?[A-Za-z]{1,3}\$?\d{1,7}/g;
/** XML entities and _xHHHH_ escapes, which SheetJS decodes before it shifts a formula. */
const ESCAPE = /&(quot|apos|gt|lt|amp);|&#(x?)([\da-fA-F]+);|_x([\da-fA-F]{4})_/gi;
const NAMED: Record<string, string> = { quot: '"', apos: "'", gt: ">", lt: "<", amp: "&" };

function unescaped(text: string): string {
  return text.replace(ESCAPE, (whole, named?: string, x?: string, digits?: string, code?: string) => {
    if (named) return NAMED[named.toLowerCase()];
    const n = code !== undefined ? parseInt(code, 16) : parseInt(digits!, x ? 16 : 10);
    return n >= 0 && n <= 0x10ffff ? String.fromCodePoint(n) : whole;
  });
}

function references(text: string): number {
  let n = 0;
  CELL_REF.lastIndex = 0;
  while (CELL_REF.exec(text)) n++;
  return n;
}

/** The most characters a shifted copy of the master text `content` can have. */
function grownLength(content: string): number {
  const text = unescaped(content);
  return Math.max(content.length + 9 * references(content), text.length + 9 * references(text));
}

/**
 * The characters of formula text SheetJS 0.20.3 can make of one sheet part's shared
 * formulas: for each dependent, the grown length of the longest master of its si in the
 * part. A master is an <f> with text and t="shared" (in double quotes) in its element, as
 * SheetJS tests; a dependent is an empty or self-closing <f> with an si. SheetJS also
 * needs t="shared" on an empty one and no prefix on a self-closing one; both are counted
 * anyway, and so is a dependent that comes before its master. Linear in the text.
 */
export function sharedFormulaChars(xml: string): number {
  const longest = new Map<number, number>();
  const dependents = new Map<number, number>();
  let closes = true;
  F_TAG.lastIndex = 0;
  for (let m = F_TAG.exec(xml); m; m = F_TAG.exec(xml)) {
    const attrs = m[2];
    const siMatch = SI_ATTR.exec(attrs);
    const si = siMatch ? parseInt(siMatch[1] ?? siMatch[2], 10) : undefined;
    let content = "";
    if (!m[3]) {
      // An element with no end tag after it has no text for SheetJS; once one has none,
      // none after it does, so the search for an end tag runs over the text once.
      if (!closes) continue;
      F_END.lastIndex = F_TAG.lastIndex;
      const end = F_END.exec(xml);
      if (!end) {
        closes = false;
        continue;
      }
      content = xml.slice(F_TAG.lastIndex, end.index);
      F_TAG.lastIndex = end.index;
    }
    if (si === undefined) continue;
    if (content === "") dependents.set(si, (dependents.get(si) ?? 0) + 1);
    else if (attrs.includes('t="shared"') || content.includes('t="shared"')) longest.set(si, Math.max(longest.get(si) ?? 0, grownLength(content)));
  }
  let total = 0;
  for (const [si, n] of dependents) total += n * (longest.get(si) ?? 0);
  return total;
}

/** The data of one entry, refused unless it holds exactly the size its record declares. */
function entryData(bytes: Uint8Array, entry: ZipDirectoryEntry): Uint8Array | undefined {
  const data = bytes.subarray(entry.dataStart, entry.dataStart + entry.compressedSize);
  let out: Uint8Array;
  if (entry.compression === 0) out = data;
  else if (entry.compression === 8) {
    try {
      out = inflateSync(data, { out: new Uint8Array(entry.originalSize + 1) });
    } catch {
      return undefined;
    }
  } else return new Uint8Array(0); // SheetJS cannot read it either
  return out.length === entry.originalSize ? out : undefined;
}

/**
 * Throws, before SheetJS reads the .xlsx or .xlsm `bytes`, when its shared formulas would
 * expand to more than MAX_SHARED_FORMULA_CHARS characters. Every zip entry is read, one at a
 * time and duplicates included, since SheetJS finds a sheet through the workbook's
 * relationships under any name. Also throws for an entry that unpacks to more than
 * MAX_WORKBOOK_PART_BYTES, or that does not hold the size its record declares (SheetJS
 * reads the whole entry, fflate cuts it at that size).
 */
export function checkSharedFormulas(bytes: Uint8Array): void {
  let total = 0;
  for (const entry of zipDirectory(bytes)) {
    if (entry.originalSize > MAX_WORKBOOK_PART_BYTES) {
      throw new Error(`Sheet Editor cannot open this workbook: one of its parts unpacks to more than ${MAX_WORKBOOK_PART_BYTES / 1024 / 1024} MB.`);
    }
    const data = entryData(bytes, entry);
    if (!data) throw new Error("This file is damaged: one of its parts does not hold the size its zip entry declares.");
    const buffer = Buffer.from(data.buffer, data.byteOffset, data.byteLength);
    // Most parts have no master: SheetJS needs t="shared" in its element.
    if (buffer.indexOf('t="shared"', 0, "latin1") === -1) continue;
    total += sharedFormulaChars(buffer.toString("latin1"));
    if (total > MAX_SHARED_FORMULA_CHARS) {
      throw new Error(
        `Sheet Editor cannot open this workbook: its shared formulas would expand to more than ${countText(MAX_SHARED_FORMULA_CHARS)} characters of formula text, and reading that takes too much memory.`,
      );
    }
  }
}
