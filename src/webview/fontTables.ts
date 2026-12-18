// Font table parsing for the font preview (SFNT and WOFF 1). Kept free of DOM
// code so that it can be tested in Node. Every read is bounds-checked: a
// damaged table yields fewer names or characters, never an exception.

export interface FontTables {
  tags: string[];
  get(tag: string): Promise<DataView | undefined>;
}

/** Highest Unicode code point; String.fromCodePoint throws above it. */
const MAX_CODE_POINT = 0x10ffff;
/** Cap on the characters collected from one cmap, so a bogus table cannot hang the page. */
const MAX_CODES = 0x110000;

function readTag(view: DataView, offset: number): string {
  return String.fromCharCode(
    view.getUint8(offset),
    view.getUint8(offset + 1),
    view.getUint8(offset + 2),
    view.getUint8(offset + 3),
  );
}

async function inflate(data: Uint8Array): Promise<Uint8Array> {
  const stream = new Blob([data as any]).stream().pipeThrough(new DecompressionStream("deflate"));
  return new Uint8Array(await new Response(stream).arrayBuffer());
}

/** Table directory of an SFNT font starting at `base` (non-zero inside a TTC). */
export function parseSfnt(bytes: Uint8Array, base = 0): FontTables {
  const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
  const tables = new Map<string, DataView>();
  const numTables = base + 6 <= bytes.length ? view.getUint16(base + 4) : 0;
  for (let i = 0; i < numTables; i++) {
    const rec = base + 12 + i * 16;
    if (rec + 16 > bytes.length) break;
    const offset = view.getUint32(rec + 8);
    const length = view.getUint32(rec + 12);
    if (offset + length <= bytes.length) {
      tables.set(readTag(view, rec), new DataView(bytes.buffer, bytes.byteOffset + offset, length));
    }
  }
  return { tags: [...tables.keys()], get: async (tag) => tables.get(tag) };
}

/** Table directory of a WOFF 1 file; tables are inflated lazily. */
export function parseWoff(bytes: Uint8Array): FontTables {
  const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
  const numTables = bytes.length >= 14 ? view.getUint16(12) : 0;
  const entries = new Map<string, { offset: number; compLength: number; origLength: number }>();
  for (let i = 0; i < numTables; i++) {
    const rec = 44 + i * 20;
    if (rec + 20 > bytes.length) break;
    const entry = { offset: view.getUint32(rec + 4), compLength: view.getUint32(rec + 8), origLength: view.getUint32(rec + 12) };
    if (entry.offset + entry.compLength <= bytes.length) entries.set(readTag(view, rec), entry);
  }
  const cache = new Map<string, DataView>();
  return {
    tags: [...entries.keys()],
    get: async (tag) => {
      if (cache.has(tag)) return cache.get(tag);
      const entry = entries.get(tag);
      if (!entry) return undefined;
      let data = bytes.subarray(entry.offset, entry.offset + entry.compLength);
      if (entry.compLength < entry.origLength) data = await inflate(data);
      const table = new DataView(data.buffer, data.byteOffset, data.byteLength);
      cache.set(tag, table);
      return table;
    },
  };
}

/** Name table -> map of nameID to the best-scoring (platform/language) string. */
export function parseNameTable(table: DataView): Map<number, string> {
  if (table.byteLength < 6) return new Map();
  const count = table.getUint16(2);
  const stringBase = table.getUint16(4);
  const best = new Map<number, { score: number; value: string }>();
  for (let i = 0; i < count; i++) {
    const rec = 6 + i * 12;
    if (rec + 12 > table.byteLength) break;
    const platform = table.getUint16(rec);
    const encoding = table.getUint16(rec + 2);
    const language = table.getUint16(rec + 4);
    const nameId = table.getUint16(rec + 6);
    const length = table.getUint16(rec + 8);
    const start = stringBase + table.getUint16(rec + 10);
    if (start + length > table.byteLength) continue;

    let value = "";
    let score = 0;
    if (platform === 3 || platform === 0) {
      // UTF-16BE
      for (let j = 0; j + 1 < length; j += 2) value += String.fromCharCode(table.getUint16(start + j));
      score = platform === 3 && (language === 1033 || language === 0) ? 3 : 2;
      if (platform === 3 && encoding === 0) score -= 1;
    } else if (platform === 1 && encoding === 0) {
      // Mac Roman, treated as Latin-1
      for (let j = 0; j < length; j++) value += String.fromCharCode(table.getUint8(start + j));
      score = 1;
    }
    if (!value) continue;
    const current = best.get(nameId);
    if (!current || score > current.score) best.set(nameId, { score, value });
  }
  return new Map([...best].map(([id, v]) => [id, v.value]));
}

/** Code points mapped to a glyph by the best cmap subtable (format 4 or 12). */
export function parseCmap(table: DataView): number[] {
  const size = table.byteLength;
  if (size < 4) return [];
  const numTables = table.getUint16(2);
  let subtable = -1;
  let bestScore = -1;
  for (let i = 0; i < numTables; i++) {
    const rec = 4 + i * 8;
    if (rec + 8 > size) break;
    const platform = table.getUint16(rec);
    const encoding = table.getUint16(rec + 2);
    const offset = table.getUint32(rec + 4);
    if (offset + 2 > size) continue;
    const format = table.getUint16(offset);
    let score = -1;
    if (format === 12 && ((platform === 3 && encoding === 10) || platform === 0)) score = 3;
    else if (format === 4 && ((platform === 3 && encoding === 1) || platform === 0)) score = 2;
    else if (format === 4 && platform === 3 && encoding === 0) score = 1;
    if (score > bestScore) {
      bestScore = score;
      subtable = offset;
    }
  }
  if (subtable < 0) return [];

  const codes: number[] = [];
  const format = table.getUint16(subtable);
  if (format === 4) {
    if (subtable + 14 > size) return [];
    let segCountX2 = table.getUint16(subtable + 6) & ~1;
    // Four parallel arrays of segCount entries plus a 2-byte pad must fit in the table.
    const room = size - (subtable + 16);
    if (room < 4 * segCountX2) segCountX2 = Math.max(0, Math.floor(room / 8) * 2);
    const endCodes = subtable + 14;
    const startCodes = endCodes + segCountX2 + 2;
    const idDeltas = startCodes + segCountX2;
    const idRangeOffsets = idDeltas + segCountX2;
    for (let seg = 0; seg < segCountX2 && codes.length < MAX_CODES; seg += 2) {
      const end = table.getUint16(endCodes + seg);
      const start = table.getUint16(startCodes + seg);
      const delta = table.getInt16(idDeltas + seg);
      const rangeOffset = table.getUint16(idRangeOffsets + seg);
      for (let code = start; code <= end && code !== 65535; code++) {
        let glyph: number;
        if (rangeOffset === 0) {
          glyph = (code + delta) & 65535;
        } else {
          const at = idRangeOffsets + seg + rangeOffset + (code - start) * 2;
          glyph = at + 2 <= size ? table.getUint16(at) : 0;
          if (glyph) glyph = (glyph + delta) & 65535;
        }
        if (glyph) codes.push(code);
      }
    }
  } else if (format === 12) {
    if (subtable + 16 > size) return [];
    const groups = Math.min(table.getUint32(subtable + 12), Math.floor((size - subtable - 16) / 12));
    for (let g = 0; g < groups && codes.length < MAX_CODES; g++) {
      const rec = subtable + 16 + g * 12;
      const start = table.getUint32(rec);
      // Cap each group so a bogus range cannot hang the page, and stay within Unicode.
      const end = Math.min(table.getUint32(rec + 4), start + 131072, MAX_CODE_POINT);
      for (let code = start; code <= end && codes.length < MAX_CODES; code++) codes.push(code);
    }
  }
  return codes;
}
