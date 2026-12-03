// Font specimen preview: sample text at several sizes, character coverage and
// the name/OS2/maxp info table. Font tables are parsed here (SFNT and WOFF 1);
// WOFF2 is rendered by the browser but not parsed (no character list).

import { app, el, formatBytes, getState, onLoad, saveState, toolbar } from "./common";

const NAME_LABELS: Record<number, string> = {
  1: "Family",
  2: "Style",
  3: "Unique ID",
  4: "Full name",
  5: "Version",
  6: "PostScript name",
  7: "Trademark",
  8: "Manufacturer",
  9: "Designer",
  10: "Description",
  11: "Vendor URL",
  12: "Designer URL",
  13: "License",
  14: "License URL",
  16: "Typographic family",
  17: "Typographic style",
};

const WEIGHT_LABELS: Record<number, string> = {
  100: "Thin",
  200: "Extra Light",
  300: "Light",
  400: "Regular",
  500: "Medium",
  600: "Semi Bold",
  700: "Bold",
  800: "Extra Bold",
  900: "Black",
};

const DEFAULT_SAMPLE = "The quick brown fox jumps over the lazy dog";
const SPECIMEN_SIZES = [12, 16, 24, 36, 48, 72];
const MAX_GLYPHS_SHOWN = 6000;
/** Name IDs shown in the info table, in display order. */
const NAME_IDS = [16, 1, 17, 2, 4, 6, 5, 8, 9, 0, 13, 14];
/** Tables worth listing as "features". */
const FEATURE_TABLES = ["GSUB", "GPOS", "fvar", "COLR", "SVG ", "CBDT", "sbix"];

type View = "specimen" | "glyphs";

interface FontTables {
  tags: string[];
  get(tag: string): Promise<DataView | undefined>;
}

const formatSize = (n: number) => (Number.isFinite(n) ? formatBytes(n) : "");

// ---------------------------------------------------------------- parsing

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
function parseSfnt(bytes: Uint8Array, base = 0): FontTables {
  const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
  const numTables = view.getUint16(base + 4);
  const tables = new Map<string, DataView>();
  for (let i = 0; i < numTables; i++) {
    const rec = base + 12 + i * 16;
    const offset = view.getUint32(rec + 8);
    const length = view.getUint32(rec + 12);
    if (offset + length <= bytes.length) {
      tables.set(readTag(view, rec), new DataView(bytes.buffer, bytes.byteOffset + offset, length));
    }
  }
  return { tags: [...tables.keys()], get: async (tag) => tables.get(tag) };
}

/** Table directory of a WOFF 1 file; tables are inflated lazily. */
function parseWoff(bytes: Uint8Array): FontTables {
  const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
  const numTables = view.getUint16(12);
  const entries = new Map<string, { offset: number; compLength: number; origLength: number }>();
  for (let i = 0; i < numTables; i++) {
    const rec = 44 + i * 20;
    entries.set(readTag(view, rec), {
      offset: view.getUint32(rec + 4),
      compLength: view.getUint32(rec + 8),
      origLength: view.getUint32(rec + 12),
    });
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
function parseNameTable(table: DataView): Map<number, string> {
  const count = table.getUint16(2);
  const stringBase = table.getUint16(4);
  const best = new Map<number, { score: number; value: string }>();
  for (let i = 0; i < count; i++) {
    const rec = 6 + i * 12;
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
function parseCmap(table: DataView): number[] {
  const numTables = table.getUint16(2);
  let subtable = -1;
  let bestScore = -1;
  for (let i = 0; i < numTables; i++) {
    const rec = 4 + i * 8;
    const platform = table.getUint16(rec);
    const encoding = table.getUint16(rec + 2);
    const offset = table.getUint32(rec + 4);
    if (offset >= table.byteLength) continue;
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
    const segCountX2 = table.getUint16(subtable + 6);
    const endCodes = subtable + 14;
    const startCodes = endCodes + segCountX2 + 2;
    const idDeltas = startCodes + segCountX2;
    const idRangeOffsets = idDeltas + segCountX2;
    for (let seg = 0; seg < segCountX2; seg += 2) {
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
          glyph = at + 1 < table.byteLength ? table.getUint16(at) : 0;
          if (glyph) glyph = (glyph + delta) & 65535;
        }
        if (glyph) codes.push(code);
      }
    }
  } else if (format === 12) {
    const groups = table.getUint32(subtable + 12);
    for (let g = 0; g < groups; g++) {
      const rec = subtable + 16 + g * 12;
      const start = table.getUint32(rec);
      // Cap each group so a bogus range cannot hang the page.
      const end = Math.min(table.getUint32(rec + 4), start + 131072);
      for (let code = start; code <= end; code++) codes.push(code);
    }
  }
  return codes;
}

// ---------------------------------------------------------------- info table

interface FontInfo {
  rows: [string, string][];
  codePoints: number[];
}

async function collectInfo(bytes: Uint8Array, tables: FontTables | undefined, format: string): Promise<FontInfo> {
  const rows: [string, string][] = [
    ["Format", format],
    ["Size", formatSize(bytes.length)],
  ];
  let codePoints: number[] = [];
  if (!tables) return { rows, codePoints };

  const nameTable = await tables.get("name");
  if (nameTable) {
    const names = parseNameTable(nameTable);
    for (const id of NAME_IDS) {
      const value = names.get(id);
      if (!value) continue;
      if (id === 16 && value === names.get(1)) continue; // same as Family
      rows.push([NAME_LABELS[id] || (id === 0 ? "Copyright" : `Name ${id}`), value]);
    }
  }
  const os2 = await tables.get("OS/2");
  if (os2 && os2.byteLength >= 6) {
    const weight = os2.getUint16(4);
    rows.push(["Weight", `${weight}${WEIGHT_LABELS[weight] ? ` (${WEIGHT_LABELS[weight]})` : ""}`]);
  }
  const maxp = await tables.get("maxp");
  if (maxp && maxp.byteLength >= 6) rows.push(["Glyphs", String(maxp.getUint16(4))]);
  const cmap = await tables.get("cmap");
  if (cmap) codePoints = parseCmap(cmap);
  if (codePoints.length) rows.push(["Characters", String(codePoints.length)]);
  const features = tables.tags.filter((t) => FEATURE_TABLES.includes(t));
  if (features.length) rows.push(["Tables", features.map((t) => t.trim()).join(", ")]);
  return { rows, codePoints };
}

// ---------------------------------------------------------------- views

function specimenView(sample: string): HTMLElement[] {
  const nodes: HTMLElement[] = [
    el(
      "div",
      { class: "alphabet" },
      "ABCDEFGHIJKLMNOPQRSTUVWXYZ",
      el("br"),
      "abcdefghijklmnopqrstuvwxyz",
      el("br"),
      "0123456789 !@#$%&*()[]{}<>?/\\|+-=_.,;:'\"`~",
    ),
  ];
  for (const size of SPECIMEN_SIZES) {
    nodes.push(
      el(
        "div",
        { class: "line" },
        el("span", { class: "size muted" }, String(size)),
        el("span", { style: { fontSize: `${size}px` } }, sample),
      ),
    );
  }
  return nodes;
}

function glyphsView(codePoints: number[]): (HTMLElement | null)[] {
  if (!codePoints.length) {
    return [
      el(
        "div",
        { class: "muted", style: { padding: "12px", fontFamily: "var(--vscode-font-family)" } },
        "Character coverage is not available for WOFF2 files.",
      ),
    ];
  }
  const grid = el("div", { class: "glyphs" });
  // Skip space/control characters.
  const shown = codePoints.filter((c) => c > 32 && !(c >= 127 && c <= 159)).slice(0, MAX_GLYPHS_SHOWN);
  for (const code of shown) {
    const hex = code.toString(16).toUpperCase().padStart(4, "0");
    grid.append(
      el(
        "div",
        { class: "glyph", title: `U+${hex}` },
        el("span", { class: "g" }, String.fromCodePoint(code)),
        el("span", { class: "cp" }, hex),
      ),
    );
  }
  const note =
    codePoints.length > MAX_GLYPHS_SHOWN
      ? el(
          "div",
          { class: "muted", style: { padding: "8px 12px", fontFamily: "var(--vscode-font-family)" } },
          `Showing the first ${MAX_GLYPHS_SHOWN} of ${codePoints.length} characters.`,
        )
      : null;
  return [grid, note];
}

function infoTable(rows: [string, string][]): HTMLElement {
  const table = el("table", { class: "info" });
  for (const [label, value] of rows) {
    const shown = value.length > 220 ? value.slice(0, 220).trimEnd() + "…" : value;
    table.append(
      el("tr", null, el("th", null, label), el("td", { title: shown === value ? null : value }, shown)),
    );
  }
  return table;
}

// ---------------------------------------------------------------- entry

onLoad(async (msg) => {
  const bytes = msg.bytes;
  const magic = String.fromCharCode(bytes[0], bytes[1], bytes[2], bytes[3]);

  // Register the font from raw bytes; the page never loads a URL for it.
  const family = `preview-${Date.now()}`;
  const face = new FontFace(family, bytes.slice().buffer);
  await face.load();
  (document.fonts as any).add(face);

  let tables: FontTables | undefined;
  let format = msg.ext.toUpperCase();
  if (magic === "wOFF") {
    tables = parseWoff(bytes);
  } else if (magic === "wOF2") {
    format = "WOFF2";
  } else if (magic === "ttcf") {
    const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
    tables = parseSfnt(bytes, view.getUint32(12)); // first font in the collection
    format = "TrueType Collection (first font shown)";
  } else {
    tables = parseSfnt(bytes);
    format = magic === "OTTO" ? "OpenType (CFF)" : "TrueType";
  }

  const { rows, codePoints } = await collectInfo(bytes, tables, format);

  const state = getState();
  let view: View = state.view ?? "specimen";
  const { bar, left, right } = toolbar(msg.name);
  const sampleInput = el("input", {
    class: "tb-input",
    value: state.sample ?? DEFAULT_SAMPLE,
    style: { width: "260px" },
    title: "Sample text",
  });
  const specimenBtn = el("button", { class: "tb-btn", onclick: () => setView("specimen") }, "Specimen");
  const glyphsBtn = el("button", { class: "tb-btn", onclick: () => setView("glyphs") }, "Characters");
  left.append(specimenBtn, glyphsBtn);
  right.append(sampleInput);

  const body = el("div", { class: "content font-body" });
  const side = el("div", { class: "side" }, el("h3", null, "Font"), infoTable(rows));
  app().replaceChildren(bar, el("div", { class: "row" }, body, side));

  function setView(next: View): void {
    view = next;
    specimenBtn.classList.toggle("on", next === "specimen");
    glyphsBtn.classList.toggle("on", next === "glyphs");
    sampleInput.style.display = next === "specimen" ? "" : "none";
    const nodes = next === "specimen" ? specimenView(sampleInput.value || DEFAULT_SAMPLE) : glyphsView(codePoints);
    body.replaceChildren(...nodes.filter((n): n is HTMLElement => !!n));
    body.style.fontFamily = `"${family}", var(--vscode-font-family)`;
    saveState({ view: next });
  }

  sampleInput.addEventListener("input", () => {
    saveState({ sample: sampleInput.value });
    if (view === "specimen") setView("specimen");
  });
  setView(view);
});
