// Font specimen preview: sample text at several sizes, character coverage and
// the name/OS2/maxp info table. Font tables are parsed here (SFNT and WOFF 1);
// WOFF2 is rendered by the browser but not parsed (no character list).

import { app, el, formatBytes, getState, onLoad, saveState, toolbar } from "./common";
import { parseCmap, parseNameTable, parseSfnt, parseWoff, type FontTables } from "./fontTables";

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

const formatSize = (n: number) => (Number.isFinite(n) ? formatBytes(n) : "");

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

let currentFace: FontFace | undefined;
let loads = 0;

onLoad(async (msg) => {
  const load = ++loads;
  const bytes = msg.bytes;
  const magic = String.fromCharCode(bytes[0], bytes[1], bytes[2], bytes[3]);

  // Register the font from raw bytes; the page never loads a URL for it.
  const family = `preview-${Date.now()}`;
  const face = new FontFace(family, bytes.slice().buffer);
  try {
    await face.load();
  } catch (err) {
    if (load === loads) throw err;
  }
  // A newer version of the file arrived while this one was loading.
  if (load !== loads) return;
  (document.fonts as any).add(face);
  // The previous version of the file (reloaded after a change on disk) is dropped,
  // along with its copy of the font bytes.
  if (currentFace) (document.fonts as any).delete(currentFace);
  currentFace = face;

  let tables: FontTables | undefined;
  let format = msg.ext.toUpperCase();
  if (magic === "wOFF") {
    tables = parseWoff(bytes);
  } else if (magic === "wOF2") {
    format = "WOFF2";
  } else if (magic === "ttcf") {
    const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
    tables = parseSfnt(bytes, bytes.length >= 16 ? view.getUint32(12) : bytes.length); // first font in the collection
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
