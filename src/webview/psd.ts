import { readPsd, type Layer } from "ag-psd";
import { el, onLoad } from "./common";
import { showImageViewer, sliceBuffer, type ImagePage } from "./imageview";

// Indexed by the PSD colorMode number.
const COLOR_MODES = ["Bitmap", "Grayscale", "Indexed", "RGB", "CMYK", "", "", "Multichannel", "Duotone", "Lab"];

interface FlatLayer {
  layer: Layer;
  depth: number;
  path: string;
}

/** Depth-first walk, topmost layer first, with a "Group / Layer" path for each. */
function flattenLayers(layers: Layer[] | undefined, depth = 0, parentPath = ""): FlatLayer[] {
  const out: FlatLayer[] = [];
  if (!layers) return out;
  for (let i = layers.length - 1; i >= 0; i--) {
    const layer = layers[i];
    const name = layer.name || "(unnamed)";
    const path = parentPath ? `${parentPath} / ${name}` : name;
    out.push({ layer, depth, path });
    if (layer.children) out.push(...flattenLayers(layer.children, depth + 1, path));
  }
  return out;
}

function layerKind(layer: Layer): string {
  if (layer.children) return "group";
  if (layer.text) return "text";
  if (layer.adjustment) return "adjustment";
  return "";
}

function layerRow({ layer, depth, path }: FlatLayer): HTMLElement {
  const kind = layerKind(layer);
  return el(
    "div",
    {
      class: "layer" + (layer.hidden ? " hidden" : ""),
      style: { paddingLeft: `${4 + depth * 12}px` },
      title: path,
    },
    el("span", { class: "eye" }, layer.hidden ? "○" : "●"),
    el("span", { class: "lname" }, layer.name || "(unnamed)"),
    kind ? el("span", { class: "muted" }, kind) : null,
  );
}

// Layer-list styling is injected here rather than living in the shared CSS.
const LAYER_CSS = `.layer{display:flex;gap:6px;align-items:center;font-size:12px;padding:2px 4px;white-space:nowrap}
.layer.hidden{opacity:.5}.lname{overflow:hidden;text-overflow:ellipsis;flex:1}.eye{font-size:9px;opacity:.7}`;

onLoad(async (msg) => {
  const psd = readPsd(sliceBuffer(msg.bytes), {
    skipThumbnail: true,
    useImageData: false, // we want canvases
    throwForMissingFeatures: false,
    logMissingFeatures: false,
  });

  const pages: ImagePage[] = [];
  if (psd.canvas) {
    const canvas = psd.canvas as HTMLCanvasElement;
    pages.push({ label: "Composite", width: psd.width, height: psd.height, draw: () => canvas });
  }
  const layers = flattenLayers(psd.children);
  for (const { layer, path } of layers) {
    const canvas = layer.canvas as HTMLCanvasElement | undefined;
    if (!canvas || !canvas.width || !canvas.height) continue;
    pages.push({ label: path, width: canvas.width, height: canvas.height, draw: () => canvas });
  }
  if (pages.length === 0) {
    throw new Error(
      "This PSD has no composite image and no layer pixels. Re-save it in Photoshop with 'Maximize Compatibility' turned on.",
    );
  }

  const list = el("div", { class: "layers" });
  for (const flat of layers) list.append(layerRow(flat));
  const panel = el("div", null, el("h3", { style: { marginTop: "14px" } }, `Layers (${layers.length})`), list);
  // Added once: the file is loaded again whenever it changes on disk.
  if (!document.getElementById("psd-layer-css")) {
    document.head.append(el("style", { id: "psd-layer-css" }, LAYER_CSS));
  }

  await showImageViewer(
    msg.name,
    pages,
    [
      ["Format", "Photoshop (PSD)"],
      ["Color mode", COLOR_MODES[psd.colorMode ?? 3] || "unknown"],
      ["Bit depth", String(psd.bitsPerChannel ?? 8)],
      ["Layers", String(layers.length)],
    ],
    panel,
  );
});
