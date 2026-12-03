// Shared viewer for the raster preview webviews (HEIC, ICNS, TIFF, PSD):
// toolbar with zoom / fit / background, a canvas stage, and a side panel with
// details and a list of pages (frames, sizes, layers).
import { el, app, getState, saveState, toolbar, button } from "./common";

export interface ImagePage {
  label: string;
  width: number;
  height: number;
  /** Produces the canvas for this page; called lazily, result is cached. */
  draw: () => HTMLCanvasElement | Promise<HTMLCanvasElement>;
}

type Zoom = number | "fit";

const BACKGROUNDS = ["checker", "bg-dark", "bg-light"];
const FIT_MARGIN = 32; // stage padding (16px) on both sides

/** Copy of the bytes as a standalone ArrayBuffer (decoders want one). */
export function sliceBuffer(bytes: Uint8Array): ArrayBuffer {
  return bytes.buffer.slice(bytes.byteOffset, bytes.byteOffset + bytes.byteLength) as ArrayBuffer;
}

/** Paint straight RGBA pixels onto a new canvas. */
export function rgbaToCanvas(width: number, height: number, rgba: ArrayLike<number>): HTMLCanvasElement {
  const canvas = document.createElement("canvas");
  canvas.width = width;
  canvas.height = height;
  const ctx = canvas.getContext("2d")!;
  const image = ctx.createImageData(width, height);
  image.data.set((rgba as Uint8Array).subarray(0, width * height * 4));
  ctx.putImageData(image, 0, 0);
  return canvas;
}

/**
 * Render the viewer into #app.
 * @param details extra [label, value] rows for the "Details" table
 * @param extra   extra element appended to the side panel after the table
 */
export async function showImageViewer(
  name: string,
  pages: ImagePage[],
  details: [string, string][] = [],
  extra?: HTMLElement,
): Promise<void> {
  const saved = getState();
  let current: number = Math.min(saved.page ?? 0, pages.length - 1);
  let zoom: Zoom = saved.zoom ?? "fit";
  let bg: string = saved.bg && BACKGROUNDS.includes(saved.bg) ? saved.bg : "checker";
  const drawn = new Map<number, HTMLCanvasElement>();

  const { bar, left, right } = toolbar(name);
  const prev = button("◀", "Previous page", () => show(current - 1));
  const next = button("▶", "Next page", () => show(current + 1));
  const pageLabel = el("span", { class: "tb-label" });
  if (pages.length > 1) left.append(prev, pageLabel, next);

  const zoomLabel = el("span", { class: "tb-label" });
  right.append(
    button("−", "Zoom out", () => setZoom(effectiveZoom() / 1.25)),
    zoomLabel,
    button("+", "Zoom in", () => setZoom(effectiveZoom() * 1.25)),
    button("1:1", "Actual size", () => setZoom(1)),
    button("Fit", "Fit to window", () => setZoom("fit")),
    button("▨", "Change background", () => {
      bg = BACKGROUNDS[(BACKGROUNDS.indexOf(bg) + 1) % BACKGROUNDS.length];
      stage.className = `stage ${bg}`;
      persist();
    }),
  );

  const stage = el("div", { class: `stage ${bg}` });
  const viewport = el("div", { class: "content viewport" }, stage);
  const info = el("table", { class: "info" });
  const side = el("div", { class: "side" }, el("h3", null, "Details"), info);
  if (extra) side.append(extra);

  let thumbs: HTMLElement | undefined;
  if (pages.length > 1) {
    thumbs = el("div", { class: "thumbs" });
    side.append(el("h3", { style: { marginTop: "14px" } }, "Pages"), thumbs);
    pages.forEach((page, i) => {
      thumbs!.append(
        el(
          "div",
          { class: "thumb", "data-i": i, onclick: () => show(i), title: page.label },
          el("span", null, `${i + 1}. ${page.label}`),
          el("span", { class: "muted" }, `${page.width}×${page.height}`),
        ),
      );
    });
  }
  app().replaceChildren(bar, el("div", { class: "row" }, viewport, side));

  function persist(): void {
    saveState({ page: current, zoom, bg });
  }

  /** Numeric scale; "fit" is resolved against the viewport (tiny images may upscale up to 8x). */
  function effectiveZoom(): number {
    if (zoom !== "fit") return zoom;
    const page = pages[current];
    const availW = viewport.clientWidth - FIT_MARGIN;
    const availH = viewport.clientHeight - FIT_MARGIN;
    const maxUpscale = page.width <= 256 && page.height <= 256 ? 8 : 1;
    return Math.min(maxUpscale, availW / page.width, availH / page.height) || 1;
  }

  function setZoom(value: Zoom): void {
    zoom = value === "fit" ? "fit" : Math.max(0.02, Math.min(32, value));
    applyZoom();
    persist();
  }

  function applyZoom(): void {
    const page = pages[current];
    const canvas = drawn.get(current);
    const scale = effectiveZoom();
    zoomLabel.textContent = `${Math.round(scale * 100)}%`;
    if (canvas) {
      canvas.style.width = `${Math.round(page.width * scale)}px`;
      canvas.style.height = `${Math.round(page.height * scale)}px`;
      canvas.style.imageRendering = scale >= 2 ? "pixelated" : "auto";
    }
  }

  function renderInfo(): void {
    const page = pages[current];
    info.replaceChildren();
    const rows: [string, string][] = [["Dimensions", `${page.width} × ${page.height}`], ...details];
    if (pages.length > 1) rows.unshift(["Page", `${current + 1} of ${pages.length}: ${page.label}`]);
    for (const [key, value] of rows) {
      info.append(el("tr", null, el("th", null, key), el("td", null, value)));
    }
  }

  async function show(index: number): Promise<void> {
    if (index < 0 || index >= pages.length) return;
    current = index;
    pageLabel.textContent = `${current + 1}/${pages.length}`;
    prev.disabled = current === 0;
    next.disabled = current === pages.length - 1;
    thumbs
      ?.querySelectorAll<HTMLElement>(".thumb")
      .forEach((t) => t.classList.toggle("on", Number(t.dataset.i) === current));
    renderInfo();
    let canvas = drawn.get(current);
    if (!canvas) {
      stage.replaceChildren(el("div", { class: "loading" }, "Decoding…"));
      canvas = await pages[current].draw();
      drawn.set(current, canvas);
    }
    // Ignore the result if the user moved on while decoding.
    if (current === index) {
      stage.replaceChildren(canvas);
      applyZoom();
      persist();
    }
  }

  new ResizeObserver(() => {
    if (zoom === "fit") applyZoom();
  }).observe(viewport);

  viewport.addEventListener(
    "wheel",
    (ev) => {
      if (!ev.ctrlKey && !ev.metaKey) return;
      ev.preventDefault();
      setZoom(effectiveZoom() * (ev.deltaY < 0 ? 1.1 : 1 / 1.1));
    },
    { passive: false },
  );

  document.addEventListener("keydown", (ev) => {
    if (ev.key === "ArrowRight" || ev.key === "PageDown") show(current + 1);
    else if (ev.key === "ArrowLeft" || ev.key === "PageUp") show(current - 1);
    else if (ev.key === "+" || ev.key === "=") setZoom(effectiveZoom() * 1.25);
    else if (ev.key === "-") setZoom(effectiveZoom() / 1.25);
    else if (ev.key === "0") setZoom("fit");
  });

  await show(current);
}
