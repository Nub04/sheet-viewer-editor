// PowerPoint preview. Slides are PNGs rendered by the user's installed PowerPoint
// and streamed in one at a time; without PowerPoint the webview shows the slide
// text instead. The DOM and listeners are built once at module load, and every
// later message only updates them, so a reload from disk never adds a second
// toolbar or key handler.
//
// Memory: the strip shows 320 px thumbnails. Full-size slides never go through an <img>:
// Chromium keeps every decoded image by URL (about 8 MB per 1920 px slide, never released
// while the page lives), so paging through 60 slides grew the renderer by 500 MB. Instead
// the current slide and its two neighbours are fetched and decoded into ImageBitmaps that
// are closed as soon as they are not needed, and the current one is drawn on a canvas.
// Animated GIFs play over the slide from blob URLs that are revoked as soon as the slide changes.
import { app, button, el, getState, onLoad, saveState, toBytes, toolbar, vscode } from "./common";

interface SlideInfo {
  src: string;
  /** 320 px copy for the thumbnail strip. */
  thumb: string;
  hidden: boolean;
  notes: string;
}

/** One item of a slideMedia message (see src/preview/slideMedia.ts). */
interface MediaItem {
  kind: "gif" | "video" | "audio";
  x: number;
  y: number;
  w: number;
  h: number;
  rot: number;
  flipH: boolean;
  flipV: boolean;
  /** Whatever shape postMessage delivered the GIF bytes in; read through toBytes. */
  gif?: unknown;
  badge?: "video" | "audio" | "gif-too-big" | "gif-static";
}

interface OutlineSlide {
  index: number;
  title: string;
  paragraphs: string[];
  notes: string;
}

const saved = getState();
const S = {
  mode: "idle" as "idle" | "slides" | "outline",
  name: "",
  count: 0,
  width: 1920,
  height: 1080,
  index: Math.max(1, Number(saved.index) || 1),
  notesOn: saved.notes === true,
  actual: saved.zoom === "actual",
  slides: [] as (SlideInfo | undefined)[],
  arrived: 0,
  /** Kinds of moving media per slide, from the host's scan. */
  media: [] as string[][],
};

// ---- toolbar -------------------------------------------------------------

const tb = toolbar("PowerPoint");
const titleEl = tb.bar.querySelector<HTMLElement>(".tb-title")!;
const counter = el("span", { class: "tb-label" });
const prevBtn = button("Prev", "Previous slide (Left, PageUp)", () => go(S.index - 1, true));
const nextBtn = button("Next", "Next slide (Right, PageDown)", () => go(S.index + 1, true));
const zoomBtn = button("100%", "Show at actual size", () => {
  S.actual = !S.actual;
  saveState({ zoom: S.actual ? "actual" : "fit" });
  refresh();
});
const notesBtn = button("Notes", "Show or hide speaker notes", () => {
  S.notesOn = !S.notesOn;
  saveState({ notes: S.notesOn });
  refresh();
});
const editBtn = button("Edit in PowerPoint", "Open the original file in PowerPoint", () =>
  vscode.postMessage({ type: "openInPowerPoint" }),
);
const rerenderBtn = button("Re-render", "Export the slides again, skipping the cache", () => {
  vscode.postMessage({ type: "rerender" });
});
tb.left.append(prevBtn, counter, nextBtn);
tb.right.append(zoomBtn, notesBtn, editBtn, rerenderBtn);

// ---- layout (built once) ---------------------------------------------------

const banner = el("div", { class: "pp-banner" });
banner.hidden = true;
// Non-fatal messages (e.g. "Edit in PowerPoint" failed). The slides stay on screen.
const notice = el("div", { class: "pp-notice", role: "status" });
notice.hidden = true;
let noticeTimer: ReturnType<typeof setTimeout> | undefined;
function showNotice(text: string): void {
  notice.textContent = text;
  notice.hidden = false;
  clearTimeout(noticeTimer);
  noticeTimer = setTimeout(() => (notice.hidden = true), 6000);
}

const thumbs = el("div", { class: "pp-thumbs" });
const side = el("aside", { class: "pp-side" }, thumbs);
/** Make `nodes` the children of `parent`, one by one: a deck can have more slides than a call takes arguments. */
function replaceAll(parent: HTMLElement, nodes: Node[]): void {
  parent.replaceChildren();
  for (const n of nodes) parent.appendChild(n);
}
let thumbEls: HTMLElement[] = [];

const canvas = el("canvas", { class: "pp-slide", role: "img", "aria-label": "" });
canvas.hidden = true;
const progress = el("progress", { class: "pp-progress", max: 1, value: 0 });
const placeholderText = el("div", { class: "pp-placeholder-text" });
const placeholder = el("div", { class: "pp-placeholder" }, placeholderText, progress);
// Moving media sit in a layer laid exactly over the rendered slide image.
const mediaLayer = el("div", { class: "pp-media" });
mediaLayer.hidden = true;
const slideWrap = el("div", { class: "pp-slide-wrap" }, canvas, placeholder, mediaLayer);
const outlineView = el("div", { class: "pp-outline" });
outlineView.hidden = true;
const stage = el("div", { class: "pp-stage" }, slideWrap, outlineView);
const notesText = el("div", { class: "pp-notes-text" });
const notesPane = el("div", { class: "pp-notes" }, el("h3", null, "Speaker notes"), notesText);
notesPane.hidden = true;
const main = el("div", { class: "pp-main" }, stage, notesPane);
const body = el("div", { class: "pp-body" }, side, main);
const root = el("div", { class: "pp-root" }, tb.bar, banner, notice, body);
let cardEls: HTMLElement[] = [];


// ---- full-size slides: fetched, decoded off the DOM, drawn on the canvas ------------

/** One slide PNG on its way to (or held as) an ImageBitmap. */
interface Decode {
  index: number;
  src: string;
  done: Promise<ImageBitmap | undefined>;
  bmp?: ImageBitmap;
  dropped: boolean;
}

function decode(index: number, src: string): Decode {
  const d: Decode = { index, src, dropped: false, done: Promise.resolve(undefined) };
  d.done = fetch(src)
    .then((r) => {
      if (!r.ok) throw new Error(String(r.status));
      return r.blob();
    })
    .then((blob) => createImageBitmap(blob))
    .then(
      (bmp) => {
        if (d.dropped) {
          bmp.close();
          return undefined;
        }
        d.bmp = bmp;
        return bmp;
      },
      () => undefined,
    );
  return d;
}

/** Let a decode go: its bitmap is closed now, or as soon as it arrives. */
function drop(d: Decode | undefined): void {
  if (!d) return;
  d.dropped = true;
  d.bmp?.close();
  d.bmp = undefined;
}

/**
 * The decode of the slide on the canvas (or on its way there). Its bitmap is kept while the
 * slide is shown, so stepping to a neighbour hands it over as that neighbour's preload:
 * paging one way decodes one slide per turn.
 */
let current: Decode | undefined;
/** What the canvas shows now; "" when it is empty. */
let drawnSrc = "";
/** A slide whose PNG couldn't be loaded: its message stays until the slide changes. */
let failedSrc = "";

/** Free the canvas's pixels (outline, error page, a new deck). */
function clearCanvas(): void {
  drop(current);
  current = undefined;
  drawnSrc = "";
  failedSrc = "";
  canvas.width = 0;
  canvas.height = 0;
  canvas.hidden = true;
}

/** Let the current decode go: kept as a preload if it is a neighbour of the new slide, else closed. */
function releaseCurrent(next: number): void {
  const prev = current;
  current = undefined;
  if (!prev) return;
  const neighbour = Math.abs(prev.index - next) === 1 && S.slides[prev.index - 1]?.src === prev.src;
  if (neighbour && !preloads.has(prev.index)) preloads.set(prev.index, prev);
  else drop(prev);
}

function showSlide(index: number, src: string): void {
  if (current?.src === src) return;
  // Take the preload first: syncPreloads (after this) would close it as no longer a neighbour.
  let d = preloads.get(index);
  if (d && d.src === src) preloads.delete(index);
  else d = decode(index, src);
  releaseCurrent(index);
  current = d;
  const mine = d;
  void mine.done.then((bmp) => {
    // A newer slide took over: this one is a preload now, or already closed.
    if (current !== mine || S.mode !== "slides") return;
    if (!bmp) {
      current = undefined;
      failedSrc = src;
      drawnSrc = "";
      showFailed(index);
      return;
    }
    if (canvas.width !== bmp.width || canvas.height !== bmp.height) {
      canvas.width = bmp.width;
      canvas.height = bmp.height;
    }
    canvas.getContext("2d")?.drawImage(bmp, 0, 0);
    drawnSrc = src;
    canvas.hidden = false;
    placeholder.hidden = true;
    placeMediaLayer();
  });
}

function showFailed(index: number): void {
  canvas.hidden = true;
  placeholder.hidden = false;
  progress.hidden = true;
  placeholderText.textContent = `Couldn't load slide ${index}.`;
}

// ---- moving media ------------------------------------------------------------

/** Slide whose media the layer holds or is waiting for (0: none). */
let mediaIndex = 0;
let mediaTimer: ReturnType<typeof setTimeout> | undefined;
let blobUrls: string[] = [];
/** Wait while paging quickly: only a slide that stays on screen asks for its GIFs. */
const MEDIA_DELAY_MS = 120;

/** Drop the overlays: revoke every blob URL and remove the elements. */
function clearMedia(): void {
  clearTimeout(mediaTimer);
  mediaTimer = undefined;
  for (const url of blobUrls) URL.revokeObjectURL(url);
  blobUrls = [];
  mediaLayer.replaceChildren();
  mediaLayer.hidden = true;
  mediaIndex = 0;
}

/** Keep the layer on the slide's box: the canvas is centred and scaled by CSS. */
function placeMediaLayer(): void {
  // Only over the slide the overlays belong to: never over the previous slide while the next decodes.
  const slide = S.slides[S.index - 1];
  if (canvas.hidden || !mediaLayer.childElementCount || !canvas.offsetWidth || !slide || drawnSrc !== slide.src) {
    mediaLayer.hidden = true;
    return;
  }
  Object.assign(mediaLayer.style, {
    left: `${canvas.offsetLeft}px`,
    top: `${canvas.offsetTop}px`,
    width: `${canvas.offsetWidth}px`,
    height: `${canvas.offsetHeight}px`,
  });
  mediaLayer.hidden = false;
}
new ResizeObserver(placeMediaLayer).observe(canvas);
new ResizeObserver(placeMediaLayer).observe(slideWrap);

const pct = (v: number): string => `${(Number(v) * 100).toFixed(4)}%`;
const CHIP_TEXT: Record<string, string> = {
  video: "\u25B6 Video \u00B7 Open in PowerPoint to play",
  audio: "\u266A Audio \u00B7 Open in PowerPoint to play",
  "gif-too-big": "GIF \u00B7 Open in PowerPoint",
  "gif-static": "GIF \u00B7 Open in PowerPoint",
};

/** The current slide changed (or was rendered): drop the old overlays and ask for the new ones. */
function syncMedia(): void {
  const want = S.mode === "slides" && S.slides[S.index - 1] && S.media[S.index - 1]?.length ? S.index : 0;
  if (want === mediaIndex) return;
  clearMedia();
  mediaIndex = want;
  if (!want) return;
  mediaTimer = setTimeout(() => {
    mediaTimer = undefined;
    if (mediaIndex === want) vscode.postMessage({ type: "wantMedia", index: want });
  }, MEDIA_DELAY_MS);
}

function showSlideMedia(msg: any): void {
  // A reply for a slide that is no longer on screen is dropped.
  if (S.mode !== "slides" || Number(msg.index) !== S.index || mediaIndex !== S.index || !Array.isArray(msg.items)) return;
  // Replace, never append: a repeated request for the same slide must not stack overlays.
  for (const url of blobUrls) URL.revokeObjectURL(url);
  blobUrls = [];
  const nodes: HTMLElement[] = [];
  for (const it of msg.items as MediaItem[]) {
    // The same conversion the load messages use: a Uint8Array, an ArrayBuffer or a plain array-like object.
    const bytes = it.gif != null ? toBytes(it.gif) : undefined;
    if (bytes?.length) {
      const url = URL.createObjectURL(new Blob([bytes as unknown as BlobPart], { type: "image/gif" }));
      blobUrls.push(url);
      nodes.push(
        el("img", {
          class: "pp-gif",
          src: url,
          alt: "",
          draggable: "false",
          style: {
            left: pct(it.x),
            top: pct(it.y),
            width: pct(it.w),
            height: pct(it.h),
            transform: `rotate(${Number(it.rot) || 0}deg) scale(${it.flipH ? -1 : 1}, ${it.flipV ? -1 : 1})`,
          },
        }),
      );
    } else if (it.badge && CHIP_TEXT[it.badge]) {
      // Centred on the item: the centre doesn't move under rotation or flips.
      nodes.push(
        el(
          "button",
          {
            class: "pp-chip",
            title: "Open the original file in PowerPoint",
            style: { left: pct(it.x + it.w / 2), top: pct(it.y + it.h / 2) },
            onclick: () => vscode.postMessage({ type: "openInPowerPoint" }),
          },
          CHIP_TEXT[it.badge],
        ),
      );
    }
  }
  replaceAll(mediaLayer, nodes);
  placeMediaLayer();
}

/** Small marks on the thumbnails of slides with video or audio. */
function showThumbChips(): void {
  thumbEls.forEach((t, k) => {
    t.querySelector(".pp-thumb-chip")?.remove();
    const kinds = S.media[k] ?? [];
    const marks = (kinds.includes("video") ? "\u25B6" : "") + (kinds.includes("audio") ? "\u266A" : "");
    if (!marks) return;
    const label = [kinds.includes("video") && "video", kinds.includes("audio") && "audio"].filter(Boolean).join(" and ");
    t.append(el("span", { class: "pp-thumb-chip", title: `This slide has ${label}` }, marks));
  });
}

function onMedia(msg: any): void {
  if (S.mode !== "slides") return;
  S.media = Array.isArray(msg.slides) ? msg.slides.map((k: unknown) => (Array.isArray(k) ? k.map(String) : [])) : [];
  showThumbChips();
  refresh();
}

// ---- neighbour preloads ------------------------------------------------------

/**
 * The previous and next slide, decoded ahead so paging is instant. At most two bitmaps;
 * each is closed as soon as you move further away. Never an <img> or Image(): those would
 * leave every visited slide in Chromium's decoded-image cache.
 */
const preloads = new Map<number, Decode>();
function syncPreloads(): void {
  const want = new Map<number, string>();
  if (S.mode === "slides") {
    for (const i of [S.index - 1, S.index + 1]) {
      const s = S.slides[i - 1];
      if (s) want.set(i, s.src);
    }
  }
  for (const [i, d] of preloads) {
    if (want.get(i) !== d.src) {
      drop(d);
      preloads.delete(i);
    }
  }
  for (const [i, src] of want) {
    if (!preloads.has(i)) preloads.set(i, decode(i, src));
  }
}

function clearPreloads(): void {
  for (const d of preloads.values()) drop(d);
  preloads.clear();
}

/** Re-attach the layout after an error message (which replaces #app) or on first load. */
function mount(): void {
  if (app().firstElementChild !== root) app().replaceChildren(root);
}

// ---- navigation ------------------------------------------------------------

function go(n: number, follow = false): void {
  if (S.mode === "idle" || S.count === 0) return;
  S.index = Math.min(S.count, Math.max(1, n));
  saveState({ index: S.index });
  refresh(follow);
}

// A mouse click leaves focus on the button, and then Space would press that button again
// instead of turning the page. Keyboard activation (Tab, then Space) keeps focus, as usual.
window.addEventListener("click", (ev) => {
  if (ev.detail > 0 && ev.target instanceof HTMLButtonElement) {
    const btn = ev.target;
    setTimeout(() => btn.blur(), 0);
  }
}, true);

window.addEventListener("keydown", (ev) => {
  if (S.mode === "idle" || ev.altKey || ev.ctrlKey || ev.metaKey) return;
  // A focused button or thumbnail keeps its own Space/Enter behaviour.
  const target = ev.target;
  if (
    target instanceof HTMLElement &&
    (target instanceof HTMLButtonElement || target.classList.contains("pp-thumb")) &&
    (ev.key === " " || ev.key === "Enter")
  ) {
    return;
  }
  // At actual size the slide can be taller than the window: Up and Down scroll it.
  const scrolls = S.actual && S.mode === "slides";
  let next: number;
  switch (ev.key) {
    case "ArrowDown":
    case "ArrowUp":
      if (scrolls) {
        ev.preventDefault();
        stage.scrollBy({ top: ev.key === "ArrowDown" ? 48 : -48 });
        return;
      }
      next = ev.key === "ArrowDown" ? S.index + 1 : S.index - 1;
      break;
    case "ArrowRight":
    case "PageDown":
      next = S.index + 1;
      break;
    case "ArrowLeft":
    case "PageUp":
      next = S.index - 1;
      break;
    case " ":
      next = ev.shiftKey ? S.index - 1 : S.index + 1;
      break;
    case "Home":
      next = 1;
      break;
    case "End":
      next = S.count;
      break;
    default:
      return;
  }
  ev.preventDefault();
  go(next, true);
});

// ---- rendering -------------------------------------------------------------

function refresh(follow = false): void {
  if (S.mode === "idle") return;
  const outline = S.mode === "outline";
  counter.textContent = S.count ? `${S.index} / ${S.count}` : "";
  prevBtn.disabled = S.index <= 1;
  nextBtn.disabled = S.index >= S.count;
  zoomBtn.textContent = S.actual ? "Fit" : "100%";
  zoomBtn.title = S.actual ? "Fit the slide to the window" : "Show at actual size";
  zoomBtn.disabled = outline;
  notesBtn.disabled = outline;
  notesBtn.classList.toggle("on", S.notesOn && !outline);
  stage.classList.toggle("actual", S.actual && !outline);
  slideWrap.hidden = outline;
  outlineView.hidden = !outline;
  side.hidden = outline;
  notesPane.hidden = outline || !S.notesOn;
  syncMedia();
  if (outline) {
    syncPreloads();
    cardEls.forEach((c, k) => c.classList.toggle("active", k + 1 === S.index));
    if (follow) cardEls[S.index - 1]?.scrollIntoView({ block: "nearest" });
    return;
  }

  thumbEls.forEach((t, k) => t.classList.toggle("active", k + 1 === S.index));
  if (follow) thumbEls[S.index - 1]?.scrollIntoView({ block: "nearest" });

  if (S.count === 0) {
    syncPreloads();
    clearCanvas();
    placeholder.hidden = false;
    placeholderText.textContent = EMPTY_DECK;
    progress.hidden = true;
    notesText.textContent = "";
    return;
  }
  progress.hidden = false;
  const slide = S.slides[S.index - 1];
  if (slide && slide.src === failedSrc) {
    showFailed(S.index);
    notesText.textContent = slide.notes || "No speaker notes for this slide.";
  } else if (slide) {
    showSlide(S.index, slide.src);
    canvas.setAttribute("aria-label", `Slide ${S.index} of ${S.count}${slide.hidden ? " (hidden)" : ""}`);
    canvas.style.width = S.actual ? `${S.width / (window.devicePixelRatio || 1)}px` : "";
    // Until the first slide is decoded there is nothing to show yet; after that, the previous
    // slide stays until the next one is drawn (a few milliseconds).
    canvas.hidden = !drawnSrc;
    placeholder.hidden = !!drawnSrc;
    if (!drawnSrc) {
      placeholderText.textContent = `Loading slide ${S.index}…`;
      progress.hidden = true;
    }
    notesText.textContent = slide.notes || "No speaker notes for this slide.";
  } else {
    releaseCurrent(S.index);
    canvas.hidden = true;
    placeholder.hidden = false;
    placeholderText.textContent = `Rendering slide ${S.index} of ${S.count}…`;
    progress.max = Math.max(1, S.count);
    progress.value = S.arrived;
    notesText.textContent = "Notes appear when this slide is rendered.";
  }
  // After showSlide, which has taken its own preload (if any) and handed the old slide over.
  syncPreloads();
}

const EMPTY_DECK = "This presentation has no slides.";

function buildThumbs(): void {
  thumbEls = Array.from({ length: S.count }, (_, k) => {
    const i = k + 1;
    // Fixed aspect-ratio boxes: nothing moves when a slide image arrives.
    const box = el(
      "div",
      { class: "pp-thumb-box", style: { aspectRatio: `${S.width} / ${S.height}` } },
      el("span", { class: "pp-thumb-num" }, String(i)),
    );
    return el(
      "div",
      {
        class: "pp-thumb",
        title: `Slide ${i}`,
        role: "button",
        tabindex: "0",
        "aria-label": `Slide ${i}`,
        onclick: () => go(i, false),
        onkeydown: (ev: KeyboardEvent) => {
          if (ev.key === "Enter" || ev.key === " ") {
            ev.preventDefault();
            go(i, false);
          }
        },
      },
      box,
      el("div", { class: "pp-thumb-label" }, String(i)),
    );
  });
  replaceAll(thumbs, thumbEls);
}

function startDeck(msg: any): void {
  S.mode = "slides";
  S.name = String(msg.name ?? "");
  S.count = Math.max(0, Number(msg.count) || 0);
  S.width = Number(msg.width) || 1920;
  S.height = Number(msg.height) || 1080;
  S.slides = new Array(S.count);
  S.arrived = 0;
  S.media = [];
  clearMedia();
  clearPreloads();
  clearCanvas();
  S.index = S.count ? Math.min(S.index, S.count) : 1;
  titleEl.textContent = S.name;
  titleEl.title = S.name;
  counter.title = "";
  banner.hidden = true;
  buildThumbs();
  mount();
  refresh();
}

function addSlide(msg: any): void {
  if (S.mode !== "slides") return;
  const i = Number(msg.index);
  if (!Number.isInteger(i) || i < 1 || i > S.count) return;
  const info: SlideInfo = {
    src: String(msg.src),
    thumb: typeof msg.thumb === "string" ? msg.thumb : "",
    hidden: msg.hidden === true,
    notes: String(msg.notes ?? ""),
  };
  if (!S.slides[i - 1]) S.arrived++;
  S.slides[i - 1] = info;
  const t = thumbEls[i - 1];
  if (t && info.thumb) {
    // Never the full-size PNG here: 60 of those decoded cost about 500 MB.
    t.querySelector(".pp-thumb-box")!.replaceChildren(
      el("img", { src: info.thumb, loading: "lazy", decoding: "async", alt: "", draggable: "false" }),
    );
  }
  if (t) {
    t.querySelector(".pp-thumb-label")!.textContent = info.hidden ? `${i} · hidden` : String(i);
    t.classList.toggle("hidden", info.hidden);
  }
  refresh();
}

function onDone(msg: any): void {
  if (S.mode !== "slides") return;
  counter.title = msg.fromCache
    ? "Loaded from cache"
    : `Rendered by PowerPoint in ${(Number(msg.ms) / 1000).toFixed(1)} s`;
}

function showOutline(msg: any): void {
  const slides: OutlineSlide[] = Array.isArray(msg.slides) ? msg.slides : [];
  S.mode = "outline";
  S.media = [];
  clearMedia();
  clearPreloads();
  clearCanvas();
  S.name = String(msg.name ?? "");
  S.count = slides.length;
  S.index = S.count ? Math.min(S.index, S.count) : 1;
  titleEl.textContent = S.name;
  titleEl.title = S.name;
  counter.title = "";
  // A notice is the whole sentence (a deck kept from PowerPoint says why); a reason gets the usual ending.
  banner.textContent =
    typeof msg.notice === "string" ? msg.notice : `${String(msg.reason ?? "PowerPoint isn't available here")}. Showing slide text only.`;
  banner.hidden = false;
  cardEls = slides.map((s) => {
    const card = el("section", { class: "pp-card" }, el("h3", null, `${s.index}. ${s.title || "Untitled slide"}`));
    for (const p of s.paragraphs ?? []) card.append(el("p", null, String(p)));
    if (!(s.paragraphs ?? []).length) card.append(el("p", { class: "pp-card-empty" }, "No text on this slide."));
    if (s.notes) card.append(el("div", { class: "pp-card-notes" }, `Notes: ${s.notes}`));
    return card;
  });
  replaceAll(outlineView, cardEls.length ? cardEls : [el("p", { class: "pp-empty" }, EMPTY_DECK)]);
  mount();
  refresh();
}

// ---- messages --------------------------------------------------------------

onLoad(
  () => undefined, // the host never sends bytes here; slides arrive as PNG URLs
  (msg) => {
    switch (msg.type) {
      case "slidesStart":
        startDeck(msg);
        break;
      case "slide":
        addSlide(msg);
        break;
      case "slidesDone":
        onDone(msg);
        break;
      case "outline":
        showOutline(msg);
        break;
      case "notice":
        showNotice(String(msg.message ?? ""));
        break;
      case "media":
        onMedia(msg);
        break;
      case "slideMedia":
        showSlideMedia(msg);
        break;
    }
  },
  {
    // The error page replaces the slides: let the GIFs and preloads go with them.
    onError: () => {
      clearMedia();
      clearPreloads();
      clearCanvas();
      return false;
    },
  },
);
