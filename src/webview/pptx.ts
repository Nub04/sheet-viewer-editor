// PowerPoint preview. Slides are PNGs rendered by the user's installed PowerPoint
// and streamed in one at a time; without PowerPoint the webview shows the slide
// text instead. The DOM and listeners are built once at module load, and every
// later message only updates them, so a reload from disk never adds a second
// toolbar or key handler.
import { app, button, el, getState, onLoad, saveState, toolbar, vscode } from "./common";

interface SlideInfo {
  src: string;
  hidden: boolean;
  notes: string;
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

const thumbs = el("div", { class: "pp-thumbs" });
const side = el("aside", { class: "pp-side" }, thumbs);
let thumbEls: HTMLElement[] = [];

const img = el("img", { class: "pp-slide", alt: "", decoding: "async" });
img.hidden = true;
const progress = el("progress", { class: "pp-progress", max: 1, value: 0 });
const placeholderText = el("div", { class: "pp-placeholder-text" });
const placeholder = el("div", { class: "pp-placeholder" }, placeholderText, progress);
const slideWrap = el("div", { class: "pp-slide-wrap" }, img, placeholder);
const outlineView = el("div", { class: "pp-outline" });
outlineView.hidden = true;
const stage = el("div", { class: "pp-stage" }, slideWrap, outlineView);
const notesText = el("div", { class: "pp-notes-text" });
const notesPane = el("div", { class: "pp-notes" }, el("h3", null, "Speaker notes"), notesText);
notesPane.hidden = true;
const main = el("div", { class: "pp-main" }, stage, notesPane);
const body = el("div", { class: "pp-body" }, side, main);
const root = el("div", { class: "pp-root" }, tb.bar, banner, body);
let cardEls: HTMLElement[] = [];

img.addEventListener("error", () => {
  if (S.mode !== "slides") return;
  placeholderText.textContent = `Couldn't load slide ${S.index}.`;
  img.hidden = true;
  placeholder.hidden = false;
});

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
  // A focused button keeps its own Space/Enter behaviour.
  if (ev.target instanceof HTMLButtonElement && (ev.key === " " || ev.key === "Enter")) return;
  let next: number;
  switch (ev.key) {
    case "ArrowRight":
    case "ArrowDown":
    case "PageDown":
      next = S.index + 1;
      break;
    case "ArrowLeft":
    case "ArrowUp":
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
  if (outline) {
    cardEls.forEach((c, k) => c.classList.toggle("active", k + 1 === S.index));
    if (follow) cardEls[S.index - 1]?.scrollIntoView({ block: "nearest" });
    return;
  }

  thumbEls.forEach((t, k) => t.classList.toggle("active", k + 1 === S.index));
  if (follow) thumbEls[S.index - 1]?.scrollIntoView({ block: "nearest" });

  const slide = S.slides[S.index - 1];
  if (slide) {
    if (img.getAttribute("src") !== slide.src) img.src = slide.src;
    img.style.width = S.actual ? `${S.width / (window.devicePixelRatio || 1)}px` : "";
    img.hidden = false;
    placeholder.hidden = true;
    notesText.textContent = slide.notes || "No speaker notes for this slide.";
  } else {
    img.hidden = true;
    placeholder.hidden = false;
    placeholderText.textContent = `Rendering slide ${S.index} of ${S.count}…`;
    progress.max = Math.max(1, S.count);
    progress.value = S.arrived;
    notesText.textContent = "Notes appear when this slide is rendered.";
  }
}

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
      { class: "pp-thumb", title: `Slide ${i}`, onclick: () => go(i, false) },
      box,
      el("div", { class: "pp-thumb-label" }, String(i)),
    );
  });
  thumbs.replaceChildren(...thumbEls);
}

function startDeck(msg: any): void {
  S.mode = "slides";
  S.name = String(msg.name ?? "");
  S.count = Math.max(0, Number(msg.count) || 0);
  S.width = Number(msg.width) || 1920;
  S.height = Number(msg.height) || 1080;
  S.slides = new Array(S.count);
  S.arrived = 0;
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
  const info: SlideInfo = { src: String(msg.src), hidden: msg.hidden === true, notes: String(msg.notes ?? "") };
  if (!S.slides[i - 1]) S.arrived++;
  S.slides[i - 1] = info;
  const t = thumbEls[i - 1];
  if (t) {
    t.querySelector(".pp-thumb-box")!.replaceChildren(
      el("img", { src: info.src, loading: "lazy", decoding: "async", alt: "", draggable: "false" }),
    );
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
  S.name = String(msg.name ?? "");
  S.count = slides.length;
  S.index = S.count ? Math.min(S.index, S.count) : 1;
  titleEl.textContent = S.name;
  titleEl.title = S.name;
  counter.title = "";
  banner.textContent = `${String(msg.reason ?? "PowerPoint isn't available here")}. Showing slide text only.`;
  banner.hidden = false;
  cardEls = slides.map((s) => {
    const card = el("section", { class: "pp-card" }, el("h3", null, `${s.index}. ${s.title || "Untitled slide"}`));
    for (const p of s.paragraphs ?? []) card.append(el("p", null, String(p)));
    if (!(s.paragraphs ?? []).length) card.append(el("p", { class: "pp-card-empty" }, "No text on this slide."));
    if (s.notes) card.append(el("div", { class: "pp-card-notes" }, `Notes: ${s.notes}`));
    return card;
  });
  outlineView.replaceChildren(...cardEls);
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
    }
  },
);
