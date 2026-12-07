// The PowerPoint webview's slide images (review finding: paging grew the renderer by about
// 500 MB, because every full-size slide that went through an <img> stayed in Chromium's
// decoded-image cache). Slides are fetched and decoded into ImageBitmaps that are closed
// when no longer needed; the current one is drawn on a canvas. Runs on the fake DOM.
const { test } = require("node:test");
const assert = require("node:assert/strict");
const { installDom, flush, FakeElement } = require("./webview-logic-dom");
const { loadTs } = require("./helpers/bundle");

function boot({ failing = new Set() } = {}) {
  const dom = installDom();
  const fetches = [];
  const open = new Set();
  const closed = [];
  const draws = [];
  const saved = { fetch: globalThis.fetch, createImageBitmap: globalThis.createImageBitmap, getContext: FakeElement.prototype.getContext };
  globalThis.fetch = async (url) => {
    fetches.push(url);
    return { ok: !failing.has(url), status: failing.has(url) ? 404 : 200, blob: async () => ({ url }) };
  };
  globalThis.createImageBitmap = async (blob) => {
    const bmp = {
      src: blob.url,
      width: 1920,
      height: 1080,
      close() {
        if (!open.has(bmp)) throw new Error(`closed twice: ${blob.url}`);
        open.delete(bmp);
        closed.push(blob.url);
      },
    };
    open.add(bmp);
    return bmp;
  };
  FakeElement.prototype.getContext = function () {
    return { drawImage: (bmp) => draws.push(bmp.src) };
  };
  FakeElement.prototype.scrollIntoView = () => {};
  // The key handler tells buttons apart from other elements; the fake DOM has one element class.
  globalThis.HTMLButtonElement ??= class {};
  loadTs("src/webview/pptx.ts");
  const key = async (k) => {
    const ev = { type: "keydown", key: k, target: dom.document.body, preventDefault() {} };
    for (const l of [...dom.window.listeners]) if (l.type === "keydown") l.fn(ev);
    await flush();
  };
  const restore = () => {
    globalThis.fetch = saved.fetch;
    globalThis.createImageBitmap = saved.createImageBitmap;
    FakeElement.prototype.getContext = saved.getContext;
  };
  return { dom, fetches, open, closed, draws, key, restore };
}

async function loadDeck(dom, count) {
  await dom.message({ type: "slidesStart", name: "d.pptx", count, width: 1920, height: 1080 });
  for (let i = 1; i <= count; i++) await dom.message({ type: "slide", index: i, src: `/s${i}.png`, thumb: `/t${i}.png`, hidden: false, notes: "" });
  await flush();
}

test("paging decodes each slide once, uses the neighbour preloads, and never holds more than three bitmaps", async () => {
  const w = boot();
  try {
    await loadDeck(w.dom, 6);
    const canvas = w.dom.document.querySelector("canvas.pp-slide");
    assert.ok(canvas, "the slide is a canvas");
    assert.equal(w.draws.at(-1), "/s1.png");
    assert.equal(canvas.hidden, false);
    assert.deepEqual([...new Set(w.fetches)].sort(), ["/s1.png", "/s2.png"]);
    for (let i = 2; i <= 6; i++) {
      const before = w.fetches.length;
      await w.key("ArrowRight");
      assert.equal(w.draws.at(-1), `/s${i}.png`, `slide ${i} is drawn`);
      // Review: the preload of the new slide was closed before it could be used.
      assert.ok(!w.fetches.slice(before).includes(`/s${i}.png`), `slide ${i} came from its preload`);
      assert.ok(w.fetches.length - before <= 1, `one fetch per turn (turn to ${i}: ${w.fetches.slice(before)})`);
      assert.ok(w.open.size <= 3, `open bitmaps: ${w.open.size}`);
    }
    assert.equal(new Set(w.fetches).size, w.fetches.length, "no slide fetched twice");
    // Back one: slide 5 is still decoded, and slide 6 (just left) becomes the neighbour.
    const before = w.fetches.length;
    await w.key("ArrowLeft");
    assert.equal(w.draws.at(-1), "/s5.png");
    assert.deepEqual(w.fetches.slice(before), ["/s4.png"], "only the new neighbour is decoded");
    assert.deepEqual([...w.open].map((b) => b.src).sort(), ["/s4.png", "/s5.png", "/s6.png"]);
    // Jumping far closes everything that is no longer the slide or a neighbour.
    await w.key("Home");
    assert.equal(w.draws.at(-1), "/s1.png");
    assert.deepEqual([...w.open].map((b) => b.src).sort(), ["/s1.png", "/s2.png"]);
    // No full-size slide in any <img>.
    const imgs = w.dom.document.querySelectorAll("img").map((i) => i.getAttribute("src") || "");
    assert.ok(imgs.every((s) => !/\/s\d+\.png$/.test(s)), imgs.join(","));
    // The outline (or an error page) lets every bitmap go.
    await w.dom.message({ type: "outline", name: "d.pptx", reason: "x", slides: [] });
    await flush();
    assert.equal(w.open.size, 0, "all bitmaps closed");
    assert.equal(canvas.width, 0, "the canvas pixels are freed");
  } finally {
    w.restore();
  }
});

test("a slide that can't be loaded keeps its message through later refreshes", async () => {
  const w = boot({ failing: new Set(["/s1.png"]) });
  try {
    await loadDeck(w.dom, 3);
    const text = () => w.dom.document.querySelector(".pp-placeholder-text").textContent;
    assert.equal(text(), "Couldn't load slide 1.");
    // A refresh (notes toggled, another slide arriving) must not turn it into "Loading slide 1…".
    await w.dom.message({ type: "slide", index: 3, src: "/s3b.png", thumb: "/t3.png", hidden: false, notes: "" });
    await flush();
    assert.equal(text(), "Couldn't load slide 1.");
    assert.equal(w.dom.document.querySelector("canvas.pp-slide").hidden, true);
    await w.key("ArrowRight");
    assert.equal(w.draws.at(-1), "/s2.png", "the next slide still shows");
  } finally {
    w.restore();
  }
});

test("the outline banner shows a notice as the whole sentence, and a reason with the usual ending", async () => {
  const w = boot();
  try {
    const notice = "This presentation links to outside files, so it is shown as text only.";
    await w.dom.message({ type: "outline", name: "d.pptx", reason: "This presentation links to outside files", notice, slides: [] });
    await flush();
    const banner = w.dom.document.querySelector(".pp-banner");
    assert.equal(banner.textContent, notice);
    assert.equal(banner.hidden, false);
    await w.dom.message({ type: "outline", name: "d.pptx", reason: "PowerPoint isn't available here", slides: [] });
    await flush();
    assert.equal(banner.textContent, "PowerPoint isn't available here. Showing slide text only.");
  } finally {
    w.restore();
  }
});
