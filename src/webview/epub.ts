// EPUB preview: unzips the book, builds a table of contents and shows one
// chapter at a time in a sandboxed iframe (no scripts ever run).
import { unzipSync } from "../zipGuard";
import { app, button, el, getState, onLoad, saveState, toolbar, vscode } from "./common";

const OPS_NS = "http://www.idpf.org/2007/ops";
const XLINK_NS = "http://www.w3.org/1999/xlink";

interface ManifestItem {
  id: string;
  path: string;
  type: string;
  props: string;
}

interface TocEntry {
  label: string;
  path: string;
  hash: string;
  children: TocEntry[];
}

type Theme = "light" | "sepia" | "dark";

const utf8 = new TextDecoder("utf-8");

// ---------- path / XML helpers ----------

function dirname(path: string): string {
  const i = path.lastIndexOf("/");
  return i < 0 ? "" : path.slice(0, i + 1);
}

/** Resolve `href` (may carry ?query and #hash) relative to the file `base` inside the zip. */
function resolvePath(base: string, href: string): { path: string; hash: string } {
  const h = href.indexOf("#");
  const hash = h >= 0 ? href.slice(h + 1) : "";
  let file = h >= 0 ? href.slice(0, h) : href;
  const q = file.indexOf("?");
  if (q >= 0) file = file.slice(0, q);
  try {
    file = decodeURIComponent(file);
  } catch {
    /* keep undecoded */
  }
  if (file === "") return { path: base, hash };
  const parts = (file.startsWith("/") ? file.slice(1) : dirname(base) + file).split("/");
  const out: string[] = [];
  for (const part of parts) {
    if (part === "" || part === ".") continue;
    if (part === "..") out.pop();
    else out.push(part);
  }
  return { path: out.join("/"), hash };
}

/** True for URLs with a scheme (http:, data:, javascript: ...). */
function hasScheme(url: string): boolean {
  return /^[a-z][a-z0-9+.-]*:/i.test(url);
}

function byLocalName(parent: Document | Element, name: string): Element[] {
  return Array.from(parent.getElementsByTagNameNS("*", name));
}

function parseXml(text: string): Document {
  return new DOMParser().parseFromString(text, "application/xml");
}

function hasParseError(doc: Document): boolean {
  return doc.getElementsByTagName("parsererror").length > 0;
}

/** Parse as XHTML, falling back to the forgiving HTML parser. */
function parseXhtml(text: string): { doc: Document; isXml: boolean } {
  const doc = new DOMParser().parseFromString(text, "application/xhtml+xml");
  if (hasParseError(doc)) {
    return { doc: new DOMParser().parseFromString(text, "text/html"), isXml: false };
  }
  return { doc, isXml: true };
}

const MIME_BY_EXT: Record<string, string> = {
  css: "text/css",
  png: "image/png",
  jpg: "image/jpeg",
  jpeg: "image/jpeg",
  gif: "image/gif",
  svg: "image/svg+xml",
  webp: "image/webp",
  ttf: "font/ttf",
  otf: "font/otf",
  woff: "font/woff",
  woff2: "font/woff2",
  mp3: "audio/mpeg",
  mp4: "video/mp4",
};

// ---------- reading theme ----------

const THEME_COLORS: Record<Theme, [string, string, string]> = {
  light: ["#ffffff", "#1b1b1b", "#0b57d0"],
  sepia: ["#f4ecd8", "#3b2f22", "#7a4b12"],
  dark: ["#1e1e1e", "#d4d4d4", "#6cb6ff"],
};

function readerCss(theme: Theme, fontScale: number): string {
  const [bg, fg, link] = THEME_COLORS[theme];
  return `
html { font-size: ${Math.round(fontScale * 100)}% !important; }
html, body { background: ${bg} !important; color: ${fg} !important; }
body { max-width: 46em; margin: 0 auto !important; padding: 2em 2.5em 4em !important; line-height: 1.55; overflow-wrap: break-word; }
${theme === "light" ? "" : "body * { color: inherit !important; background-color: transparent !important; border-color: currentColor; }"}
a, a * { color: ${link} !important; }
img, svg, video { max-width: 100% !important; height: auto; }
pre { white-space: pre-wrap; }`;
}

// ---------- the book ----------

export class Book {
  /** The zip's entries by name. A Map, so a path from the package ("constructor") finds no Object.prototype member. */
  private files: Map<string, Uint8Array>;
  private manifestById = new Map<string, ManifestItem>();
  private manifestByPath = new Map<string, ManifestItem>();
  private resourceUrls = new Map<string, string>();
  spine: ManifestItem[] = [];
  toc: TocEntry[] = [];
  title = "";
  author = "";
  private opfDoc: Document;

  constructor(bytes: Uint8Array, fallbackTitle: string) {
    this.files = new Map(Object.entries(unzipSync(bytes)));
    const container = this.text("META-INF/container.xml");
    if (!container) throw new Error("This EPUB has no META-INF/container.xml.");
    const opfPath = byLocalName(parseXml(container), "rootfile")[0]?.getAttribute("full-path");
    if (!opfPath || !this.files.has(opfPath)) {
      throw new Error("The EPUB package document could not be found.");
    }
    this.opfDoc = parseXml(this.text(opfPath)!);

    for (const item of byLocalName(this.opfDoc, "item")) {
      const id = item.getAttribute("id") || "";
      const entry: ManifestItem = {
        id,
        path: resolvePath(opfPath, item.getAttribute("href") || "").path,
        type: item.getAttribute("media-type") || "",
        props: item.getAttribute("properties") || "",
      };
      this.manifestById.set(id, entry);
      this.manifestByPath.set(entry.path, entry);
    }

    this.spine = byLocalName(this.opfDoc, "itemref")
      .filter((ref) => ref.getAttribute("linear") !== "no")
      .map((ref) => this.manifestById.get(ref.getAttribute("idref") || ""))
      .filter((item): item is ManifestItem => !!item && this.files.has(item.path));
    if (this.spine.length === 0) throw new Error("This EPUB has no readable chapters.");

    this.title = byLocalName(this.opfDoc, "title")[0]?.textContent?.trim() || fallbackTitle;
    this.author = byLocalName(this.opfDoc, "creator")[0]?.textContent?.trim() || "";
    this.toc = this.loadToc();
  }

  private text(path: string): string | undefined {
    const data = this.files.get(path);
    return data ? utf8.decode(data) : undefined;
  }

  // ----- table of contents -----

  /** EPUB 3 nav document first, then the EPUB 2 NCX. */
  private loadToc(): TocEntry[] {
    let toc: TocEntry[] = [];
    const navItem = [...this.manifestById.values()].find((i) => i.props.split(/\s+/).includes("nav"));
    if (navItem) toc = this.parseNav(navItem);
    if (toc.length === 0) {
      const spineEl = byLocalName(this.opfDoc, "spine")[0];
      const ncx =
        this.manifestById.get(spineEl?.getAttribute("toc") || "") ||
        [...this.manifestById.values()].find((i) => i.type === "application/x-dtbncx+xml");
      if (ncx) toc = this.parseNcx(ncx);
    }
    return toc;
  }

  private parseNav(item: ManifestItem): TocEntry[] {
    const src = this.text(item.path);
    if (!src) return [];
    const { doc } = parseXhtml(src);
    const navs = byLocalName(doc, "nav");
    const nav =
      navs.find(
        (n) => n.getAttributeNS(OPS_NS, "type") === "toc" || n.getAttribute("epub:type") === "toc",
      ) || navs[0];
    if (!nav) return [];
    const readList = (ol: Element | undefined): TocEntry[] =>
      ol
        ? Array.from(ol.children)
            .filter((li) => li.localName === "li")
            .map((li) => {
              const link = Array.from(li.children).find(
                (c) => c.localName === "a" || c.localName === "span",
              );
              const href = link?.getAttribute("href") || "";
              const target = href ? resolvePath(item.path, href) : { path: "", hash: "" };
              const sub = Array.from(li.children).find((c) => c.localName === "ol");
              return {
                label: (link?.textContent || "").trim().replace(/\s+/g, " "),
                path: target.path,
                hash: target.hash,
                children: readList(sub),
              };
            })
            .filter((entry) => entry.label)
        : [];
    return readList(Array.from(nav.children).find((c) => c.localName === "ol"));
  }

  private parseNcx(item: ManifestItem): TocEntry[] {
    const src = this.text(item.path);
    if (!src) return [];
    const doc = parseXml(src);
    const readPoints = (parent: Element | undefined): TocEntry[] =>
      parent
        ? Array.from(parent.children)
            .filter((c) => c.localName === "navPoint")
            .map((point) => {
              const label = byLocalName(point, "text")[0]?.textContent?.trim() || "";
              const src = byLocalName(point, "content")[0]?.getAttribute("src") || "";
              const target = resolvePath(item.path, src);
              return { label, path: target.path, hash: target.hash, children: readPoints(point) };
            })
        : [];
    return readPoints(byLocalName(doc, "navMap")[0]);
  }

  // ----- resources as blob: URLs -----

  /** Revoke every blob: URL made for this book's resources. */
  dispose(): void {
    for (const url of this.resourceUrls.values()) if (url) URL.revokeObjectURL(url);
    this.resourceUrls.clear();
  }

  private mimeFor(path: string): string {
    const declared = this.manifestByPath.get(path)?.type;
    if (declared) return declared;
    const ext = path.split(".").pop()?.toLowerCase() || "";
    return MIME_BY_EXT[ext] || "application/octet-stream";
  }

  /** Rewrite url(...) and @import in CSS so they point at blob: URLs. External URLs are kept (url) or dropped (@import). */
  rewriteCss(css: string, basePath: string): string {
    return css
      .replace(/url\(\s*(['"]?)([^'")]+)\1\s*\)/g, (whole, _q, ref: string) => {
        if (hasScheme(ref) || ref.startsWith("#")) return whole;
        const url = this.resourceUrl(resolvePath(basePath, ref).path);
        return url ? `url("${url}")` : whole;
      })
      .replace(/@import\s+(['"])([^'"]+)\1/g, (whole, _q, ref: string) => {
        if (hasScheme(ref)) return "";
        const url = this.resourceUrl(resolvePath(basePath, ref).path);
        return url ? `@import url("${url}")` : whole;
      });
  }

  /** blob: URL for a file in the zip (cached). The empty string is a placeholder that breaks CSS import cycles. */
  resourceUrl(path: string): string | undefined {
    if (this.resourceUrls.has(path)) return this.resourceUrls.get(path);
    const data = this.files.get(path);
    if (!data) return undefined;
    const type = this.mimeFor(path);
    this.resourceUrls.set(path, "");
    const blob =
      type === "text/css"
        ? new Blob([this.rewriteCss(utf8.decode(data), path)], { type })
        : new Blob([data as BlobPart], { type });
    const url = URL.createObjectURL(blob);
    this.resourceUrls.set(path, url);
    return url;
  }

  // ----- chapters -----

  /** Build a sanitised copy of a chapter and return a blob: URL for the iframe. */
  chapterUrl(item: ManifestItem): string {
    const source = this.text(item.path) || "";
    if (item.type === "image/svg+xml") {
      return URL.createObjectURL(new Blob([source], { type: "image/svg+xml" }));
    }
    const { doc, isXml } = parseXhtml(source);
    for (const script of Array.from(doc.querySelectorAll("script"))) script.remove();
    for (const node of Array.from(doc.querySelectorAll("*"))) this.sanitizeElement(node, item.path);
    const html = isXml
      ? new XMLSerializer().serializeToString(doc)
      : "<!DOCTYPE html>\n" + doc.documentElement.outerHTML;
    return URL.createObjectURL(
      new Blob([html], { type: isXml ? "application/xhtml+xml" : "text/html" }),
    );
  }

  private sanitizeElement(node: Element, chapterPath: string): void {
    for (const attr of Array.from(node.attributes)) {
      if (/^on/i.test(attr.name)) node.removeAttribute(attr.name);
    }
    // Point a relative URL attribute at the matching blob: URL.
    const rewriteAttr = (name: string, ns?: string) => {
      const value = ns ? node.getAttributeNS(ns, "href") : node.getAttribute(name);
      if (!value || hasScheme(value) || value.startsWith("#")) return;
      const url = this.resourceUrl(resolvePath(chapterPath, value).path);
      if (!url) return;
      if (ns) node.setAttributeNS(ns, "xlink:href", url);
      else node.setAttribute(name, url);
    };

    const tag = node.localName;
    if (["img", "source", "audio", "video", "track", "embed"].includes(tag)) rewriteAttr("src");
    if (tag === "video") rewriteAttr("poster");
    if (tag === "image" || tag === "use") {
      rewriteAttr("href");
      rewriteAttr("href", XLINK_NS);
    }
    if (tag === "link") {
      if ((node.getAttribute("rel") || "").toLowerCase().includes("stylesheet")) rewriteAttr("href");
      else node.remove();
    }
    if (tag === "a") {
      const href = node.getAttribute("href");
      if (href && !hasScheme(href)) {
        const target = resolvePath(chapterPath, href);
        node.setAttribute("data-epub-path", target.path);
        node.setAttribute("data-epub-hash", target.hash);
      }
    }
    if (tag === "img" && node.hasAttribute("srcset")) node.removeAttribute("srcset");
    const style = node.getAttribute("style");
    if (style && style.includes("url(")) node.setAttribute("style", this.rewriteCss(style, chapterPath));
    if (tag === "style" && node.textContent) {
      node.textContent = this.rewriteCss(node.textContent, chapterPath);
    }
  }
}

// ---------- the viewer ----------

/** Releases the book on screen: its listeners and blob: URLs. Set by each load. */
let closeBook: (() => void) | undefined;

onLoad(async (msg) => {
  // The file is sent again when it changes on disk; let go of the previous book first.
  closeBook?.();
  closeBook = undefined;
  const book = new Book(msg.bytes, msg.name);
  const spine = book.spine;

  const saved = getState();
  let chapter = Math.min(saved.chapter ?? 0, spine.length - 1);
  let fontScale: number = saved.fontScale ?? 1;
  let theme: Theme =
    saved.theme ?? (document.body.classList.contains("vscode-light") ? "light" : "dark");
  let tocVisible: boolean = saved.toc ?? true;
  let currentUrl: string | undefined;

  const { bar, left, right } = toolbar(book.title);

  const tocButton = button("☰", "Table of contents", () => {
    tocVisible = !tocVisible;
    tocPane.style.display = tocVisible ? "" : "none";
    tocButton.classList.toggle("on", tocVisible);
    saveState({ toc: tocVisible });
  });
  tocButton.classList.toggle("on", tocVisible);
  const prevButton = button("◀", "Previous chapter", () => showChapter(chapter - 1));
  const nextButton = button("▶", "Next chapter", () => showChapter(chapter + 1));
  const label = el("span", { class: "tb-label" });
  left.append(tocButton, prevButton, label, nextButton);

  const themeButton = button("", "Change page color", () => {
    theme = theme === "light" ? "sepia" : theme === "sepia" ? "dark" : "light";
    saveState({ theme });
    applyTheme();
  });
  right.append(
    button("A−", "Smaller text", () => setFontScale(fontScale / 1.1)),
    button("A+", "Larger text", () => setFontScale(fontScale * 1.1)),
    themeButton,
  );

  // No allow-scripts: book scripts can never run. allow-same-origin lets us style the frame.
  const frame = el("iframe", { class: "epub-frame", sandbox: "allow-same-origin", title: "Chapter" });
  const stage = el("div", { class: "content epub-stage" }, frame);
  const tocPane = el("div", { class: "epub-toc" });
  tocPane.style.display = tocVisible ? "" : "none";
  if (book.author) {
    tocPane.append(
      el(
        "div",
        { class: "epub-meta" },
        el("div", { class: "epub-title" }, book.title),
        el("div", { class: "muted" }, book.author),
      ),
    );
  }

  // Build the TOC; `index` is the spine position of the target (-1 if not a chapter).
  const tocItems: { el: HTMLElement; index: number }[] = [];
  function addTocEntries(entries: TocEntry[], parent: HTMLElement, depth: number): void {
    for (const entry of entries) {
      const index = spine.findIndex((s) => s.path === entry.path);
      const item = el(
        "div",
        {
          class: "toc-item",
          style: { paddingLeft: `${8 + depth * 14}px` },
          title: entry.label,
          onclick: () => index >= 0 && showChapter(index, entry.hash),
        },
        entry.label,
      );
      if (index < 0) item.classList.add("muted");
      parent.append(item);
      tocItems.push({ el: item, index });
      if (entry.children.length) addTocEntries(entry.children, parent, depth + 1);
    }
  }
  if (book.toc.length) {
    addTocEntries(book.toc, tocPane, 0);
  } else {
    spine.forEach((item, index) => {
      const row = el(
        "div",
        { class: "toc-item", onclick: () => showChapter(index) },
        item.path.split("/").pop() || `Chapter ${index + 1}`,
      );
      tocPane.append(row);
      tocItems.push({ el: row, index });
    });
  }
  app().replaceChildren(bar, el("div", { class: "row" }, tocPane, stage));

  function applyTheme(): void {
    themeButton.textContent = theme === "light" ? "☀" : theme === "sepia" ? "☕" : "☾";
    stage.dataset.theme = theme;
    const doc = frame.contentDocument;
    if (!doc) return;
    let style = doc.getElementById("__reader");
    if (!style) {
      style = doc.createElementNS("http://www.w3.org/1999/xhtml", "style");
      style.id = "__reader";
      (doc.head || doc.documentElement).appendChild(style);
    }
    style.textContent = readerCss(theme, fontScale);
  }

  function setFontScale(scale: number): void {
    fontScale = Math.max(0.6, Math.min(2.5, scale));
    saveState({ fontScale });
    applyTheme();
  }

  function scrollToAnchor(id: string): void {
    const doc = frame.contentDocument;
    (doc?.getElementById(id) || doc?.getElementsByName(id)[0])?.scrollIntoView({ block: "start" });
  }

  function onKeydown(ev: KeyboardEvent): void {
    if (ev.key === "ArrowRight" && !ev.altKey) showChapter(chapter + 1);
    else if (ev.key === "ArrowLeft" && !ev.altKey) showChapter(chapter - 1);
  }

  /** Runs when the chapter document has loaded: theme, link handling, scroll restore. */
  function onFrameLoaded(hash: string, scroll: number | undefined): void {
    const doc = frame.contentDocument;
    const win = frame.contentWindow;
    if (!doc || !win) return;
    applyTheme();
    doc.addEventListener("click", (ev) => {
      const anchor = (ev.target as Element).closest?.("a");
      if (!anchor) return;
      const href = anchor.getAttribute("href") || "";
      ev.preventDefault();
      if (hasScheme(href)) {
        if (/^https?:/i.test(href)) vscode.postMessage({ type: "openExternal", url: href });
        return;
      }
      const path = anchor.getAttribute("data-epub-path") || "";
      const targetHash = anchor.getAttribute("data-epub-hash") || "";
      const index = spine.findIndex((s) => s.path === path);
      if (index === chapter && targetHash) scrollToAnchor(targetHash);
      else if (index >= 0) showChapter(index, targetHash);
    });
    doc.addEventListener("keydown", onKeydown);
    let timer: number | undefined;
    win.addEventListener("scroll", () => {
      clearTimeout(timer);
      timer = window.setTimeout(() => saveState({ scroll: win.scrollY }), 200);
    });
    if (hash) scrollToAnchor(hash);
    else win.scrollTo(0, scroll ?? 0);
  }

  function showChapter(index: number, hash = "", scroll?: number): void {
    if (index < 0 || index >= spine.length) return;
    chapter = index;
    label.textContent = `${chapter + 1} / ${spine.length}`;
    prevButton.disabled = chapter === 0;
    nextButton.disabled = chapter === spine.length - 1;
    let active: HTMLElement | undefined;
    for (const entry of tocItems) {
      const on = entry.index === chapter && !active;
      entry.el.classList.toggle("on", on);
      if (on) active = entry.el;
    }
    active?.scrollIntoView({ block: "nearest" });
    saveState({ chapter, scroll: scroll ?? 0 });
    if (currentUrl) URL.revokeObjectURL(currentUrl);
    currentUrl = book.chapterUrl(spine[chapter]);
    frame.onload = () => onFrameLoaded(hash, scroll);
    frame.src = currentUrl;
  }

  const listeners = new AbortController();
  document.addEventListener("keydown", onKeydown, { signal: listeners.signal });
  closeBook = () => {
    listeners.abort();
    frame.onload = null;
    if (currentUrl) URL.revokeObjectURL(currentUrl);
    currentUrl = undefined;
    book.dispose();
  };
  applyTheme();
  showChapter(chapter, "", saved.scroll);
});
