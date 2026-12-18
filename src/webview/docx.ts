// DOCX preview: renders the document with docx-preview and adds zoom controls.
import { renderAsync } from "docx-preview";
import { app, button, el, getState, onLoad, saveState, toolbar, vscode } from "./common";
import { installTextEditor } from "./docxedit";

const textEditor = installTextEditor();

onLoad(async (msg) => {
  const saved = getState();
  let zoom: number = saved.zoom ?? 1;

  const { bar, right } = toolbar(msg.name);
  const zoomLabel = el("span", { class: "tb-label" });
  right.append(
    button("✎ Edit text", "Edit the text of this document", () => textEditor.open()),
    button("−", "Zoom out", () => setZoom(zoom / 1.1)),
    zoomLabel,
    button("+", "Zoom in", () => setZoom(zoom * 1.1)),
    button("100%", "Actual size", () => setZoom(1)),
    button("Width", "Fit page width", () => fitWidth()),
  );

  const pages = el("div", { class: "docx-pages" });
  const styles = el("div"); // docx-preview puts its generated <style> elements here
  const content = el("div", { class: "content docx-content" }, styles, pages);
  app().replaceChildren(bar, content);

  await renderAsync(new Blob([msg.bytes as BlobPart]), pages, styles, {
    className: "docx",
    inWrapper: true,
    breakPages: true,
    ignoreLastRenderedPageBreak: true,
    renderHeaders: true,
    renderFooters: true,
    renderFootnotes: true,
    renderEndnotes: true,
    renderComments: false,
    renderChanges: false,
    useBase64URL: false,
    experimental: true,
    // An altChunk is HTML or another document the file embeds whole: not shown.
    renderAltChunks: false,
  });

  // Links: in-document anchors work normally; http(s) links go to the host; the rest are blocked.
  // VS Code's webview opens any link a click reaches it with, whatever its scheme and even after
  // preventDefault, so the click goes no further than here.
  pages.addEventListener("click", (ev) => {
    const anchor = (ev.target as Element).closest("a");
    if (!anchor) return;
    const href = anchor.getAttribute("href") || "";
    if (href.startsWith("#")) return;
    ev.preventDefault();
    ev.stopPropagation();
    if (/^https?:\/\//i.test(href)) vscode.postMessage({ type: "openExternal", url: href });
  });

  function setZoom(value: number): void {
    zoom = Math.max(0.25, Math.min(4, value));
    pages.style.zoom = String(zoom);
    zoomLabel.textContent = `${Math.round(zoom * 100)}%`;
    saveState({ zoom });
  }

  /** Zoom so the first page fills the viewer width. */
  function fitWidth(): void {
    const page = pages.querySelector<HTMLElement>("section.docx");
    if (!page) return;
    const width = page.offsetWidth;
    if (width > 0) setZoom((content.clientWidth - 48) / width);
  }

  setZoom(zoom);
  if (saved.scroll) content.scrollTop = saved.scroll;
  let timer: number | undefined;
  content.addEventListener("scroll", () => {
    clearTimeout(timer);
    timer = window.setTimeout(() => saveState({ scroll: content.scrollTop }), 200);
  });
});
