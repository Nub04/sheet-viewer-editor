// Archive browser: tree with sizes/dates, filter, entry preview. All archive
// work happens in the extension host; this file only talks to it by messages.
// Only the rows in view are in the DOM, so archives with 100,000 entries and
// filters matching most of them stay quick.

import { app, button, el, formatBytes, getState, onLoad, saveState, toolbar, vscode } from "./common";
import {
  buildTree,
  flatten,
  markMatches,
  selectedFilePaths,
  type ArchiveEntry,
  type Row,
  type TreeNode,
} from "./archiveTree";

/** Row height in px; matches .arc-row in media/css/archive.css. The header row is one row high. */
const ROW_H = 24;
/** Rows drawn above and below the visible ones. */
const OVERSCAN = 20;

const formatSize = (n: number) => (Number.isFinite(n) ? formatBytes(n) : "");

function formatDate(value: unknown): string {
  if (!value) return "";
  const date = new Date(value as any);
  return Number.isNaN(date.getTime())
    ? ""
    : date.toLocaleString(undefined, {
        year: "numeric",
        month: "short",
        day: "numeric",
        hour: "2-digit",
        minute: "2-digit",
      });
}

// ---------------------------------------------------------------- state

let root: TreeNode | undefined;
let byPath = new Map<string, TreeNode>();
let rows: Row[] = [];
let selected = new Set<string>();
let previewPath = ""; // path whose preview is (or will be) shown
let expanded = new Set<string>();
let filter = ""; // lower-cased
/** Number of the latest entry request; the host echoes it, older replies are dropped. */
let requestSeq = 0;
/** blob: URL of the image in the preview pane, revoked when the pane changes. */
let previewUrl: string | undefined;
let lastWindow = "";

const listEl = el("div", { class: "arc-list" });
const scroller = el("div", { class: "content" }, listEl);
const topPad = el("div");
const bottomPad = el("div");
const head = el(
  "div",
  { class: "arc-row arc-head" },
  el("span", { class: "name" }, "Name"),
  el("span", { class: "size" }, "Size"),
  el("span", { class: "packed" }, "Saved"),
  el("span", { class: "date" }, "Modified"),
);
const previewEl = el("div", { class: "arc-preview" });
const summaryEl = el("span", { class: "tb-label", style: { minWidth: "auto" } });
const filterInput = el("input", {
  class: "tb-input",
  placeholder: "Filter…",
  style: { width: "160px" },
});
const extractSelectedBtn = button("Extract selected", "Extract the selected files and folders", () => {
  // The raw path of every file under the selection, so the host can match entries exactly.
  const paths = selectedFilePaths(byPath, selected);
  if (paths.length === 0) {
    setPreview(el("div", { class: "muted", style: { padding: "12px" } }, "The selection holds no files to extract."));
    return;
  }
  vscode.postMessage({ type: "extract", paths });
});

// ---------------------------------------------------------------- list

function packedLabel(node: TreeNode): string {
  const packed = node.entry?.packed;
  return !node.dir && packed != null && node.size > 0 && packed < node.size
    ? `${Math.round((1 - packed / node.size) * 100)}%`
    : "";
}

function createRow({ node, depth, open }: Row, index: number): HTMLElement {
  const twisty = node.dir ? (open ? "▾" : "▸") : "";
  return el(
    "div",
    {
      class: "arc-row" + (selected.has(node.path) ? " sel" : "") + (node.entry?.special ? " special" : ""),
      "data-i": index,
      title: node.path,
    },
    el(
      "span",
      { class: "name", style: { paddingLeft: `${8 + depth * 16}px` } },
      el("span", { class: "twisty" }, twisty),
      el("span", { class: node.dir ? "dir" : "" }, node.name),
    ),
    el("span", { class: "size" }, node.dir ? `${node.files} item${node.files === 1 ? "" : "s"}` : formatSize(node.size)),
    el("span", { class: "packed" }, packedLabel(node)),
    el("span", { class: "date" }, formatDate(node.entry?.mtime)),
  );
}

/** Rebuild the row model (after a folder opens or closes, or the filter changes). */
function rebuildRows(): void {
  if (!root) return;
  if (filter) markMatches(root, filter);
  rows = flatten(root, expanded, filter);
  renderWindow(true);
}

/** Draw the rows in view; spacers stand in for the others. Skipped if the window did not move. */
function renderWindow(force = false): void {
  if (!root) return;
  const top = Math.max(0, scroller.scrollTop - ROW_H);
  const first = Math.max(0, Math.floor(top / ROW_H) - OVERSCAN);
  const last = Math.min(rows.length, Math.ceil((top + scroller.clientHeight) / ROW_H) + OVERSCAN);
  const key = `${first}:${last}:${rows.length}`;
  if (!force && key === lastWindow) return;
  lastWindow = key;
  topPad.style.height = `${first * ROW_H}px`;
  bottomPad.style.height = `${(rows.length - last) * ROW_H}px`;
  const visible: HTMLElement[] = [];
  for (let i = first; i < last; i++) visible.push(createRow(rows[i], i));
  listEl.replaceChildren(
    head,
    ...(rows.length
      ? [topPad, ...visible, bottomPad]
      : [el("div", { class: "muted", style: { padding: "12px" } }, filter ? "No matches." : "This archive is empty.")]),
  );
  extractSelectedBtn.disabled = selected.size === 0;
}

let scrollFrame = 0;
scroller.addEventListener("scroll", () => {
  if (scrollFrame) return;
  scrollFrame = requestAnimationFrame(() => {
    scrollFrame = 0;
    renderWindow();
  });
});

// A taller panel shows more rows: draw them without waiting for a scroll.
new ResizeObserver(() => renderWindow()).observe(scroller);

/** The list row under an event, if any. */
function rowAt(ev: Event): Row | undefined {
  const rowEl = (ev.target as Element).closest?.<HTMLElement>(".arc-row[data-i]");
  return rowEl ? rows[Number(rowEl.dataset.i)] : undefined;
}

// One listener each for the whole list, not one per row.
listEl.addEventListener("click", (ev) => {
  const row = rowAt(ev);
  if (row) onRowClick(row.node, ev);
});
listEl.addEventListener("dblclick", (ev) => {
  const node = rowAt(ev)?.node;
  if (node && !node.dir && !node.entry?.special) vscode.postMessage({ type: "openEntry", path: node.path });
});

function onRowClick(node: TreeNode, ev: MouseEvent): void {
  let toggled = false;
  if (ev.ctrlKey || ev.metaKey) {
    if (selected.has(node.path)) selected.delete(node.path);
    else selected.add(node.path);
  } else {
    selected = new Set([node.path]);
    if (node.dir && !filter) {
      if (expanded.has(node.path)) expanded.delete(node.path);
      else expanded.add(node.path);
      saveState({ open: [...expanded] });
      toggled = true;
    }
  }
  previewPath = node.path;
  if (toggled) {
    rebuildRows();
  } else {
    // A selection change keeps the row elements: replacing the clicked row between
    // the two clicks of a double-click would stop the browser from firing dblclick.
    listEl.querySelectorAll<HTMLElement>(".arc-row[data-i]").forEach((rowEl) => {
      rowEl.classList.toggle("sel", selected.has(rows[Number(rowEl.dataset.i)].node.path));
    });
    extractSelectedBtn.disabled = selected.size === 0;
  }
  if (node.dir) showFolder(node);
  else requestEntry(node);
}

// ---------------------------------------------------------------- preview

/** Replace the preview pane, releasing the previous image. */
function setPreview(...nodes: HTMLElement[]): void {
  if (previewUrl) URL.revokeObjectURL(previewUrl);
  previewUrl = undefined;
  previewEl.replaceChildren(...nodes);
}

function showFolder(node: TreeNode): void {
  requestSeq++; // an entry reply still on its way is no longer wanted
  setPreview(
    el("div", { class: "pv-head" }, el("strong", null, node.name + "/")),
    el(
      "table",
      { class: "info" },
      el("tr", null, el("th", null, "Files"), el("td", null, String(node.files))),
      el("tr", null, el("th", null, "Size"), el("td", null, formatSize(node.size))),
    ),
  );
}

function requestEntry(node: TreeNode): void {
  setPreview(el("div", { class: "loading" }, "Loading…"));
  vscode.postMessage({ type: "entry", path: node.path, seq: ++requestSeq });
}

/** Host reply to an "entry" request. Ignored if the selection moved on or the archive was reloaded. */
function showEntry(msg: any): void {
  if (msg.path !== previewPath || (msg.seq !== undefined && msg.seq !== requestSeq)) return;
  const path = String(msg.path);
  const name = path.split("/").pop() || path;
  const canOpen = msg.view !== "none" && msg.view !== "error";
  const head = el(
    "div",
    { class: "pv-head" },
    el("strong", { title: path }, name),
    msg.size !== undefined ? el("span", { class: "muted" }, formatSize(Number(msg.size))) : null,
    msg.note ? el("span", { class: "muted" }, String(msg.note)) : null,
    canOpen ? button("Open", "Open this file in an editor tab", () => vscode.postMessage({ type: "openEntry", path })) : null,
  );
  let body: HTMLElement;
  let url: string | undefined;
  if (msg.view === "image") {
    url = URL.createObjectURL(new Blob([msg.bytes], { type: String(msg.mime) }));
    body = el("div", { class: "pv-image checker" }, el("img", { src: url }));
  } else if (msg.view === "text") {
    // textContent only; archive contents are untrusted.
    body = el("pre", { class: "pv-text" }, String(msg.text));
    if (msg.truncated) {
      body.append(el("div", { class: "muted" }, "\n(Preview truncated. Use Open to see the whole file.)"));
    }
  } else if (msg.view === "binary") {
    body = el(
      "div",
      { class: "muted", style: { padding: "8px 0" } },
      "Binary file. Use Open to view it with the editor VS Code picks for this type.",
    );
  } else if (msg.view === "error") {
    body = el("div", { class: "error", style: { padding: "8px 0" } }, String(msg.message));
  } else {
    body = el("div");
  }
  setPreview(head, body);
  previewUrl = url;
}

// ---------------------------------------------------------------- archive

/** Host message "archive": (re)build the whole UI. */
function showArchive(msg: any): void {
  const entries: ArchiveEntry[] = msg.entries;
  ({ root, byPath } = buildTree(entries));
  const state = getState();
  expanded = new Set(state.open ?? []);
  if (!state.open && root.children.size === 1) {
    // Single top-level folder: open it by default.
    const only = [...root.children.values()][0];
    if (only.dir) expanded.add(only.path);
  }
  filter = (state.filter ?? "").toLowerCase();
  filterInput.value = state.filter ?? "";

  let files = 0;
  let total = 0;
  for (const e of entries) {
    if (e.dir) continue;
    files++;
    total += e.size;
  }
  summaryEl.textContent = `${String(msg.format).toUpperCase()} · ${files} file${files === 1 ? "" : "s"} · ${formatSize(total)}`;
  // A listing that ended early says so (see Archive.note).
  if (typeof msg.note === "string") summaryEl.textContent += ` · ${msg.note}`;

  const { bar, left, right } = toolbar(String(msg.name));
  left.append(summaryEl);
  right.append(
    filterInput,
    extractSelectedBtn,
    button("Extract all…", "Extract everything to a folder", () => vscode.postMessage({ type: "extract" })),
  );
  // A new listing (the file changed on disk) drops the old preview and any reply still on its way.
  previewPath = "";
  requestSeq++;
  setPreview(
    el("div", { class: "muted", style: { padding: "12px" } }, "Select a file to preview it. Double-click to open it in a tab."),
  );
  app().replaceChildren(bar, el("div", { class: "row" }, scroller, previewEl));
  selected.clear();
  scroller.scrollTop = 0;
  rebuildRows();
}

let filterTimer: number | undefined;
filterInput.addEventListener("input", () => {
  clearTimeout(filterTimer);
  filterTimer = window.setTimeout(() => {
    filter = filterInput.value.trim().toLowerCase();
    saveState({ filter: filterInput.value.trim() });
    scroller.scrollTop = 0;
    rebuildRows();
  }, 120);
});

// The host sends "archive" / "entry" instead of "load".
onLoad(
  () => {},
  (msg) => {
    if (msg.type === "archive") showArchive(msg);
    else if (msg.type === "entry") showEntry(msg);
  },
  {
    // Once the archive is on screen, a failed request shows in the preview pane
    // instead of replacing the whole browser.
    onError: (message) => {
      if (!root) return false;
      setPreview(el("div", { class: "error" }, el("strong", null, "Something went wrong. "), message));
      return true;
    },
  },
);
