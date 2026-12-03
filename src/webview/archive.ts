// Archive browser: tree with sizes/dates, filter, entry preview. All archive
// work happens in the extension host; this file only talks to it by messages.

import { app, button, el, formatBytes, getState, onLoad, saveState, toolbar, vscode } from "./common";

interface ArchiveEntry {
  path: string;
  dir?: boolean;
  size: number;
  packed?: number | null;
  mtime?: number | string | null;
  special?: boolean;
}

interface TreeNode {
  name: string;
  path: string;
  dir: boolean;
  children: Map<string, TreeNode>;
  size: number;
  files: number;
  entry?: ArchiveEntry;
}

const formatSize = (n: number) => (Number.isFinite(n) ? formatBytes(n) : "");

// ---------------------------------------------------------------- tree

function newNode(name: string, path: string, dir: boolean): TreeNode {
  return { name, path, dir, children: new Map(), size: 0, files: 0 };
}

/** Build the folder tree from flat entry paths and total up sizes / file counts. */
function buildTree(entries: ArchiveEntry[]): TreeNode {
  const root = newNode("", "", true);
  for (const entry of entries) {
    const parts = entry.path.replace(/\\/g, "/").split("/").filter(Boolean);
    let node = root;
    let path = "";
    for (let i = 0; i < parts.length; i++) {
      path += (path ? "/" : "") + parts[i];
      const last = i === parts.length - 1;
      let child = node.children.get(parts[i]);
      if (!child) {
        // Folder paths end in "/", file paths are replaced by the raw entry path below.
        child = newNode(parts[i], path + (last && !entry.dir ? "" : "/"), !last || !!entry.dir);
        node.children.set(parts[i], child);
      }
      if (last) {
        child.entry = entry;
        if (!entry.dir) child.path = entry.path;
      }
      node = child;
    }
  }
  const total = (node: TreeNode): void => {
    if (!node.dir) {
      node.size = node.entry?.size ?? 0;
      node.files = 1;
      return;
    }
    node.size = 0;
    node.files = 0;
    for (const child of node.children.values()) {
      total(child);
      node.size += child.size;
      node.files += child.files;
    }
  };
  total(root);
  return root;
}

/** Folders first, then natural name order. */
function sortedChildren(node: TreeNode): TreeNode[] {
  return [...node.children.values()].sort((a, b) =>
    a.dir === b.dir ? a.name.localeCompare(b.name, undefined, { numeric: true }) : a.dir ? -1 : 1,
  );
}

function* filePaths(node: TreeNode): Generator<string> {
  for (const child of node.children.values()) {
    if (child.dir) yield* filePaths(child);
    else yield child.path;
  }
}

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
let entries: ArchiveEntry[] = [];
let selected = new Set<string>();
let previewPath = ""; // path whose preview is (or will be) shown
let expanded = new Set<string>();
let filter = ""; // lower-cased

const listEl = el("div", { class: "arc-list" });
const previewEl = el("div", { class: "arc-preview" });
const summaryEl = el("span", { class: "tb-label", style: { minWidth: "auto" } });
const filterInput = el("input", {
  class: "tb-input",
  placeholder: "Filter…",
  style: { width: "160px" },
});
const extractSelectedBtn = button("Extract selected", "Extract the selected files and folders", () => {
  vscode.postMessage({ type: "extract", paths: [...selected] });
});

// ---------------------------------------------------------------- list

function matchesFilter(node: TreeNode): boolean {
  if (node.path.toLowerCase().includes(filter)) return true;
  return node.dir && [...filePaths(node)].some((p) => p.toLowerCase().includes(filter));
}

function packedLabel(node: TreeNode): string {
  const packed = node.entry?.packed;
  return !node.dir && packed != null && node.size > 0 && packed < node.size
    ? `${Math.round((1 - packed / node.size) * 100)}%`
    : "";
}

function createRow(node: TreeNode, depth: number, open: boolean): HTMLElement {
  const twisty = node.dir ? (open ? "▾" : "▸") : "";
  const row = el(
    "div",
    {
      class: "arc-row" + (selected.has(node.path) ? " sel" : "") + (node.entry?.special ? " special" : ""),
      "data-path": node.path,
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
  row.addEventListener("click", (ev) => onRowClick(node, ev));
  row.addEventListener("dblclick", () => {
    if (!node.dir && !node.entry?.special) vscode.postMessage({ type: "openEntry", path: node.path });
  });
  return row;
}

function collectRows(node: TreeNode, depth: number, rows: HTMLElement[]): void {
  for (const child of sortedChildren(node)) {
    if (filter && !matchesFilter(child)) continue;
    const open = !!filter || expanded.has(child.path); // filtering expands everything
    rows.push(createRow(child, depth, open));
    if (child.dir && open) collectRows(child, depth + 1, rows);
  }
}

function renderList(): void {
  if (!root) return;
  const rows: HTMLElement[] = [];
  collectRows(root, 0, rows);
  const head = el(
    "div",
    { class: "arc-row arc-head" },
    el("span", { class: "name" }, "Name"),
    el("span", { class: "size" }, "Size"),
    el("span", { class: "packed" }, "Saved"),
    el("span", { class: "date" }, "Modified"),
  );
  listEl.replaceChildren(
    head,
    ...(rows.length
      ? rows
      : [el("div", { class: "muted", style: { padding: "12px" } }, filter ? "No matches." : "This archive is empty.")]),
  );
  extractSelectedBtn.disabled = selected.size === 0;
}

function onRowClick(node: TreeNode, ev: MouseEvent): void {
  if (ev.ctrlKey || ev.metaKey) {
    if (selected.has(node.path)) selected.delete(node.path);
    else selected.add(node.path);
  } else {
    selected = new Set([node.path]);
    if (node.dir) {
      if (expanded.has(node.path)) expanded.delete(node.path);
      else expanded.add(node.path);
      saveState({ open: [...expanded] });
    }
  }
  previewPath = node.path;
  renderList();
  if (node.dir) showFolder(node);
  else requestEntry(node);
}

// ---------------------------------------------------------------- preview

function showFolder(node: TreeNode): void {
  previewEl.replaceChildren(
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
  previewEl.replaceChildren(el("div", { class: "loading" }, "Loading…"));
  vscode.postMessage({ type: "entry", path: node.path });
}

/** Host reply to an "entry" request. Ignored if the selection moved on. */
function showEntry(msg: any): void {
  if (msg.path !== previewPath) return;
  const path = String(msg.path);
  const name = path.split("/").pop() || path;
  const head = el(
    "div",
    { class: "pv-head" },
    el("strong", { title: path }, name),
    el("span", { class: "muted" }, formatSize(Number(msg.size))),
    msg.note ? el("span", { class: "muted" }, String(msg.note)) : null,
    msg.view !== "none"
      ? button("Open", "Open this file in an editor tab", () => vscode.postMessage({ type: "openEntry", path }))
      : null,
  );
  let body: HTMLElement;
  if (msg.view === "image") {
    const url = URL.createObjectURL(new Blob([msg.bytes], { type: String(msg.mime) }));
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
  } else {
    body = el("div");
  }
  previewEl.replaceChildren(head, body);
}

// ---------------------------------------------------------------- archive

/** Host message "archive": (re)build the whole UI. */
function showArchive(msg: any): void {
  entries = msg.entries;
  root = buildTree(entries);
  const state = getState();
  expanded = new Set(state.open ?? []);
  if (!state.open && root.children.size === 1) {
    // Single top-level folder: open it by default.
    const only = [...root.children.values()][0];
    if (only.dir) expanded.add(only.path);
  }
  filter = (state.filter ?? "").toLowerCase();
  filterInput.value = state.filter ?? "";

  const files = entries.filter((e) => !e.dir).length;
  const total = entries.reduce((sum, e) => sum + (e.dir ? 0 : e.size), 0);
  summaryEl.textContent = `${String(msg.format).toUpperCase()} · ${files} file${files === 1 ? "" : "s"} · ${formatSize(total)}`;

  const { bar, left, right } = toolbar(String(msg.name));
  left.append(summaryEl);
  right.append(
    filterInput,
    extractSelectedBtn,
    button("Extract all…", "Extract everything to a folder", () => vscode.postMessage({ type: "extract" })),
  );
  previewEl.replaceChildren(
    el("div", { class: "muted", style: { padding: "12px" } }, "Select a file to preview it. Double-click to open it in a tab."),
  );
  app().replaceChildren(bar, el("div", { class: "row" }, el("div", { class: "content" }, listEl), previewEl));
  selected.clear();
  renderList();
}

let filterTimer: number | undefined;
filterInput.addEventListener("input", () => {
  clearTimeout(filterTimer);
  filterTimer = window.setTimeout(() => {
    filter = filterInput.value.trim().toLowerCase();
    saveState({ filter: filterInput.value.trim() });
    renderList();
  }, 120);
});

// The host sends "archive" / "entry" instead of "load".
onLoad(
  () => {},
  (msg) => {
    if (msg.type === "archive") showArchive(msg);
    else if (msg.type === "entry") showEntry(msg);
  },
);
