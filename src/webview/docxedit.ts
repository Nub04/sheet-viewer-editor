// "Edit text" panel for the Word preview. Each paragraph is a row. The changed
// rows go to the host, which rewrites only the changed characters and keeps
// the formatting of the rest. The panel stays open until the host confirms the
// save, so a refused save leaves the user's edits in place to read.
//
// A long document has thousands of paragraphs, so a row shows its text in a
// plain block and becomes a textarea only when it is focused. Rows off screen
// are not laid out (content-visibility in docx.css).
//
// What the user typed is kept until it is saved or discarded: closing the
// panel keeps it, and it is stored in the webview state so a tab switch (which
// reloads the page) does not lose it either.
import type { Paragraph } from "../docx/edit";
import { carryDraft, contextIsUnique, readDraft, settlePosted, typedEdit, type Draft, type PostedSave, type TypedEdit } from "../docx/draft";
import { el, getState, saveState, vscode } from "./common";

export interface TextEditor {
  /** Ask the host for the paragraphs; the panel opens when they arrive. */
  open(): void;
}

const NOTE =
  "Each box is one paragraph. Only the characters you change are rewritten. Formatting is kept everywhere else, including bold, italic and links. Where the change starts, the new text takes the formatting of the text before it. An edit may not span a picture, equation, footnote mark, comment, bookmark or tracked deletion, so edit each side separately. Boxes marked read-only cannot be edited safely, and the reason is shown. Closing the panel keeps what you typed until you save or discard it. Edits are written straight to the file, and the last save can be undone.";

/** Key of the draft in the webview state. */
const DRAFT_KEY = "docxDraft";

interface Row {
  p: Paragraph;
  value: string;
  /** The row element. */
  el: HTMLElement;
  /** The text block, or the textarea once the row has been focused. */
  box: HTMLElement;
}

/** Installs the panel once (the page is loaded once) and returns the opener for the toolbar button. */
export function installTextEditor(): TextEditor {
  const panel = el("div", { id: "dx-panel" });
  const find = el("input", { id: "dx-find", placeholder: "Filter…" });
  const status = el("span", { id: "dx-status", role: "status" });
  const discard = el("button", { id: "dx-discard", title: "Throw away everything typed since the last save" }, "Discard changes");
  const close = el("button", { id: "dx-close", title: "Close the panel. What you typed is kept." }, "Close");
  const save = el("button", { id: "dx-save", class: "primary" }, "Save to file");
  const warning = el("div", { id: "dx-warn", role: "alert" });
  const stray = el("div", { id: "dx-stray" });
  const list = el("div", { id: "dx-list" });
  panel.append(
    el("div", { id: "dx-head" }, el("b", null, "Edit text"), find, status, discard, close, save),
    el("div", { id: "dx-note" }, NOTE),
    warning,
    stray,
    list,
  );
  document.body.append(panel);

  let paras: Paragraph[] = [];
  let rows: Row[] = [];
  // Digest of the file bytes the paragraphs were listed from. The host refuses to save over a different file.
  let listedDigest = "";
  // Typed edits that could not be matched to a paragraph after the file changed. Shown, never saved.
  let unplaced: TypedEdit[] = [];
  // The save waiting for its reply. The rows are read-only meanwhile, so nothing typed can be lost when it lands.
  let posted: PostedSave | undefined;
  // Whether each changed row's context was unique in the listing, worked out once per row.
  let uniqueContext = new Map<number, boolean>();

  const changedRows = () => rows.filter((r) => !r.p.lock && r.value !== r.p.text);

  function setStatus(text: string, isError = false): void {
    status.textContent = text;
    status.classList.toggle("error", isError);
  }

  // ---- The draft in the webview state --------------------------------------

  function isUnique(i: number): boolean {
    let unique = uniqueContext.get(i);
    if (unique === undefined) uniqueContext.set(i, (unique = contextIsUnique(paras, i)));
    return unique;
  }

  function currentDraft(): Draft | undefined {
    const edits = changedRows().map((r) => typedEdit(paras, r.p.i, r.value, isUnique(r.p.i)));
    if (edits.length === 0 && unplaced.length === 0) return undefined;
    return { digest: listedDigest, edits, stray: unplaced, ...(posted ? { posted } : {}) };
  }

  let persistTimer: number | undefined;
  function persistNow(): void {
    clearTimeout(persistTimer);
    persistTimer = undefined;
    saveState({ [DRAFT_KEY]: currentDraft() });
  }
  function persistSoon(): void {
    clearTimeout(persistTimer);
    persistTimer = window.setTimeout(persistNow, 300);
  }

  // ---- Rows ----------------------------------------------------------------

  function markChanged(row: Row): void {
    row.box.classList.toggle("changed", row.value !== row.p.text);
  }

  function textBlock(row: Row): HTMLElement {
    const block = el("div", { class: "dx-text", "data-i": row.p.i });
    block.textContent = row.value;
    if (!row.p.lock) block.tabIndex = 0;
    return block;
  }

  function buildRow(p: Paragraph, value: string): Row {
    const row = { p, value } as Row;
    row.box = textBlock(row);
    markChanged(row);
    const main = el("div", { class: "dx-main" }, row.box);
    if (p.lock) main.append(el("div", { class: "dx-lock" }, `Read only, because ${p.reason ?? "it cannot be edited safely"}`));
    const label = p.style || "Normal";
    row.el = el("div", { class: p.lock ? "dx-row locked" : "dx-row" }, el("div", { class: "dx-tag", title: label }, label), main);
    return row;
  }

  const growToFit = (ta: HTMLTextAreaElement) => {
    ta.style.height = "auto";
    ta.style.height = `${ta.scrollHeight + ta.offsetHeight - ta.clientHeight}px`;
  };

  /** Turn a row's text block into a textarea, with the caret at `caret`. */
  function activate(row: Row, caret: number): void {
    if (row.p.lock || posted || row.box instanceof HTMLTextAreaElement) return;
    const block = row.box;
    const ta = document.createElement("textarea");
    ta.value = row.value;
    ta.dataset.i = String(row.p.i);
    ta.rows = 1; // so growToFit measures the text, not the default two rows
    ta.style.height = `${block.offsetHeight}px`;
    block.replaceWith(ta);
    row.box = ta;
    markChanged(row);
    ta.addEventListener("input", () => {
      row.value = ta.value;
      markChanged(row);
      growToFit(ta);
      persistSoon();
    });
    ta.focus();
    ta.setSelectionRange(caret, caret);
    growToFit(ta);
  }

  /** Character offset under the mouse inside a text block, or its end. */
  function caretAt(block: HTMLElement, x: number, y: number): number {
    const length = block.textContent?.length ?? 0;
    const range = document.caretRangeFromPoint?.(x, y);
    if (!range || range.startContainer.parentNode !== block) return length;
    return Math.min(range.startOffset, length);
  }

  const rowOf = (target: EventTarget | null): Row | undefined => {
    const block = (target as Element | null)?.closest?.(".dx-text") as HTMLElement | null;
    return block ? rows[Number(block.dataset.i)] : undefined;
  };

  list.addEventListener("mousedown", (ev) => {
    const row = rowOf(ev.target);
    if (!row || row.p.lock || ev.button !== 0) return;
    ev.preventDefault(); // the textarea takes the focus instead of the block
    activate(row, caretAt(row.box, ev.clientX, ev.clientY));
  });
  list.addEventListener("focusin", (ev) => {
    const row = rowOf(ev.target);
    if (row) activate(row, row.value.length);
  });

  function renderRows(placed: Map<number, string>): void {
    rows = paras.map((p) => buildRow(p, placed.get(p.i) ?? p.text));
    const fragment = document.createDocumentFragment();
    for (const row of rows) fragment.append(row.el);
    list.replaceChildren(fragment);
    find.value = "";
  }

  function renderStray(): void {
    stray.replaceChildren();
    stray.classList.toggle("open", unplaced.length > 0);
    if (unplaced.length === 0) return;
    const dismiss = el("button", null, "Dismiss");
    dismiss.addEventListener("click", () => {
      unplaced = [];
      renderStray();
      persistNow();
    });
    stray.append(
      el(
        "div",
        { class: "dx-stray-head" },
        el(
          "span",
          null,
          "The file changed, and these edits could not be matched to a paragraph, so they will not be saved. Copy them where they belong:",
        ),
        dismiss,
      ),
    );
    for (const edit of unplaced) {
      const ta = el("textarea", { readonly: true, rows: 2 });
      ta.value = edit.value;
      stray.append(el("div", { class: "dx-stray-item" }, el("div", { class: "dx-lock" }, `Typed over: “${clip(edit.orig)}”`), ta));
    }
  }

  // ---- Messages from the host -----------------------------------------------

  interface Listing {
    paras: Paragraph[];
    digest: string;
    warning?: string;
    error?: string;
  }

  /**
   * Rebuild the list from the host. Typed text (from the open panel, or from
   * the stored draft after a page reload) is put back where its paragraph can be found again.
   */
  function showParagraphs(msg: Listing): void {
    const wasOpen = panel.classList.contains("open");
    const stored = rows.length > 0 ? currentDraft() : readDraft(getState()[DRAFT_KEY]);
    // After a reload during a save, edits that the save already wrote are not carried again.
    const pending = stored && !posted && msg.error === undefined ? settlePosted(stored, msg.paras, msg.digest) : stored;
    panel.classList.add("open");
    if (msg.error !== undefined) {
      // A failed listing never throws typed text away: the old rows stay.
      if (rows.length === 0) {
        list.replaceChildren();
        if (pending) unplaced = [...pending.edits, ...pending.stray];
        renderStray();
      }
      setStatus(msg.error, true);
      return;
    }
    const carried = pending ? carryDraft(pending, msg.paras, msg.digest) : { placed: new Map<number, string>(), unplaced: [] };
    paras = msg.paras;
    listedDigest = msg.digest;
    uniqueContext = new Map();
    unplaced = carried.unplaced;
    renderRows(carried.placed);
    renderStray();
    warning.textContent = msg.warning ?? "";
    warning.classList.toggle("open", !!msg.warning);
    const kept = carried.placed.size;
    setStatus(!wasOpen && kept > 0 ? `Your ${kept} unsaved ${kept === 1 ? "edit is" : "edits are"} still here.` : "");
    persistNow();
  }

  // Result of a save. Success closes the panel; a refusal keeps it open with the reason.
  function finishSave(result: { ok: boolean; message?: string }): void {
    if (!posted) return; // no save is waiting (a reply from before a reload)
    setSaving(undefined);
    if (!result.ok) {
      persistNow();
      setStatus(result.message ?? "The save failed.", true);
      return;
    }
    // The list is out of date now; the next open lists the file again.
    rows = [];
    paras = [];
    list.replaceChildren();
    persistNow();
    setStatus("");
    panel.classList.remove("open");
  }

  /** Starts or ends a pending save. While one is pending, the rows are read-only and Save and Discard are off. */
  function setSaving(pending: PostedSave | undefined): void {
    posted = pending;
    save.disabled = discard.disabled = !!posted;
    for (const row of rows) if (row.box instanceof HTMLTextAreaElement) row.box.readOnly = !!posted;
  }

  function saveEdits(): void {
    if (posted) return;
    const edits: Record<string, string> = {};
    for (const row of changedRows()) edits[row.p.i] = row.value;
    if (Object.keys(edits).length === 0) {
      closePanel();
      return;
    }
    setSaving({ digest: listedDigest, edits });
    setStatus("Saving…");
    persistNow();
    vscode.postMessage({ type: "docxSave", edits, digest: listedDigest });
  }

  function closePanel(): void {
    persistNow();
    panel.classList.remove("open");
  }

  function discardChanges(): void {
    if (posted) return;
    unplaced = [];
    renderRows(new Map());
    renderStray();
    persistNow();
    setStatus("Your changes were discarded.");
  }

  close.addEventListener("click", closePanel);
  discard.addEventListener("click", discardChanges);
  save.addEventListener("click", saveEdits);
  panel.addEventListener("keydown", (ev) => {
    if (ev.key === "Escape") closePanel();
  });
  // The page can be unloaded at any time (a tab switch); keep the latest keystrokes.
  // A switch to another tab first takes the focus away or hides the page, so flush then too.
  const flush = () => {
    if (persistTimer !== undefined) persistNow();
  };
  window.addEventListener("pagehide", flush);
  window.addEventListener("blur", flush);
  document.addEventListener("visibilitychange", () => {
    if (document.visibilityState === "hidden") flush();
  });

  // Filter rows by their current text.
  find.addEventListener("input", () => {
    const q = find.value.toLowerCase();
    for (const row of rows) row.el.classList.toggle("hide", !!q && !row.value.toLowerCase().includes(q));
  });

  window.addEventListener("message", (ev) => {
    const msg = ev.data;
    if (msg?.type === "docxParas") {
      showParagraphs({
        paras: Array.isArray(msg.paras) ? msg.paras : [],
        digest: String(msg.digest ?? ""),
        warning: typeof msg.warning === "string" ? msg.warning : undefined,
        error: msg.error === undefined ? undefined : String(msg.error),
      });
    } else if (msg?.type === "docxSaved") finishSave(msg);
  });

  return {
    open() {
      vscode.postMessage({ type: "docxParas" });
    },
  };
}

const clip = (text: string) => (text.length > 80 ? `${text.slice(0, 77)}…` : text || "(empty paragraph)");
