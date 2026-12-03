// "Edit text" panel for the Word preview. Each paragraph is a box. The changed
// boxes go to the host, which rewrites only the changed characters and keeps
// the formatting of the rest. The panel stays open until the host confirms the
// save, so a refused save leaves the user's edits in place to read.
import type { Paragraph } from "../docx/edit";
import { el, vscode } from "./common";

export interface TextEditor {
  /** Ask the host for the paragraphs; the panel opens when they arrive. */
  open(): void;
}

const NOTE =
  "Each box is one paragraph. Only the characters you change are rewritten. Formatting is kept everywhere else, including bold, italic and links. Where the change starts, the new text takes the formatting of the text before it. Pictures, footnote marks, tracked deletions and fields are not changed by an edit that spans them, so edit each side separately. Boxes marked read-only cannot be edited safely, and the reason is shown. Edits are written straight to the file, and the last save can be undone.";

/** Installs the panel once (the page is loaded once) and returns the opener for the toolbar button. */
export function installTextEditor(): TextEditor {
  const panel = el("div", { id: "dx-panel" });
  const find = el("input", { id: "dx-find", placeholder: "Filter…" });
  const status = el("span", { id: "dx-status", role: "status" });
  const cancel = el("button", { id: "dx-cancel" }, "Cancel");
  const save = el("button", { id: "dx-save", class: "primary" }, "Save to file");
  const list = el("div", { id: "dx-list" });
  panel.append(
    el("div", { id: "dx-head" }, el("b", null, "Edit text"), find, status, cancel, save),
    el("div", { id: "dx-note" }, NOTE),
    list,
  );
  document.body.append(panel);

  // Digest of the file bytes the paragraphs were listed from. The host refuses to save over a different file.
  let listedDigest = "";

  const close = () => panel.classList.remove("open");

  function setStatus(text: string, isError = false): void {
    status.textContent = text;
    status.classList.toggle("error", isError);
  }

  function saveEdits(): void {
    const edits: Record<string, string> = {};
    list.querySelectorAll<HTMLTextAreaElement>("textarea.changed").forEach((ta) => {
      edits[ta.dataset.i!] = ta.value;
    });
    if (Object.keys(edits).length === 0) {
      close();
      return;
    }
    save.disabled = true;
    setStatus("Saving…");
    vscode.postMessage({ type: "docxSave", edits, digest: listedDigest });
  }

  /** A row for one paragraph. `typed` is text the user had entered before a reload. */
  function row(p: Paragraph, typed?: string): HTMLElement {
    const ta = document.createElement("textarea");
    ta.value = typed ?? p.text;
    ta.readOnly = p.lock;
    ta.dataset.i = String(p.i);
    ta.dataset.orig = p.text;
    ta.rows = Math.max(1, Math.min(12, Math.ceil(p.text.length / 90) + (p.text.split("\n").length - 1)));
    ta.classList.toggle("changed", ta.value !== p.text);
    ta.addEventListener("input", () => ta.classList.toggle("changed", ta.value !== ta.dataset.orig));

    const main = el("div", { class: "dx-main" }, ta);
    if (p.lock) main.append(el("div", { class: "dx-lock" }, `Read only, because ${p.reason ?? "it cannot be edited safely"}`));
    const label = p.style || "Normal";
    return el("div", { class: p.lock ? "dx-row locked" : "dx-row" }, el("div", { class: "dx-tag", title: label }, label), main);
  }

  /**
   * Rebuild the list from the host. When the panel is already open (a refused
   * save reloads it), text the user typed is kept for paragraphs that did not change.
   */
  function showParagraphs(paras: Paragraph[], digest: string, error?: string): void {
    const wasOpen = panel.classList.contains("open");
    const typed = new Map<string, { original: string; value: string }>();
    if (wasOpen) {
      list.querySelectorAll<HTMLTextAreaElement>("textarea.changed").forEach((ta) => {
        typed.set(ta.dataset.i!, { original: ta.dataset.orig!, value: ta.value });
      });
    }
    listedDigest = digest;
    list.textContent = "";
    find.value = "";
    for (const p of paras) {
      const kept = typed.get(String(p.i));
      list.append(row(p, kept && kept.original === p.text ? kept.value : undefined));
    }
    setStatus(error ?? "", error !== undefined);
    panel.classList.add("open");
  }

  // Result of a save. Success closes the panel; a refusal keeps it open with the reason.
  function finishSave(result: { ok: boolean; message?: string }): void {
    save.disabled = false;
    if (result.ok) close();
    else setStatus(result.message ?? "The save failed.", true);
  }

  cancel.addEventListener("click", close);
  save.addEventListener("click", saveEdits);
  panel.addEventListener("keydown", (ev) => {
    if (ev.key === "Escape") close();
  });

  // Filter rows by their current text.
  find.addEventListener("input", () => {
    const q = find.value.toLowerCase();
    list.querySelectorAll<HTMLElement>(".dx-row").forEach((rowEl) => {
      const text = rowEl.querySelector("textarea")!.value.toLowerCase();
      rowEl.classList.toggle("hide", !!q && !text.includes(q));
    });
  });

  window.addEventListener("message", (ev) => {
    const msg = ev.data;
    if (msg?.type === "docxParas") showParagraphs((msg.paras || []) as Paragraph[], String(msg.digest ?? ""), msg.error);
    else if (msg?.type === "docxSaved") finishSave(msg);
  });

  return {
    open() {
      vscode.postMessage({ type: "docxParas" });
    },
  };
}
