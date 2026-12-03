// "Edit text" panel for the Word preview: lists every paragraph in a text box;
// changed paragraphs are sent to the host, which writes them into the file.
import { vscode } from "./common";

const CSS = `
#dx-btn{position:fixed;top:8px;right:14px;z-index:50;background:var(--vscode-button-background,#0e639c);color:var(--vscode-button-foreground,#fff);border:none;border-radius:3px;padding:4px 12px;cursor:pointer;font-size:12px}
#dx-btn:hover{background:var(--vscode-button-hoverBackground,#1177bb)}
#dx-panel{position:fixed;inset:0;z-index:60;display:none;flex-direction:column;background:var(--vscode-editor-background);color:var(--vscode-foreground);font-family:var(--vscode-font-family,sans-serif);font-size:var(--vscode-font-size,13px)}
#dx-panel.open{display:flex}
#dx-head{display:flex;align-items:center;gap:8px;padding:8px 12px;border-bottom:1px solid var(--vscode-panel-border,#3c3c3c);background:var(--vscode-editorWidget-background,#252526)}
#dx-head b{flex:1}
#dx-head button{border:none;border-radius:3px;padding:4px 12px;cursor:pointer;font-size:12px;background:var(--vscode-button-secondaryBackground,#3a3d41);color:var(--vscode-button-secondaryForeground,#fff)}
#dx-head button.primary{background:var(--vscode-button-background,#0e639c);color:var(--vscode-button-foreground,#fff)}
#dx-find{background:var(--vscode-input-background);color:var(--vscode-input-foreground);border:1px solid var(--vscode-input-border,#3c3c3c);border-radius:3px;padding:3px 6px;width:180px}
#dx-list{flex:1;overflow:auto;padding:10px 14px}
.dx-row{display:flex;gap:8px;margin-bottom:6px;align-items:flex-start}
.dx-tag{flex:0 0 110px;opacity:.55;font-size:11px;padding-top:6px;overflow:hidden;text-overflow:ellipsis;white-space:nowrap}
.dx-row textarea{flex:1;resize:vertical;min-height:28px;background:var(--vscode-input-background);color:var(--vscode-input-foreground);border:1px solid var(--vscode-input-border,#3c3c3c);border-radius:3px;padding:4px 6px;font-family:var(--vscode-editor-font-family,monospace);font-size:inherit}
.dx-row textarea.changed{border-color:var(--vscode-focusBorder,#007fd4)}
.dx-row.hide{display:none}
#dx-note{opacity:.7;padding:0 12px 8px;font-size:12px}`;

interface Paragraph {
  i: number;
  text: string;
  style: string;
  lock: boolean;
}

export function installTextEditor(): void {
  const style = document.createElement("style");
  style.textContent = CSS;
  document.head.appendChild(style);

  const btn = document.createElement("button");
  btn.id = "dx-btn";
  btn.textContent = "✎ Edit text";
  btn.title = "Edit the text of this document";
  const panel = document.createElement("div");
  panel.id = "dx-panel";
  panel.innerHTML =
    '<div id="dx-head"><b>Edit text</b><input id="dx-find" placeholder="Filter…"><button id="dx-cancel">Cancel</button><button id="dx-save" class="primary">Save to file</button></div>' +
    "<div id=\"dx-note\">Each box is one paragraph. Styles, tables, images and page layout stay as they are. Formatting inside an edited paragraph (bold or italic words) is reduced to the first run's formatting.</div><div id=\"dx-list\"></div>";
  document.body.append(btn, panel);

  btn.addEventListener("click", () => vscode.postMessage({ type: "docxParas" }));

  window.addEventListener("message", (ev) => {
    const msg = ev.data;
    if (!msg || msg.type !== "docxParas") return;
    showParagraphs(panel, (msg.paras || []) as Paragraph[]);
  });

  // Filter rows by their current text.
  panel.addEventListener("input", (ev) => {
    const target = ev.target as HTMLInputElement;
    if (target.id !== "dx-find") return;
    const q = target.value.toLowerCase();
    panel.querySelectorAll<HTMLElement>(".dx-row").forEach((row) => {
      const text = row.querySelector("textarea")!.value.toLowerCase();
      row.classList.toggle("hide", !!q && !text.includes(q));
    });
  });

  panel.addEventListener("click", (ev) => {
    const id = (ev.target as HTMLElement).id;
    if (id === "dx-cancel") panel.classList.remove("open");
    if (id === "dx-save") {
      const edits: Record<string, string> = {};
      panel.querySelectorAll<HTMLTextAreaElement>("textarea.changed").forEach((ta) => {
        edits[ta.dataset.i!] = ta.value;
      });
      if (Object.keys(edits).length) vscode.postMessage({ type: "docxSave", edits });
      panel.classList.remove("open");
    }
  });
}

function showParagraphs(panel: HTMLElement, paras: Paragraph[]): void {
  const list = panel.querySelector("#dx-list")!;
  list.textContent = "";
  for (const p of paras) {
    if (p.lock) continue;
    const row = document.createElement("div");
    row.className = "dx-row";
    const tag = document.createElement("div");
    tag.className = "dx-tag";
    tag.textContent = p.style || "Normal";
    const ta = document.createElement("textarea");
    ta.value = p.text;
    ta.dataset.i = String(p.i);
    ta.dataset.orig = p.text;
    ta.rows = Math.max(1, Math.min(12, Math.ceil(p.text.length / 90) + (p.text.split("\n").length - 1)));
    ta.addEventListener("input", () => ta.classList.toggle("changed", ta.value !== ta.dataset.orig));
    row.append(tag, ta);
    list.append(row);
  }
  panel.classList.add("open");
}
