// Helpers shared by every read-only preview webview.

declare function acquireVsCodeApi(): {
  postMessage(msg: unknown): void;
  getState(): any;
  setState(state: unknown): void;
};

// acquireVsCodeApi may be called only once per webview. Every preview script
// goes through this module, so it is the one place that calls it.
export const vscode = acquireVsCodeApi();

type Child = Node | string | number | null | undefined | false;
type Attrs = Record<string, unknown> | null;

/** Create an element. `onclick`-style keys become listeners, `class` sets className, `style` may be an object. */
export function el<K extends keyof HTMLElementTagNameMap>(
  tag: K,
  attrs?: Attrs,
  ...children: Child[]
): HTMLElementTagNameMap[K] {
  const node = document.createElement(tag);
  if (attrs) {
    for (const [key, value] of Object.entries(attrs)) {
      if (value == null || value === false) continue;
      if (key.startsWith("on") && typeof value === "function") {
        node.addEventListener(key.slice(2), value as EventListener);
      } else if (key === "style" && typeof value === "object") {
        Object.assign(node.style, value);
      } else if (key === "class") {
        node.className = String(value);
      } else {
        node.setAttribute(key, value === true ? "" : String(value));
      }
    }
  }
  for (const child of children) {
    if (child == null || child === false) continue;
    node.append(child instanceof Node ? child : String(child));
  }
  return node;
}

export function app(): HTMLElement {
  return document.getElementById("app")!;
}

export function showError(message: string): void {
  app().replaceChildren(
    el("div", { class: "error" }, el("strong", null, "Can't preview this file. "), message),
  );
}

export function getState(): Record<string, any> {
  return vscode.getState() || {};
}

export function saveState(patch: Record<string, unknown>): void {
  vscode.setState({ ...getState(), ...patch });
}

export interface Toolbar {
  bar: HTMLElement;
  left: HTMLElement;
  right: HTMLElement;
}

export function toolbar(title: string): Toolbar {
  const left = el("div", { class: "tb-group" });
  const right = el("div", { class: "tb-group" });
  const bar = el(
    "div",
    { class: "toolbar" },
    el("span", { class: "tb-title", title }, title),
    left,
    el("span", { class: "tb-spacer" }),
    right,
  );
  return { bar, left, right };
}

export function button(
  label: string,
  title: string,
  onclick: (ev: MouseEvent) => void,
  attrs: Record<string, unknown> = {},
): HTMLButtonElement {
  return el("button", { class: "tb-btn", title, onclick, ...attrs }, label);
}

/**
 * VS Code usually hands typed arrays to the webview intact, but some versions
 * deliver them as `{0: .., 1: ..}` or `{type: "Buffer", data: [..]}`.
 */
export function toBytes(value: unknown): Uint8Array {
  if (value instanceof Uint8Array) return value;
  if (value instanceof ArrayBuffer) return new Uint8Array(value);
  if (ArrayBuffer.isView(value)) {
    return new Uint8Array(value.buffer, value.byteOffset, value.byteLength);
  }
  const v = value as any;
  if (v && Array.isArray(v.data)) return Uint8Array.from(v.data);
  if (v && typeof v === "object") return Uint8Array.from(Object.values(v) as number[]);
  return new Uint8Array(0);
}

export interface LoadMessage {
  type: "load";
  name: string;
  ext: string;
  kind: string;
  bytes: Uint8Array;
  wasm?: Uint8Array;
  [key: string]: unknown;
}

export interface LoadOptions {
  /**
   * Gets the host's "error" messages first. Return true when the view showed
   * the error itself (for example in a banner, keeping what is on screen);
   * otherwise the whole panel is replaced by the error.
   */
  onError?: (message: string) => boolean;
}

/**
 * Wire up the message loop: `onLoad` runs for every "load" message (the file
 * is re-sent when it changes on disk), `onOther` receives everything else.
 * Errors from either end up in the panel instead of a blank page.
 */
export function onLoad(
  load: (msg: LoadMessage) => void | Promise<void>,
  onOther?: (msg: any) => void | Promise<void>,
  options: LoadOptions = {},
): void {
  window.addEventListener("message", async (ev) => {
    const msg = ev.data;
    if (!msg || typeof msg.type !== "string") return;
    if (msg.type === "error") {
      const message = String(msg.message);
      if (!options.onError?.(message)) showError(message);
      return;
    }
    try {
      if (msg.type === "load") {
        msg.bytes = toBytes(msg.bytes);
        if (msg.wasm) msg.wasm = toBytes(msg.wasm);
        await load(msg as LoadMessage);
      } else {
        await onOther?.(msg);
      }
    } catch (err) {
      console.error(err);
      showError(err instanceof Error ? err.message : String(err));
    }
  });
  vscode.postMessage({ type: "ready" });
}

/** Open http(s) links in the browser; everything else is ignored. */
export function openExternal(url: string): void {
  if (/^https?:\/\//i.test(url)) vscode.postMessage({ type: "openExternal", url });
}

export function formatBytes(n: number): string {
  if (n < 1024) return `${n} B`;
  const units = ["KB", "MB", "GB", "TB"];
  let v = n / 1024;
  let i = 0;
  while (v >= 1024 && i < units.length - 1) {
    v /= 1024;
    i++;
  }
  return `${v < 10 ? v.toFixed(1) : Math.round(v)} ${units[i]}`;
}
