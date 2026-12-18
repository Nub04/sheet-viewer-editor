"use strict";
// The Word "Edit text" panel (src/webview/docxedit.ts) on a small fake DOM:
// rows are read-only while a save is pending, a save that lands while the page
// reloads is not carried again, and typed text in a repeated block is not
// moved to another copy of the block after a stale save. Only the DOM calls
// the panel makes are faked; a page reload is a fresh load of the module with
// the same stored webview state.
const test = require("node:test");
const assert = require("node:assert/strict");
const { loadTs } = require("./helpers/bundle");

// ---------------------------------------------------------------------------
// A minimal DOM.
// ---------------------------------------------------------------------------

class Node {
  constructor() {
    this.parentNode = null;
    this.childNodes = [];
    this.listeners = {};
  }
  get textContent() {
    return this.childNodes.map((c) => c.textContent).join("");
  }
  set textContent(value) {
    this.replaceChildren(String(value));
  }
  append(...nodes) {
    for (let node of nodes) {
      if (!(node instanceof Node)) node = new Text(String(node));
      if (node instanceof DocumentFragment) {
        this.append(...node.childNodes);
        node.childNodes = [];
        continue;
      }
      node.remove();
      node.parentNode = this;
      this.childNodes.push(node);
    }
  }
  replaceChildren(...nodes) {
    for (const c of this.childNodes) c.parentNode = null;
    this.childNodes = [];
    this.append(...nodes);
  }
  remove() {
    if (!this.parentNode) return;
    const siblings = this.parentNode.childNodes;
    siblings.splice(siblings.indexOf(this), 1);
    this.parentNode = null;
  }
  replaceWith(node) {
    const parent = this.parentNode;
    const at = parent.childNodes.indexOf(this);
    node.remove();
    parent.childNodes[at] = node;
    node.parentNode = parent;
    this.parentNode = null;
  }
  addEventListener(type, fn) {
    (this.listeners[type] ??= []).push(fn);
  }
  dispatch(type, props = {}) {
    const ev = { type, target: this, button: 0, preventDefault() {}, ...props };
    for (let node = this; node; node = node.parentNode) for (const fn of node.listeners[type] ?? []) fn(ev);
  }
}
class Text extends Node {
  constructor(text) {
    super();
    this.text = text;
  }
  get textContent() {
    return this.text;
  }
}
class DocumentFragment extends Node {}
class ClassList {
  constructor() {
    this.set = new Set();
  }
  add(c) {
    this.set.add(c);
  }
  remove(c) {
    this.set.delete(c);
  }
  contains(c) {
    return this.set.has(c);
  }
  toggle(c, on = !this.set.has(c)) {
    if (on) this.set.add(c);
    else this.set.delete(c);
    return on;
  }
}
class Element extends Node {
  constructor(tag) {
    super();
    this.tagName = tag.toUpperCase();
    this.classList = new ClassList();
    this.dataset = {};
    this.style = {};
    this.attributes = {};
    this.disabled = false;
    this.tabIndex = -1;
    this.offsetHeight = 20;
    this.clientHeight = 20;
    this.scrollHeight = 20;
  }
  set className(value) {
    this.classList = new ClassList();
    for (const c of String(value).split(/\s+/).filter(Boolean)) this.classList.add(c);
  }
  setAttribute(name, value) {
    this.attributes[name] = value;
    if (name === "readonly") this.readOnly = true;
    if (name.startsWith("data-")) this.dataset[name.slice(5)] = value;
  }
  closest(selector) {
    const cls = selector.replace(/^\./, "");
    for (let node = this; node; node = node.parentNode) if (node.classList?.contains(cls)) return node;
    return null;
  }
  focus() {
    document.activeElement = this;
  }
}
class HTMLTextAreaElement extends Element {
  constructor() {
    super("textarea");
    this.value = "";
    this.readOnly = false;
  }
  setSelectionRange() {}
  /** Types `text` at the end, as a user would, unless the box is read-only. */
  type(text) {
    if (this.readOnly || this.disabled) return;
    this.value += text;
    this.dispatch("input");
  }
}

function installDom(state) {
  const windowListeners = {};
  global.Node = Node;
  global.HTMLTextAreaElement = HTMLTextAreaElement;
  global.document = {
    body: new Element("body"),
    visibilityState: "visible",
    createElement: (tag) => (tag === "textarea" ? new HTMLTextAreaElement() : new Element(tag)),
    createDocumentFragment: () => new DocumentFragment(),
    getElementById: () => null,
    addEventListener() {},
  };
  global.window = {
    setTimeout: (fn, ms) => setTimeout(fn, ms),
    addEventListener: (type, fn) => (windowListeners[type] ??= []).push(fn),
  };
  const posted = [];
  global.acquireVsCodeApi = () => ({
    postMessage: (m) => posted.push(JSON.parse(JSON.stringify(m))),
    getState: () => (state.value === undefined ? undefined : JSON.parse(state.value)),
    setState: (s) => (state.value = JSON.stringify(s)),
  });
  const deliver = (data) => (windowListeners.message ?? []).forEach((fn) => fn({ data }));
  return { posted, deliver };
}

/** Loads the panel on a fresh page that shares `state` (the webview state survives a reload). */
function loadPage(state) {
  const { posted, deliver } = installDom(state);
  const { installTextEditor } = loadTs("src/webview/docxedit.ts");
  const editor = installTextEditor();
  const find = (pred) => {
    const walk = (node) => {
      if (pred(node)) return node;
      for (const c of node.childNodes) {
        const hit = walk(c);
        if (hit) return hit;
      }
      return undefined;
    };
    return walk(document.body);
  };
  const byId = (id) => find((n) => n.attributes?.id === id);
  const page = {
    posted,
    deliver,
    open(paras, digest) {
      editor.open();
      deliver({ type: "docxParas", paras: paras.map((text, i) => ({ i, text, style: "", lock: false })), digest });
    },
    /** The row boxes: [text, is a textarea, read-only, marked changed]. */
    rows() {
      const list = byId("dx-list");
      return list.childNodes.map((row) => {
        const box = row.childNodes[1].childNodes[0];
        const isTa = box instanceof HTMLTextAreaElement;
        return [isTa ? box.value : box.textContent, isTa, !!box.readOnly, box.classList.contains("changed")];
      });
    },
    /** Focus row `i` (as a click does) and type at its end. */
    typeInto(i, text) {
      const list = byId("dx-list");
      const box = list.childNodes[i].childNodes[1].childNodes[0];
      box.dispatch("focusin");
      const now = list.childNodes[i].childNodes[1].childNodes[0];
      if (now instanceof HTMLTextAreaElement) now.type(text);
    },
    click: (id) => byId(id).dispatch("click"),
    button: (id) => byId(id),
    isOpen: () => byId("dx-panel").classList.contains("open"),
    strayShown: () => byId("dx-stray").classList.contains("open"),
    status: () => byId("dx-status").textContent,
    saves: () => posted.filter((m) => m.type === "docxSave"),
    draft: () => (state.value === undefined ? undefined : JSON.parse(state.value).docxDraft),
  };
  return page;
}

const SIGNATURES = ["Signed:", "", "Date:", "Signed:", "", "Date:"];

test("rows are read-only while a save is pending, so nothing typed then is lost when it lands", () => {
  const state = {};
  const page = loadPage(state);
  page.open(["First paragraph", "Second paragraph"], "d1");
  page.typeInto(0, " (A)");
  page.click("dx-save");
  assert.deepEqual(page.saves().map((s) => s.edits), [{ 0: "First paragraph (A)" }]);
  // The open box is read-only, another row does not open, and Save and Discard are off.
  assert.deepEqual(page.rows()[0].slice(0, 3), ["First paragraph (A)", true, true]);
  page.typeInto(1, " typed while saving (B)");
  assert.deepEqual(page.rows()[1].slice(0, 2), ["Second paragraph", false]);
  assert.equal(page.button("dx-save").disabled, true);
  assert.equal(page.button("dx-discard").disabled, true);
  page.deliver({ type: "docxSaved", ok: true });
  assert.equal(page.isOpen(), false);
  assert.equal(page.draft(), undefined);
});

test("a refused save makes the rows editable again and keeps the typed text", () => {
  const state = {};
  const page = loadPage(state);
  page.open(["Alpha", "Beta"], "d1");
  page.typeInto(0, " one");
  page.click("dx-save");
  page.deliver({ type: "docxSaved", ok: false, message: "EBUSY. The file was not changed." });
  assert.deepEqual(page.rows()[0], ["Alpha one", true, false, true]);
  assert.equal(page.button("dx-save").disabled, false);
  page.typeInto(0, "!");
  assert.equal(page.rows()[0][0], "Alpha one!");
  assert.equal(page.draft().posted, undefined);
});

test("a save that lands while the page reloads (a tab switch) is not carried again", () => {
  const state = {};
  const first = loadPage(state);
  first.open(SIGNATURES, "d1");
  first.typeInto(1, "John Smith");
  first.click("dx-save");
  assert.ok(first.draft().posted, "the posted save is in the stored draft");
  // The tab is switched before docxSaved arrives; the save landed.
  const page = loadPage(state);
  page.open(["Signed:", "John Smith", "Date:", "Signed:", "", "Date:"], "d2");
  assert.deepEqual(
    page.rows().map((r) => [r[0], r[3]]),
    [["Signed:", false], ["John Smith", false], ["Date:", false], ["Signed:", false], ["", false], ["Date:", false]],
  );
  assert.equal(page.strayShown(), false);
  // The late reply from the old page's save is ignored, and Save has nothing to send.
  page.deliver({ type: "docxSaved", ok: true });
  assert.equal(page.isOpen(), true);
  page.click("dx-save");
  assert.deepEqual(page.saves(), []);
});

test("after a stale save in a repeated block, the typed text is shown to copy, not moved to the other block", () => {
  const state = {};
  const page = loadPage(state);
  page.open(SIGNATURES, "d1");
  page.typeInto(1, "John Smith");
  page.click("dx-save");
  // A colleague filled the first block: the host re-lists, then reports the save as stale.
  page.deliver({
    type: "docxParas",
    paras: ["Signed:", "Jane Doe", "Date:", "Signed:", "", "Date:"].map((text, i) => ({ i, text, style: "", lock: false })),
    digest: "d2",
  });
  page.deliver({ type: "docxSaved", ok: false, message: "The file changed on disk after its text was listed, so nothing was saved." });
  assert.deepEqual(
    page.rows().map((r) => [r[0], r[3]]),
    [["Signed:", false], ["Jane Doe", false], ["Date:", false], ["Signed:", false], ["", false], ["Date:", false]],
  );
  assert.equal(page.strayShown(), true);
  page.saves().length = 0;
  page.posted.length = 0;
  page.click("dx-save");
  assert.deepEqual(page.saves(), [], "nothing is written into the second signature block");
});
