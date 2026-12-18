// A very small DOM for running webview scripts in Node: elements, text, events
// with capture and bubbling, focus, and simple selectors ("td[data-row]",
// "th.colhead", 'td[data-row="1"][data-col="2"]'). Only what the tests need.

class FakeNode {
  constructor() {
    this.parentNode = null;
    this.childNodes = [];
  }
  get textContent() {
    return this.childNodes.map((c) => c.textContent).join("");
  }
  set textContent(value) {
    this.replaceChildren(String(value));
  }
}

class FakeText extends FakeNode {
  constructor(text) {
    super();
    this.text = text;
  }
  get textContent() {
    return this.text;
  }
  set textContent(value) {
    this.text = String(value);
  }
}

function camel(name) {
  return name.replace(/-([a-z])/g, (_, ch) => ch.toUpperCase());
}

/** Parse one compound selector: tag, .class and [attr] / [attr="value"] parts. */
function parseSelector(selector) {
  const out = { tag: undefined, classes: [], attrs: [] };
  const re = /^([a-zA-Z][\w-]*)|\.([\w-]+)|\[([\w-]+)(?:="([^"]*)")?\]/g;
  let m;
  while ((m = re.exec(selector))) {
    if (m[1]) out.tag = m[1].toUpperCase();
    else if (m[2]) out.classes.push(m[2]);
    else out.attrs.push([m[3], m[4]]);
  }
  return out;
}

class FakeElement extends FakeNode {
  constructor(doc, tag) {
    super();
    this.ownerDocument = doc;
    this.tagName = tag.toUpperCase();
    this.attributes = new Map();
    this.listeners = [];
    this.style = {};
    this.dataset = {};
    this.className = "";
    this.value = "";
    this.disabled = false;
    this.scrollTop = 0;
    this.scrollLeft = 0;
    this.clientWidth = 800;
    this.clientHeight = 600;
    const el = this;
    this.classList = {
      contains: (c) => el.className.split(/\s+/).includes(c),
      add: (...cs) => cs.forEach((c) => el.classList.contains(c) || (el.className = `${el.className} ${c}`.trim())),
      remove: (...cs) => (el.className = el.className.split(/\s+/).filter((x) => !cs.includes(x)).join(" ")),
      toggle: (c, force) => {
        const on = force === undefined ? !el.classList.contains(c) : force;
        on ? el.classList.add(c) : el.classList.remove(c);
        return on;
      },
    };
  }
  setAttribute(name, value) {
    this.attributes.set(name, String(value));
    if (name.startsWith("data-")) this.dataset[camel(name.slice(5))] = String(value);
    if (name === "id") this.id = String(value);
  }
  getAttribute(name) {
    if (name.startsWith("data-")) return this.dataset[camel(name.slice(5))] ?? null;
    return this.attributes.get(name) ?? null;
  }
  set innerHTML(value) {
    if (value !== "") throw new Error("the fake DOM only clears innerHTML");
    this.replaceChildren();
  }
  get innerHTML() {
    return "";
  }
  append(...nodes) {
    for (let node of nodes) {
      if (!(node instanceof FakeNode)) node = new FakeText(String(node));
      if (node.parentNode) node.parentNode.childNodes.splice(node.parentNode.childNodes.indexOf(node), 1);
      node.parentNode = this;
      this.childNodes.push(node);
    }
  }
  appendChild(node) {
    this.append(node);
    return node;
  }
  replaceChildren(...nodes) {
    for (const c of this.childNodes) c.parentNode = null;
    this.childNodes = [];
    this.append(...nodes);
  }
  remove() {
    if (this.parentNode) this.parentNode.childNodes.splice(this.parentNode.childNodes.indexOf(this), 1);
    this.parentNode = null;
  }
  get children() {
    return this.childNodes.filter((c) => c instanceof FakeElement);
  }
  matches(selector) {
    return selector.split(",").some((part) => {
      const s = parseSelector(part.trim());
      if (s.tag && s.tag !== this.tagName) return false;
      if (!s.classes.every((c) => this.classList.contains(c))) return false;
      return s.attrs.every(([name, value]) => {
        const v = this.getAttribute(name);
        return value === undefined ? v !== null : v === value;
      });
    });
  }
  closest(selector) {
    for (let n = this; n instanceof FakeElement; n = n.parentNode) if (n.matches(selector)) return n;
    return null;
  }
  querySelectorAll(selector) {
    const out = [];
    const walk = (n) => {
      for (const c of n.children) {
        if (c.matches(selector)) out.push(c);
        walk(c);
      }
    };
    walk(this);
    return out;
  }
  querySelector(selector) {
    return this.querySelectorAll(selector)[0] ?? null;
  }
  addEventListener(type, fn, options) {
    const capture = options === true || !!(options && options.capture);
    const signal = options && typeof options === "object" ? options.signal : undefined;
    if (signal?.aborted) return;
    const entry = { type, fn, capture };
    this.listeners.push(entry);
    signal?.addEventListener("abort", () => this.listeners.splice(this.listeners.indexOf(entry), 1));
  }
  removeEventListener(type, fn) {
    this.listeners = this.listeners.filter((l) => l.type !== type || l.fn !== fn);
  }
  focus() {
    this.ownerDocument.setFocus(this);
  }
  blur() {
    if (this.ownerDocument.activeElement === this) this.ownerDocument.setFocus(this.ownerDocument.body);
  }
  select() {}
  setSelectionRange() {}
  getBoundingClientRect() {
    return { top: 0, left: 0, right: this.clientWidth, bottom: this.clientHeight, width: this.clientWidth, height: this.clientHeight };
  }
  getContext() {
    return { font: "", measureText: (t) => ({ width: String(t).length * 7 }) };
  }
}

/** Fire `type` at `target`: capture listeners from the top down, then bubbling ones from the target up. */
function fire(target, type, init = {}) {
  const path = [];
  for (let n = target; n; n = n.parentNode) path.push(n);
  const ev = {
    type,
    target,
    defaultPrevented: false,
    stopped: false,
    preventDefault() {
      this.defaultPrevented = true;
    },
    stopPropagation() {
      this.stopped = true;
    },
    ...init,
  };
  const call = (node, capture) => {
    for (const l of [...node.listeners]) if (l.type === type && l.capture === capture) l.fn.call(node, ev);
  };
  for (let i = path.length - 1; i >= 0 && !ev.stopped; i--) call(path[i], true);
  // focus and blur do not bubble.
  const bubbles = type !== "focus" && type !== "blur";
  for (let i = 0; i < path.length && !ev.stopped; i++) {
    if (i > 0 && !bubbles) break;
    call(path[i], false);
  }
  return ev;
}

/**
 * Install a fresh DOM as globals. `ids` are elements created up front and
 * reachable through getElementById (#app always exists).
 * Returns { document, window, posted, state, fire, flush }.
 */
function installDom({ ids = [], tags = {}, state } = {}) {
  const doc = {
    listeners: [],
    activeElement: null,
    createElement: (tag) => new FakeElement(doc, tag),
    createTextNode: (t) => new FakeText(t),
    getElementById: (id) => doc.documentElement.querySelectorAll("*").find((e) => e.id === id) ?? (doc.documentElement.id === id ? doc.documentElement : null),
    querySelector: (s) => doc.documentElement.querySelector(s),
    querySelectorAll: (s) => doc.documentElement.querySelectorAll(s),
    addEventListener: (...a) => FakeElement.prototype.addEventListener.apply(doc, a),
    removeEventListener: (...a) => FakeElement.prototype.removeEventListener.apply(doc, a),
    setFocus(el) {
      const prev = doc.activeElement;
      if (prev === el) return;
      doc.activeElement = el;
      if (prev && prev !== doc.body) fire(prev, "blur");
      if (el && el !== doc.body) fire(el, "focus");
    },
  };
  // "*" matches every element in parseSelector's eyes (no tag, class or attribute).
  doc.documentElement = new FakeElement(doc, "html");
  doc.documentElement.parentNode = doc;
  doc.body = new FakeElement(doc, "body");
  doc.documentElement.append(doc.body);
  doc.body.parentNode = doc.documentElement;
  doc.activeElement = doc.body;
  for (const id of ["app", ...ids]) {
    const el = new FakeElement(doc, tags[id] || "div");
    el.setAttribute("id", id);
    doc.body.append(el);
  }

  const win = {
    listeners: [],
    addEventListener: (...a) => FakeElement.prototype.addEventListener.apply(win, a),
    removeEventListener: (...a) => FakeElement.prototype.removeEventListener.apply(win, a),
    setTimeout: (...a) => setTimeout(...a),
    clearTimeout: (...a) => clearTimeout(...a),
  };
  const posted = [];
  const store = { value: state };
  Object.assign(globalThis, {
    document: doc,
    window: win,
    Node: FakeNode,
    HTMLElement: FakeElement,
    ResizeObserver: class {
      observe() {}
      disconnect() {}
    },
    getComputedStyle: () => ({ fontSize: "13px", fontFamily: "sans-serif", font: "13px sans-serif", getPropertyValue: () => "" }),
    requestAnimationFrame: (fn) => setTimeout(fn, 0),
    acquireVsCodeApi: () => ({
      postMessage: (m) => posted.push(m),
      getState: () => store.value,
      setState: (v) => (store.value = v),
    }),
  });
  return {
    document: doc,
    window: win,
    posted,
    store,
    fire,
    /** Deliver a host message to the page's "message" listeners and let async work settle. */
    async message(data) {
      for (const l of [...win.listeners]) if (l.type === "message") await l.fn({ data });
      await flush();
    },
  };
}

/** Let pending promise callbacks and zero-delay timers run. */
async function flush() {
  for (let i = 0; i < 5; i++) await new Promise((resolve) => setTimeout(resolve, 0));
}

module.exports = { installDom, flush, FakeElement };
