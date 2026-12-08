// XMind preview: reads content.json (XMind 8+/Zen) or content.xml (legacy) and
// shows each sheet as an SVG mind map or as a collapsible outline.
import { unzipSync } from "../zipGuard";
import { app, button, el, getState, onLoad, saveState, toolbar } from "./common";

const SVG_NS = "http://www.w3.org/2000/svg";
const XLINK_NS = "http://www.w3.org/1999/xlink";

interface Topic {
  title: string;
  notes?: string;
  labels: string[];
  href?: string;
  children: Topic[];
  collapsed: boolean;
}

interface Sheet {
  title: string;
  root: Topic;
}

/** A topic with its computed geometry. */
interface LayoutNode {
  node: Topic;
  depth: number;
  lines: string[];
  w: number;
  h: number;
  x: number;
  y: number;
  kids: LayoutNode[];
  /** Vertical space taken by this node's whole subtree. */
  span: number;
}

// ---------- parsing ----------

/** Convert one topic object from content.json. */
function topicFromJson(t: any): Topic {
  return {
    title: t.title ?? "",
    notes: t.notes?.plain?.content,
    labels: Array.isArray(t.labels) ? t.labels.map(String) : [],
    href: typeof t.href === "string" ? t.href : undefined,
    children: (t.children?.attached ?? []).map(topicFromJson),
    collapsed: t.branch === "folded",
  };
}

function childByName(parent: Element, name: string): Element | undefined {
  return Array.from(parent.children).find((c) => c.localName === name);
}

/** Convert one <topic> element from content.xml. Only "attached" sub-topics are shown. */
function topicFromXml(t: Element): Topic {
  const children: Topic[] = [];
  const childrenEl = childByName(t, "children");
  if (childrenEl) {
    for (const group of Array.from(childrenEl.children)) {
      if (group.localName !== "topics" || (group.getAttribute("type") || "attached") !== "attached") continue;
      for (const sub of Array.from(group.children)) {
        if (sub.localName === "topic") children.push(topicFromXml(sub));
      }
    }
  }
  const labelsEl = childByName(t, "labels");
  const notesEl = childByName(t, "notes");
  return {
    title: childByName(t, "title")?.textContent ?? "",
    notes: notesEl ? (childByName(notesEl, "plain")?.textContent ?? undefined) : undefined,
    labels: labelsEl ? Array.from(labelsEl.children).map((c) => c.textContent || "") : [],
    href: t.getAttributeNS(XLINK_NS, "href") || undefined,
    children,
    collapsed: t.getAttribute("branch") === "folded",
  };
}

function parseSheets(bytes: Uint8Array): Sheet[] {
  const files = unzipSync(bytes, {
    filter: (f) => f.name === "content.json" || f.name === "content.xml",
  });
  const decoder = new TextDecoder();
  if (files["content.json"]) {
    const json = JSON.parse(decoder.decode(files["content.json"]));
    return (Array.isArray(json) ? json : [json])
      .filter((s) => s && s.rootTopic)
      .map((s, i) => ({ title: s.title || `Sheet ${i + 1}`, root: topicFromJson(s.rootTopic) }));
  }
  if (files["content.xml"]) {
    const doc = new DOMParser().parseFromString(decoder.decode(files["content.xml"]), "application/xml");
    return Array.from(doc.getElementsByTagNameNS("*", "sheet")).map((sheet, i) => {
      const topic = childByName(sheet, "topic");
      return {
        title: childByName(sheet, "title")?.textContent || `Sheet ${i + 1}`,
        root: topic ? topicFromXml(topic) : { title: "(empty)", labels: [], children: [], collapsed: false },
      };
    });
  }
  throw new Error("This .xmind file has no content.json or content.xml.");
}

// ---------- layout ----------

const MAX_NODE_WIDTH = 260;
const PAD_X = 12;
const PAD_Y = 7;
const LINE_HEIGHT = 18;
const LEVEL_GAP = 44;
const SIBLING_GAP = 10;

const measureCtx = document.createElement("canvas").getContext("2d")!;

/** Word-wrap `text` to the node width using canvas text metrics. */
function wrapText(text: string, font: string): string[] {
  measureCtx.font = font;
  const lines: string[] = [];
  for (const paragraph of (text || " ").split(/\r?\n/)) {
    let current = "";
    for (const word of paragraph.split(/\s+/)) {
      const candidate = current ? `${current} ${word}` : word;
      if (measureCtx.measureText(candidate).width > MAX_NODE_WIDTH - PAD_X * 2 && current) {
        lines.push(current);
        current = word;
      } else {
        current = candidate;
      }
    }
    lines.push(current);
  }
  return lines;
}

function fontForDepth(depth: number): string {
  const family = getComputedStyle(document.body).fontFamily;
  return depth === 0 ? `600 16px ${family}` : depth === 1 ? `500 13.5px ${family}` : `13px ${family}`;
}

/** Measure a topic and, recursively, its visible children. */
function measure(topic: Topic, depth: number): LayoutNode {
  const font = fontForDepth(depth);
  const lines = wrapText(topic.title, font);
  measureCtx.font = font;
  // In a loop: a long title wraps to more lines than a call takes arguments.
  let textWidth = -Infinity;
  for (const l of lines) textWidth = Math.max(textWidth, measureCtx.measureText(l).width);
  const labelHeight = topic.labels.length ? 16 : 0;
  const lineHeight = depth === 0 ? 22 : LINE_HEIGHT;
  const layout: LayoutNode = {
    node: topic,
    depth,
    lines,
    w: Math.min(MAX_NODE_WIDTH, Math.ceil(textWidth) + PAD_X * 2) + (topic.notes ? 14 : 0),
    h: lines.length * lineHeight + PAD_Y * 2 + labelHeight,
    x: 0,
    y: 0,
    kids: [],
    span: 0,
  };
  if (!topic.collapsed) layout.kids = topic.children.map((c) => measure(c, depth + 1));
  layout.span = Math.max(layout.h, kidsSpan(layout));
  return layout;
}

function kidsSpan(n: LayoutNode): number {
  return n.kids.reduce((sum, k) => sum + k.span, 0) + Math.max(0, n.kids.length - 1) * SIBLING_GAP;
}

/** Assign x/y: children are stacked in the parent's span and centred on it. */
function place(n: LayoutNode, x: number, top: number): void {
  n.x = x;
  n.y = top + n.span / 2 - n.h / 2;
  let childTop = top + (n.span - kidsSpan(n)) / 2;
  for (const kid of n.kids) {
    place(kid, x + n.w + LEVEL_GAP, childTop);
    childTop += kid.span + SIBLING_GAP;
  }
}

function extent(n: LayoutNode, size = { w: 0, h: 0 }): { w: number; h: number } {
  size.w = Math.max(size.w, n.x + n.w);
  size.h = Math.max(size.h, n.y + n.h);
  for (const kid of n.kids) extent(kid, size);
  return size;
}

// ---------- rendering ----------

function svg(tag: string, attrs: Record<string, string | number>): SVGElement {
  const node = document.createElementNS(SVG_NS, tag);
  for (const [key, value] of Object.entries(attrs)) node.setAttribute(key, String(value));
  return node;
}

/** Branch colours, one per first-level topic. */
const BRANCH_COLORS = ["#4f8ef7", "#e8913a", "#4cb782", "#d45c9e", "#9b7ff0", "#e05d5d", "#3fb2c6", "#c4a72a"];

onLoad(async (msg) => {
  const sheets = parseSheets(msg.bytes);
  if (sheets.length === 0) throw new Error("This mind map has no sheets.");

  const saved = getState();
  let sheetIndex = Math.min(saved.sheet ?? 0, sheets.length - 1);
  let view: "map" | "outline" = saved.view ?? "map";
  let zoom: number = saved.zoom ?? 1;

  const { bar, left, right } = toolbar(msg.name);
  const mapButton = button("Map", "Mind map view", () => setView("map"));
  const outlineButton = button("Outline", "Outline view", () => setView("outline"));
  left.append(mapButton, outlineButton);

  const zoomLabel = el("span", { class: "tb-label" });
  const mapTools = el(
    "div",
    { class: "tb-group" },
    button("−", "Zoom out", () => setZoom(zoom / 1.2)),
    zoomLabel,
    button("+", "Zoom in", () => setZoom(zoom * 1.2)),
    button("Fit", "Fit to window", () => fitToWindow()),
    button("Expand", "Expand all branches", () => collapseAll(false)),
    button("Collapse", "Collapse to first level", () => collapseAll(true)),
  );
  right.append(mapTools);

  const body = el("div", { class: "content xmind-body" });
  const tabs = el("div", { class: "xmind-tabs" });
  app().replaceChildren(bar, body, tabs);
  if (sheets.length > 1) {
    sheets.forEach((sheet, i) =>
      tabs.append(
        el(
          "button",
          {
            class: "xtab",
            onclick: () => {
              sheetIndex = i;
              saveState({ sheet: i });
              render();
            },
          },
          sheet.title,
        ),
      ),
    );
  } else {
    tabs.style.display = "none";
  }

  let svgRoot: SVGElement | undefined;
  let mapSize = { w: 0, h: 0 };

  /** Collapse everything below the first level, or expand everything. */
  function collapseAll(collapse: boolean): void {
    const walk = (topic: Topic, depth: number) => {
      topic.collapsed = collapse && depth >= 1 && topic.children.length > 0;
      topic.children.forEach((c) => walk(c, depth + 1));
    };
    walk(sheets[sheetIndex].root, 0);
    render();
  }

  function setZoom(value: number): void {
    zoom = Math.max(0.1, Math.min(4, value));
    zoomLabel.textContent = `${Math.round(zoom * 100)}%`;
    if (svgRoot) {
      svgRoot.setAttribute("width", String(Math.ceil(mapSize.w * zoom)));
      svgRoot.setAttribute("height", String(Math.ceil(mapSize.h * zoom)));
    }
    saveState({ zoom });
  }

  function fitToWindow(): void {
    if (mapSize.w) {
      setZoom(Math.min(1.5, (body.clientWidth - 20) / mapSize.w, (body.clientHeight - 20) / mapSize.h));
    }
  }

  function setView(next: "map" | "outline"): void {
    view = next;
    saveState({ view });
    render();
  }

  function renderMap(sheet: Sheet): void {
    const root = measure(sheet.root, 0);
    const margin = 24;
    place(root, margin, margin);
    const size = extent(root);
    mapSize = { w: size.w + margin, h: size.h + margin };
    const svgEl = svg("svg", { viewBox: `0 0 ${mapSize.w} ${mapSize.h}`, class: "xmind-map" });
    const edges = svg("g", { class: "edges" });
    const nodes = svg("g", { class: "nodes" });
    svgEl.append(edges, nodes);

    // Draw edges to the children (depth first), then this node.
    const draw = (n: LayoutNode, color: string): void => {
      n.kids.forEach((kid, i) => {
        const kidColor = n.depth === 0 ? BRANCH_COLORS[i % BRANCH_COLORS.length] : color;
        const x1 = n.x + n.w;
        const y1 = n.y + n.h / 2;
        const x2 = kid.x;
        const y2 = kid.y + kid.h / 2;
        const mid = (x1 + x2) / 2;
        edges.append(
          svg("path", {
            d: `M${x1},${y1} C${mid},${y1} ${mid},${y2} ${x2},${y2}`,
            stroke: kidColor,
            fill: "none",
            "stroke-width": n.depth === 0 ? 2.5 : 1.6,
          }),
        );
        draw(kid, kidColor);
      });
      nodes.append(drawNode(n, color));
    };
    draw(root, "#888");
    svgRoot = svgEl;
    body.replaceChildren(svgEl);
    setZoom(zoom);
  }

  function drawNode(n: LayoutNode, color: string): SVGElement {
    const g = svg("g", { class: `node d${Math.min(n.depth, 2)}`, transform: `translate(${n.x},${n.y})` });
    const rect = svg("rect", { width: n.w, height: n.h, rx: n.depth === 0 ? 10 : 6 });
    if (n.depth > 0) rect.setAttribute("stroke", color);
    g.append(rect);
    const lineHeight = n.depth === 0 ? 22 : LINE_HEIGHT;
    n.lines.forEach((line, i) => {
      const text = svg("text", { x: PAD_X, y: PAD_Y + lineHeight * i + lineHeight * 0.75 });
      text.textContent = line;
      g.append(text);
    });
    if (n.node.labels.length) {
      const label = svg("text", { x: PAD_X, y: n.h - PAD_Y + 1, class: "label" });
      label.textContent = n.node.labels.join(", ");
      g.append(label);
    }
    if (n.node.notes) {
      const icon = svg("text", { x: n.w - 16, y: 16, class: "noteicon" });
      icon.textContent = "≡";
      g.append(icon);
    }
    const tooltip = [
      n.node.title,
      n.node.labels.length ? `Labels: ${n.node.labels.join(", ")}` : "",
      n.node.notes ? `\n${n.node.notes}` : "",
      n.node.href ? `\n${n.node.href}` : "",
    ]
      .filter(Boolean)
      .join("\n");
    const title = svg("title", {});
    title.textContent = tooltip;
    g.append(title);
    if (n.node.children.length) {
      g.classList.add("has-kids");
      if (n.node.collapsed) {
        // Badge with the number of hidden children.
        const badge = svg("g", { transform: `translate(${n.w + 4},${n.h / 2})`, class: "badge" });
        badge.append(svg("circle", { r: 9, stroke: color }));
        const count = svg("text", { "text-anchor": "middle", y: 4 });
        count.textContent = String(n.node.children.length);
        badge.append(count);
        g.append(badge);
      }
      g.addEventListener("click", () => {
        n.node.collapsed = !n.node.collapsed;
        render();
      });
    }
    return g;
  }

  function renderOutline(sheet: Sheet): void {
    svgRoot = undefined;
    const outline = el("div", { class: "outline" });
    const addRow = (topic: Topic, depth: number, parent: HTMLElement): void => {
      const twisty = el(
        "span",
        { class: "twisty" },
        topic.children.length ? (topic.collapsed ? "▸" : "▾") : "",
      );
      const row = el(
        "div",
        { class: `orow d${Math.min(depth, 2)}`, style: { paddingLeft: `${8 + depth * 18}px` } },
        twisty,
        el("span", { class: "otitle" }, topic.title || "(untitled)"),
        topic.labels.length ? el("span", { class: "olabels" }, topic.labels.join(", ")) : null,
      );
      if (topic.children.length) {
        row.classList.add("clickable");
        row.addEventListener("click", () => {
          topic.collapsed = !topic.collapsed;
          render();
        });
      }
      parent.append(row);
      if (topic.notes) {
        parent.append(
          el("div", { class: "onote muted", style: { paddingLeft: `${30 + depth * 18}px` } }, topic.notes),
        );
      }
      if (!topic.collapsed) topic.children.forEach((c) => addRow(c, depth + 1, parent));
    };
    addRow(sheet.root, 0, outline);
    body.replaceChildren(outline);
  }

  function render(): void {
    const sheet = sheets[sheetIndex];
    mapButton.classList.toggle("on", view === "map");
    outlineButton.classList.toggle("on", view === "outline");
    mapTools.style.display = view === "map" ? "" : "none";
    tabs.querySelectorAll(".xtab").forEach((tab, i) => tab.classList.toggle("on", i === sheetIndex));
    if (view === "map") renderMap(sheet);
    else renderOutline(sheet);
  }

  // Ctrl/Cmd + wheel zooms the map.
  body.addEventListener(
    "wheel",
    (ev) => {
      if (view !== "map" || (!ev.ctrlKey && !ev.metaKey)) return;
      ev.preventDefault();
      setZoom(zoom * (ev.deltaY < 0 ? 1.1 : 1 / 1.1));
    },
    { passive: false },
  );
  render();
  if (saved.zoom === undefined && view === "map") fitToWindow();
});
