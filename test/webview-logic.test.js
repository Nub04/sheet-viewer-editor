// DOM-free parts of the preview webviews: the archive tree and filter, and the
// font table parsers. DOM behaviour is checked in headless Chromium instead.
const test = require("node:test");
const assert = require("node:assert/strict");
const { loadTs } = require("./helpers/bundle");

const tree = loadTs("src/webview/archiveTree.ts");
const fonts = loadTs("src/webview/fontTables.ts");

// ---------------------------------------------------------------- archive tree

test("selecting a folder yields the raw entry paths under it", () => {
  const entries = [
    { path: "folder\\a.txt", size: 1 },
    { path: "folder\\sub\\b.txt", size: 2 },
    { path: "/etc/x.conf", size: 3 },
    { path: "./etc/y.conf", size: 4 },
    { path: "top.txt", size: 5 },
  ];
  const { root, byPath } = tree.buildTree(entries);
  assert.equal(root.files, 5);
  assert.deepEqual(tree.selectedFilePaths(byPath, ["folder/"]).sort(), ["folder\\a.txt", "folder\\sub\\b.txt"]);
  assert.deepEqual(tree.selectedFilePaths(byPath, ["etc/"]).sort(), ["./etc/y.conf", "/etc/x.conf"]);
  assert.deepEqual(tree.selectedFilePaths(byPath, ["etc/", "/etc/x.conf", "top.txt"]).length, 3, "each file once");
});

test("folders sort first in natural order, and the order is computed once", () => {
  const { root } = tree.buildTree([{ path: "f10.txt", size: 0 }, { path: "f2.txt", size: 0 }, { path: "z/a", size: 0 }]);
  const sorted = tree.sortedChildren(root);
  assert.deepEqual(sorted.map((n) => n.name), ["z", "f2.txt", "f10.txt"]);
  assert.equal(tree.sortedChildren(root), sorted);
});

test("the filter shows matches and the folders above them, opened", () => {
  const { root } = tree.buildTree([
    { path: "src/app/main.ts", size: 1 },
    { path: "src/app/util.ts", size: 1 },
    { path: "docs/readme.md", size: 1 },
  ]);
  tree.markMatches(root, "main");
  const rows = tree.flatten(root, new Set(), "main");
  assert.deepEqual(rows.map((r) => r.node.path), ["src/", "src/app/", "src/app/main.ts"]);
  assert.ok(rows.slice(0, 2).every((r) => r.open));
  // Without a filter, folders stay closed unless expanded.
  assert.deepEqual(tree.flatten(root, new Set(["docs/"]), "").map((r) => r.node.path), ["docs/", "docs/readme.md", "src/"]);
});

test("filtering 50,000 entries shows exactly the matching files", () => {
  const entries = [];
  for (let i = 0; i < 50000; i++) entries.push({ path: `dir${i % 50}/sub${i % 7}/file${i}.txt`, size: i });
  const { root } = tree.buildTree(entries);
  tree.markMatches(root, "file1");
  const rows = tree.flatten(root, new Set(), "file1");
  const files = rows.filter((r) => !r.node.dir).length;
  assert.equal(files, entries.filter((e) => e.path.includes("file1")).length);
  // Folders without a match below them are hidden.
  assert.ok(rows.filter((r) => r.node.dir).every((r) => r.node.hit));
  tree.markMatches(root, "");
  assert.equal(tree.flatten(root, new Set(), "").length, 50);
});

test("a file and a folder with one name both show, and a repeated path keeps its first entry", () => {
  for (const entries of [
    [{ path: "a", size: 1 }, { path: "a/b.txt", size: 2 }],
    [{ path: "a/b.txt", size: 2 }, { path: "a", size: 1 }],
  ]) {
    const { root, byPath } = tree.buildTree(entries);
    assert.deepEqual(tree.flatten(root, new Set(["a/"]), "").map((r) => r.node.path), ["a/", "a/b.txt", "a"]);
    assert.deepEqual(tree.selectedFilePaths(byPath, ["a/"]), ["a/b.txt"]);
    assert.equal(root.files, 2);
    assert.equal(root.size, 3);
  }
  // The host reads the first copy of a repeated name, so the row shows its size.
  const { root } = tree.buildTree([{ path: "x.png", size: 58 }, { path: "x.png", size: 104857600 }]);
  assert.equal(root.children.size, 1);
  assert.equal(tree.sortedChildren(root)[0].size, 58);
});

test("a folder entry ending in a backslash is a folder, so the files in it can be reached", () => {
  const { root, byPath } = tree.buildTree([
    { path: "folder\\", size: 0, dir: false },
    { path: "folder\\b.txt", size: 1, dir: false },
  ]);
  assert.deepEqual(tree.flatten(root, new Set(["folder/"]), "").map((r) => [r.node.path, r.node.dir]), [
    ["folder/", true],
    ["folder\\b.txt", false],
  ]);
  assert.deepEqual(tree.selectedFilePaths(byPath, ["folder/"]), ["folder\\b.txt"]);
});

test("a path 5,000 folders deep builds, filters, flattens and selects without overflowing the stack", () => {
  const deep = Array.from({ length: 5000 }, (_, i) => `d${i}`).join("/") + "/leaf.txt";
  const { root, byPath } = tree.buildTree([{ path: deep, size: 7 }, { path: "top.txt", size: 1 }]);
  assert.equal(root.files, 2);
  assert.equal(root.size, 8);
  assert.equal(tree.markMatches(root, "leaf"), true);
  const rows = tree.flatten(root, new Set(), "leaf");
  assert.equal(rows.length, 5001);
  assert.equal(rows[rows.length - 1].depth, 5000);
  assert.deepEqual(tree.selectedFilePaths(byPath, ["d0/"]), [deep]);
});

test("rows keep depth-first order with folders first", () => {
  const { root } = tree.buildTree([
    { path: "b/2.txt", size: 1 },
    { path: "a/x/1.txt", size: 1 },
    { path: "a/0.txt", size: 1 },
    { path: "z.txt", size: 1 },
  ]);
  const rows = tree.flatten(root, new Set(["a/", "a/x/", "b/"]), "");
  assert.deepEqual(rows.map((r) => [r.node.path, r.depth]), [
    ["a/", 0],
    ["a/x/", 1],
    ["a/x/1.txt", 2],
    ["a/0.txt", 1],
    ["b/", 0],
    ["b/2.txt", 1],
    ["z.txt", 0],
  ]);
});

// ---------------------------------------------------------------- font tables

/** DataView over bytes written by `fill`. */
function table(size, fill) {
  const view = new DataView(new ArrayBuffer(size));
  fill(view);
  return view;
}

test("cmap format 12: groups past the table end and past U+10FFFF are dropped", () => {
  const cmap = table(4 + 8 + 16 + 12 * 2, (v) => {
    v.setUint16(2, 1); // one encoding record
    v.setUint16(4, 3);
    v.setUint16(6, 10);
    v.setUint32(8, 12); // subtable offset
    v.setUint16(12, 12); // format 12
    v.setUint32(24, 1000); // claims 1000 groups; only 2 fit
    v.setUint32(28, 0x41);
    v.setUint32(32, 0x43);
    v.setUint32(40, 0x10fffe);
    v.setUint32(44, 0x7fffffff);
  });
  const codes = fonts.parseCmap(cmap);
  assert.deepEqual(codes.slice(0, 3), [0x41, 0x42, 0x43]);
  assert.equal(Math.max(...codes), 0x10ffff);
  assert.equal(codes.length, 5);
  for (const c of codes) String.fromCodePoint(c);
});

test("cmap format 4 with a segment count larger than the table is clamped", () => {
  const cmap = table(12 + 14 + 2 * 4 + 2, (v) => {
    v.setUint16(2, 1);
    v.setUint16(4, 3);
    v.setUint16(6, 1);
    v.setUint32(8, 12);
    v.setUint16(12, 4); // format 4
    v.setUint16(18, 2000); // segCountX2 far past the end
  });
  assert.doesNotThrow(() => fonts.parseCmap(cmap));
});

test("truncated cmap, name and directory tables yield nothing instead of throwing", () => {
  const cut = table(10, (v) => {
    v.setUint16(2, 5);
    v.setUint16(4, 3);
    v.setUint16(6, 1);
    v.setUint16(8, 0);
  });
  assert.deepEqual(fonts.parseCmap(cut), []);
  assert.deepEqual(fonts.parseCmap(table(2, () => {})), []);
  const names = table(10, (v) => v.setUint16(2, 400));
  assert.equal(fonts.parseNameTable(names).size, 0);
  const sfnt = new Uint8Array(20);
  new DataView(sfnt.buffer).setUint16(4, 500);
  assert.deepEqual(fonts.parseSfnt(sfnt).tags, []);
  const woff = new Uint8Array(50);
  new DataView(woff.buffer).setUint16(12, 500);
  assert.deepEqual(fonts.parseWoff(woff).tags, []);
});

test("a well-formed format 4 subtable still maps its characters", () => {
  // One segment A..C with delta 1, plus the 0xFFFF end segment.
  const cmap = table(12 + 16 + 2 * 4 * 2, (v) => {
    v.setUint16(2, 1);
    v.setUint16(4, 3);
    v.setUint16(6, 1);
    v.setUint32(8, 12);
    const s = 12;
    v.setUint16(s, 4);
    v.setUint16(s + 6, 4); // segCountX2 = 4
    v.setUint16(s + 14, 0x43); // endCode[0]
    v.setUint16(s + 16, 0xffff); // endCode[1]
    v.setUint16(s + 20, 0x41); // startCode[0]
    v.setUint16(s + 22, 0xffff); // startCode[1]
    v.setInt16(s + 24, 1); // idDelta[0]
    v.setInt16(s + 26, 1); // idDelta[1]
  });
  assert.deepEqual(fonts.parseCmap(cmap), [0x41, 0x42, 0x43]);
});

// ---------------------------------------------------------------- webview scripts on a fake DOM

const fs = require("fs");
const os = require("os");
const path = require("path");
const { installDom } = require("./webview-logic-dom");

/** Bundle a few webview exports into one module, so they share common.ts (and its one acquireVsCodeApi). */
function loadWebview(exports) {
  const root = path.join(__dirname, "..");
  const dir = fs.mkdtempSync(path.join(os.tmpdir(), "sve-entry-"));
  const entry = path.join(dir, "entry.ts");
  fs.writeFileSync(
    entry,
    Object.entries(exports)
      .map(([file, names]) => `export { ${names.join(", ")} } from ${JSON.stringify(path.join(root, file))};`)
      .join("\n"),
  );
  try {
    return loadTs(entry);
  } finally {
    fs.rmSync(dir, { recursive: true, force: true });
  }
}

/** Three pages whose decodes the test settles by hand. */
function manualPages(document, tag) {
  const settle = [];
  const pages = [0, 1, 2].map((i) => ({
    label: `p${i}`,
    width: 10,
    height: 10,
    draw: () =>
      new Promise((resolve, reject) => {
        settle[i] = {
          ok: () => {
            const canvas = document.createElement("canvas");
            canvas.dataset.page = `${tag}:${i}`;
            resolve(canvas);
          },
          fail: (m) => reject(new Error(m)),
        };
      }),
  }));
  return { pages, settle };
}

const flushAll = () => new Promise((resolve) => setTimeout(resolve, 0));

test("image viewer: a late failure of a page the user left does not replace the viewer", async () => {
  const dom = installDom();
  const { onLoad, showImageViewer } = loadWebview({
    "src/webview/common.ts": ["onLoad"],
    "src/webview/imageview.ts": ["showImageViewer"],
  });
  const { pages, settle } = manualPages(dom.document, "a");
  onLoad(() => showImageViewer("a.heic", pages));
  const loading = dom.message({ type: "load", name: "a.heic", ext: "heic", kind: "heic", bytes: new Uint8Array() });
  await flushAll();
  // Page 1 is still decoding when the user moves to page 2, which renders.
  dom.fire(dom.document.body, "keydown", { key: "ArrowRight" });
  await flushAll();
  settle[1].ok();
  await flushAll();
  settle[0].fail("page0 failed late");
  await loading;
  const app = dom.document.getElementById("app");
  assert.doesNotMatch(app.textContent, /Can't preview/);
  assert.equal(app.querySelector("canvas")?.dataset.page, "a:1");
});

test("image viewer: a late failure from a viewer a reload replaced does not replace the new one", async () => {
  const dom = installDom();
  const { onLoad, showImageViewer } = loadWebview({
    "src/webview/common.ts": ["onLoad"],
    "src/webview/imageview.ts": ["showImageViewer"],
  });
  const loads = [];
  onLoad(() => {
    const load = manualPages(dom.document, String(loads.length));
    loads.push(load);
    return showImageViewer("b.heic", load.pages);
  });
  const msg = { type: "load", name: "b.heic", ext: "heic", kind: "heic", bytes: new Uint8Array() };
  const first = dom.message(msg);
  await flushAll();
  const second = dom.message(msg);
  await flushAll();
  loads[1].settle[0].ok();
  await second;
  loads[0].settle[0].fail("stale load failed");
  await first;
  const app = dom.document.getElementById("app");
  assert.doesNotMatch(app.textContent, /Can't preview/);
  assert.equal(app.querySelector("canvas")?.dataset.page, "1:0");
  // A failure of the page on screen still reaches onLoad and is shown.
  const third = manualPages(dom.document, "c");
  const shown = showImageViewer("c.heic", third.pages);
  await flushAll();
  third.settle[0].fail("broken");
  await assert.rejects(shown, /broken/);
});

test("HEIC: a wasm fetch that fails outright says the decoder could not be loaded", async () => {
  const dom = installDom();
  const script = dom.document.createElement("script");
  script.setAttribute("data-wasm", "https://file+.vscode-resource/libheif.wasm");
  dom.document.body.append(script);
  const realFetch = globalThis.fetch;
  const realError = console.error;
  globalThis.fetch = async () => {
    throw new TypeError("Failed to fetch");
  };
  console.error = () => {};
  try {
    loadTs("src/webview/heic.ts");
    await dom.message({ type: "load", name: "x.heic", ext: "heic", kind: "heic", bytes: new Uint8Array(4) });
    assert.match(dom.document.getElementById("app").textContent, /The HEIF decoder could not be loaded \(Failed to fetch\)/);
  } finally {
    globalThis.fetch = realFetch;
    console.error = realError;
  }
});

test("HEIC: a reload frees the previous image handles, waiting for a draw still in flight", async () => {
  const dom = installDom();
  const { FakeElement } = require("./webview-logic-dom");
  const realContext = FakeElement.prototype.getContext;
  FakeElement.prototype.getContext = () => ({
    createImageData: (w, h) => ({ data: new Uint8ClampedArray(w * h * 4) }),
    putImageData() {},
  });
  const freed = [];
  const draws = [];
  let decoders = 0;
  let load = 0;
  globalThis.libheif = (module) => {
    module.HeifDecoder = class {
      constructor() {
        decoders++;
      }
      decode() {
        const tag = load++;
        return [0, 1].map((i) => ({
          name: `${tag}.${i}`,
          handle: 1,
          get_width: () => 2,
          get_height: () => 2,
          is_primary: () => i === 0,
          display(_, done) {
            assert.ok(this.handle, `${this.name} drawn after it was freed`);
            draws.push({ name: this.name, done });
          },
          free() {
            this.handle = null;
            freed.push(this.name);
          },
        }));
      }
    };
    module.onRuntimeInitialized();
  };
  const msg = { type: "load", name: "x.heic", ext: "heic", kind: "heic", bytes: new Uint8Array(4), wasm: new Uint8Array(1) };
  try {
    loadTs("src/webview/heic.ts");
    const first = dom.message(msg);
    await flushAll();
    draws.shift().done(true); // load 0, primary image
    await first;
    dom.fire(dom.document.body, "keydown", { key: "ArrowRight" }); // load 0, image 2 starts drawing
    await flushAll();
    assert.deepEqual(draws.map((d) => d.name), ["0.1"]);
    const second = dom.message(msg);
    await flushAll();
    assert.deepEqual(freed, [], "a handle that is being drawn is not freed yet");
    draws.shift().done(true);
    await flushAll();
    assert.deepEqual(freed.sort(), ["0.0", "0.1"], "freed once its draw ended");
    draws.shift().done(true); // load 1, primary image
    await second;
    const third = dom.message(msg);
    await flushAll();
    assert.deepEqual(freed.sort(), ["0.0", "0.1", "1.0", "1.1"]);
    draws.shift().done(true);
    await third;
    assert.equal(decoders, 1, "one decoder for the page");
  } finally {
    FakeElement.prototype.getContext = realContext;
    delete globalThis.libheif;
  }
});

/** Boot grid.ts on the fake DOM with the elements of the grid page. */
function bootGrid(state) {
  const ids = ["grid-wrap", "grid", "tabs", "filename", "status", "search", "matches", "matlabBtn", "fx", "fname", "addRow", "addCol", "delRow", "delCol", "notice"];
  const dom = installDom({ ids, tags: { search: "input", fx: "input", matlabBtn: "button" }, state });
  loadTs("src/webview/grid.ts");
  const $ = (id) => dom.document.getElementById(id);
  const click = (el) => {
    // A click in the grid: mousedown (which moves focus, so the formula bar blurs), then mouseup.
    dom.fire(el, "mousedown", { button: 0, shiftKey: false });
    dom.fire(el, "mouseup", { button: 0 });
  };
  const init = (sheets) => dom.message({ type: "init", sheets, fileName: "f.xlsx", fileType: "xlsx" });
  return { dom, $, click, init };
}

test("formula bar: text typed for a sheet that an init removed is reported, not silently dropped", async () => {
  const { dom, $, click, init } = bootGrid({ active: 1 });
  const S1 = () => ({ name: "S1", cells: [["a", "b"], ["c", "d"]], editable: true });
  await init([S1(), { name: "S2", cells: [["x", "y"]], editable: true }]);
  $("fx").focus();
  $("fx").value = "lost?";
  // A revert arrives without S2 while the user is still typing.
  await init([S1()]);
  click($("grid").querySelector('td[data-row="1"][data-col="1"]'));
  assert.equal(dom.posted.filter((m) => m.type === "editCell").length, 0);
  assert.match($("status").textContent, /Edit discarded: the sheet "S2" was removed/);
  // The next click clears the notice.
  click($("grid").querySelector('td[data-row="0"][data-col="0"]'));
  assert.doesNotMatch($("status").textContent, /discarded/);
});

test("formula bar: an edit follows its sheet when an init moves the sheet to another index", async () => {
  const { dom, $, init } = bootGrid({ active: 1 });
  const S2 = () => ({ name: "S2", cells: [["x", "y"]], editable: true });
  await init([{ name: "S1", cells: [["a"]], editable: true }, S2()]);
  $("fx").focus();
  $("fx").value = "kept";
  await init([S2()]);
  $("grid-wrap").focus();
  assert.deepEqual(
    dom.posted.filter((m) => m.type === "editCell").map((m) => [m.sheet, m.row, m.col, m.value]),
    [[0, 0, 0, "kept"]],
  );
});

test("grid search: hits in a ragged sheet are marked and stepped through in order", async () => {
  const { dom, $, init } = bootGrid({});
  // The second row is the widest; hits sit in its last column and in a short row.
  const sheets = () => [{ name: "S1", cells: [["a", "x"], ["b", "c", "d", "X"], ["x"]], editable: true }];
  await init(sheets());
  $("search").value = "x";
  dom.fire($("search"), "input");
  await new Promise((resolve) => setTimeout(resolve, 150));
  // The first hit is selected after the search.
  assert.equal($("fname").textContent, "B1");
  // A model refresh searches again and redraws the marks.
  await init(sheets());
  const marked = $("grid")
    .querySelectorAll("td.match")
    .map((td) => [Number(td.dataset.row), Number(td.dataset.col)]);
  assert.deepEqual(marked, [[0, 1], [1, 3], [2, 0]]);
  // Enter steps through the hits in order and wraps around.
  const enter = () => dom.fire($("search"), "keydown", { key: "Enter", shiftKey: false });
  enter();
  assert.equal($("fname").textContent, "B1");
  enter();
  assert.equal($("fname").textContent, "D2");
  enter();
  assert.equal($("fname").textContent, "A3");
  enter();
  assert.equal($("fname").textContent, "B1");
  assert.equal($("matches").textContent, "1/3");
});

test("grid search: a hit whose row * width + col is past 32 bits is found and selected", async () => {
  const { dom, $, init } = bootGrid({});
  // 300,000 rows; the last is 16,384 wide (column XFD) and holds the only hit.
  const cells = Array.from({ length: 300000 }, () => [""]);
  cells[299999] = new Array(16384).fill("");
  cells[299999][16383] = "needle";
  assert.ok(299999 * 16384 + 16383 > 2 ** 32);
  await init([{ name: "S1", cells, editable: true }]);
  $("search").value = "needle";
  dom.fire($("search"), "input");
  await new Promise((resolve) => setTimeout(resolve, 150));
  assert.equal($("matches").textContent, "1/1");
  assert.equal($("fname").textContent, "XFD300000");
});

test("grid search: hits already on screen are marked as soon as the search runs", async () => {
  const { dom, $, init } = bootGrid({});
  await init([{ name: "S1", cells: [["id", "city"], ["1", "rome"], ["2", "oslo"], ["3", "oslo"]], editable: true }]);
  $("search").value = "oslo";
  dom.fire($("search"), "input");
  await new Promise((resolve) => setTimeout(resolve, 150));
  const marked = () => $("grid").querySelectorAll("td.match").map((td) => [Number(td.dataset.row), Number(td.dataset.col)]);
  assert.equal($("matches").textContent, "1/2");
  assert.deepEqual(marked(), [[2, 1], [3, 1]]);
  // A new query replaces the marks without a scroll or a model refresh.
  $("search").value = "rome";
  dom.fire($("search"), "input");
  await new Promise((resolve) => setTimeout(resolve, 150));
  assert.deepEqual(marked(), [[1, 1]]);
});

// Fix round 1, item 5: a workbook with a sheet too large for the grid is read-only in the editor.
const TRUNCATED = "This sheet is too large to edit here: only the first 2 of 9 rows are shown.";
const READ_ONLY = 'This workbook is read-only: its sheet "Big" is too large to edit here.';
const readOnlyInit = (dom) =>
  dom.message({
    type: "init",
    fileName: "f.xlsx",
    fileType: "xlsx",
    readOnly: READ_ONLY,
    sheets: [
      { name: "Big", cells: [["a", "b"], ["c", "d"]], editable: true, truncated: TRUNCATED },
      { name: "Small", cells: [["e"]], editable: true },
    ],
  });

test("grid: a read-only workbook says why above the grid on every sheet, and shows its cells", async () => {
  const { dom, $ } = bootGrid({ active: 0 });
  await readOnlyInit(dom);
  // The truncated sheet gives its own reason, the others the workbook's.
  assert.equal($("notice").textContent, TRUNCATED);
  assert.notEqual($("notice").style.display, "none");
  assert.equal($("grid").querySelector('td[data-row="1"][data-col="1"]').textContent, "d");
  $("tabs").children[1].onclick();
  assert.equal($("notice").textContent, READ_ONLY);
  assert.notEqual($("notice").style.display, "none");
  assert.equal($("grid").querySelector('td[data-row="0"][data-col="0"]').textContent, "e");
  for (const tab of $("tabs").children) assert.match(tab.textContent, /🔒$/);
  // A workbook that is not read-only shows no notice on a sheet with none.
  await dom.message({ type: "init", fileName: "f.xlsx", fileType: "xlsx", sheets: [{ name: "S", cells: [["x"]], editable: true }] });
  assert.equal($("notice").style.display, "none");
  assert.doesNotMatch($("tabs").children[0].textContent, /🔒/);
});

test("grid: a read-only workbook takes no edit by any key, click, clipboard, button or the formula bar, and still moves and selects", async () => {
  const { dom, $, click } = bootGrid({ active: 0 });
  await readOnlyInit(dom);
  const td = (r, c) => $("grid").querySelector(`td[data-row="${r}"][data-col="${c}"]`);
  click(td(1, 1));
  assert.match($("status").textContent, /B2/);
  assert.match($("status").textContent, /read-only/);
  // The formula bar shows the value but cannot be typed in.
  assert.equal($("fx").value, "d");
  assert.equal($("fx").disabled, true);
  const key = (k) => dom.fire(dom.document.activeElement, "keydown", { key: k, shiftKey: false });
  for (const k of ["Enter", "F2", "Delete", "Backspace", "x"]) key(k);
  dom.fire(td(0, 0), "dblclick", {});
  assert.equal($("grid").querySelector("input"), null, "no cell editor opened");
  dom.fire(dom.document.activeElement, "paste", { clipboardData: { getData: () => "p\tq" } });
  dom.fire(dom.document.activeElement, "cut", { clipboardData: { setData() {}, getData: () => "" } });
  for (const id of ["addRow", "addCol", "delRow", "delCol"]) $(id).onclick();
  $("fx").focus();
  $("fx").value = "typed";
  dom.fire($("fx"), "keydown", { key: "Enter" });
  dom.fire($("fx"), "blur");
  assert.deepEqual(
    dom.posted.filter((m) => m.type === "editCell" || m.type === "paste" || m.type === "structural"),
    [],
  );
  assert.equal(td(0, 0).textContent, "a");
  assert.equal(td(1, 1).textContent, "d");
  // Moving and copying still work.
  click(td(0, 0));
  key("ArrowRight");
  assert.match($("status").textContent, /B1/);
  let copied;
  dom.fire(dom.document.activeElement, "copy", { clipboardData: { setData: (_, t) => (copied = t) } });
  assert.equal(copied, "b");
});

// Fix round 2, A1: the grid hidden by the host ("unshown") takes no edit of any kind, until an
// init shows it again.
test("grid: while hidden by the host it sends no edit by any key, click, clipboard, button or the formula bar, and an edit in progress is dropped", async () => {
  const { dom, $, click, init } = bootGrid({ active: 0 });
  await init([{ name: "S", cells: [["a", "b"], ["c", "d"]], editable: true }]);
  const td = (r, c) => $("grid").querySelector(`td[data-row="${r}"][data-col="${c}"]`);
  const key = (k) => dom.fire(dom.document.activeElement, "keydown", { key: k, shiftKey: false });
  const edits = () => dom.posted.filter((m) => m.type === "editCell" || m.type === "paste" || m.type === "structural");
  click(td(1, 1));
  // A cell is being typed into when the grid is hidden.
  key("Enter");
  const input = $("grid").querySelector("input");
  assert.ok(input, "editing");
  input.value = "typed before";
  await dom.message({ type: "unshown", message: "too large", readAgain: false });
  dom.fire(input, "keydown", { key: "Enter" });
  dom.fire(input, "blur");
  for (const k of ["Enter", "F2", "Delete", "Backspace", "x"]) key(k);
  dom.fire(td(0, 0), "dblclick", {});
  dom.fire(dom.document.activeElement, "paste", { clipboardData: { getData: () => "p\tq" } });
  dom.fire(dom.document.activeElement, "cut", { clipboardData: { setData() {}, getData: () => "" } });
  for (const id of ["addRow", "addCol", "delRow", "delCol"]) $(id).onclick();
  $("fx").focus();
  $("fx").value = "typed";
  dom.fire($("fx"), "keydown", { key: "Enter" });
  dom.fire($("fx"), "blur");
  assert.deepEqual(edits(), []);
  // Shown again by an init: edits are sent.
  await init([{ name: "S", cells: [["a", "b"], ["c", "d"]], editable: true }]);
  click(td(0, 0));
  key("x");
  dom.fire($("grid").querySelector("input"), "keydown", { key: "Enter" });
  assert.deepEqual(edits().map((m) => [m.type, m.row, m.col, m.value]), [["editCell", 0, 0, "x"]]);
});

test("grid: the sheet on screen is reported on load and on each tab change, for Save As .csv", async () => {
  const { dom, $, init } = bootGrid({ active: 1 });
  await init([
    { name: "S1", cells: [["a"]], editable: true },
    { name: "S2", cells: [["b"]], editable: true },
  ]);
  $("tabs").children[0].onclick();
  assert.deepEqual(
    dom.posted.filter((m) => m.type === "activeSheet").map((m) => m.sheet),
    [1, 0],
  );
});

test("grid: formulas over a workbook's error values show Excel's results, and a retyped error cell is text", async () => {
  const { dom, $, init } = bootGrid({});
  window.SheetFormula = require("../media/formula.js");
  // As the host sends it: A1 and B1 are error values (kv lists them: row, col, value).
  await init([{ name: "S1", cells: [["#N/A", "#DIV/0!", "=IFERROR(B1,0)", "=IFNA(A1,7)", "=ISNA(A1)", "=ISNA(C2)"], ["", "", "#N/A"]], editable: true, kv: [0, 0, 42, 0, 1, 7] }]);
  const shown = () => [2, 3, 4, 5].map((c) => $("grid").querySelector(`td[data-row="0"][data-col="${c}"]`).textContent);
  assert.deepEqual(shown(), ["0", "7", "TRUE", "FALSE"], "C2 holds the text #N/A, not an error");
  // The host echoes an edit of B1 back as a cell update.
  await dom.message({ type: "cells", sheet: 0, updates: [[0, 1, "4"]] });
  assert.deepEqual(shown(), ["4", "7", "TRUE", "FALSE"]);
});

test("grid: formulas over a workbook's dates read their serial numbers, in the 1904 date system too", async () => {
  const { $, init, dom } = bootGrid({});
  window.SheetFormula = require("../media/formula.js");
  const cells = [["2023-03-15", "=A1+1", "=YEAR(A1)"]];
  await init([{ name: "S1", cells, editable: true, kv: [0, 0, 45000] }]);
  const shown = () => [1, 2].map((c) => $("grid").querySelector(`td[data-row="0"][data-col="${c}"]`).textContent);
  assert.deepEqual(shown(), ["45001", "2023"]);
  await dom.message({ type: "init", sheets: [{ name: "S1", cells, editable: true, kv: [0, 0, 43538] }], fileName: "f.xlsx", fileType: "xlsx", date1904: true });
  assert.deepEqual(shown(), ["43539", "2023"]);
});

test("grid: a formula cell the file shows as a date shows its result as a date", async () => {
  const { $, init } = bootGrid({});
  window.SheetFormula = require("../media/formula.js");
  // kf lists formula cells shown as dates: row, col and the kind of date (1: a date, 3: a date and time).
  const cells = [["2023-03-15", "=A1+1", "=A1+0.75", "=A1+1", '="x"']];
  await init([{ name: "S1", cells, editable: true, kv: [0, 0, 45000], kf: [0, 1, 1, 0, 2, 3, 0, 4, 1] }]);
  const shown = [1, 2, 3, 4].map((c) => $("grid").querySelector(`td[data-row="0"][data-col="${c}"]`).textContent);
  assert.deepEqual(shown, ["2023-03-16", "2023-03-15 18:00", "45001", "x"]);
});
