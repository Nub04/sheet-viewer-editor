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
