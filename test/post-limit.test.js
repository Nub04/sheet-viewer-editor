// What the extension host posts to the sheet's webview has a bound, counted before the message
// is built (src/postSize.ts, MAX_POST_CHARS in src/sheet/limits.ts). VS Code turns each message
// into one JSON string: a workbook whose cells share one long formula is small in the host, as
// the strings are shared, but its message is not. The hostile shared .xls of the test helpers
// raised the host from 207 to 745 MB for a second, then failed in JSON.stringify and left an
// empty grid. Each test builds its workbook; the memory test runs in a new process.
const { test } = require("node:test");
const assert = require("node:assert/strict");
const fs = require("fs");
const os = require("os");
const path = require("path");
const { execFile } = require("child_process");
const { loadTs } = require("./helpers/bundle");
const books = require("./helpers/hostile-books");

const repo = path.join(__dirname, "..");
const childTmp = fs.mkdtempSync(path.join(os.tmpdir(), "sve-post-limit-"));
process.on("exit", () => fs.rmSync(childTmp, { recursive: true, force: true }));
const MB = 1024 * 1024;

test("the count of a message's JSON is the length JSON.stringify gives, and stops past the limit", () => {
  const { jsonChars } = loadTs("src/postSize.ts");
  const sparse = [1];
  sparse[4] = 2;
  const values = [
    "plain",
    'a "quoted" \\ back\\slash',
    "tab\tnew\nline\r\u0000\u001f\b\f",
    "pair 😀 lone \ud83d and \ude00 end",
    "\ud800",
    [1, -0, 1e21, 1.5e-7, NaN, Infinity, null, undefined, () => 1, true, false],
    sparse,
    { a: 1, b: undefined, c: () => 1, "k\"ey": [{}], d: { e: [[], [""]] } },
    { m: new Map([[1, 2]]), s: new Set([1]) },
    { type: "init", sheets: [{ name: "S", cells: [["=A1", "x"], ["", "1"]], fc: { "0:0": ["=A1", 3] }, kv: null }] },
  ];
  for (const v of values) assert.equal(jsonChars(v, Infinity), JSON.stringify(v).length, JSON.stringify(v));
  assert.equal(jsonChars(new Uint8Array(1000), Infinity), 64, "bytes go apart from the JSON");
  // Past the limit it stops, without walking the rest.
  const big = Array.from({ length: 1000 }, () => "x".repeat(1000));
  assert.equal(jsonChars(big, 10_000), Infinity);
  assert.equal(jsonChars(big, 2_000_000), JSON.stringify(big).length);
});

/**
 * Opens `bytes` as `name` through the editor in a new process whose posts to the webview are
 * turned into JSON as VS Code does, with the bound set to `limitChars`, and sends the webview's
 * "ready". Gives what was posted (types, the longest post, the messages shown in the editor
 * area), the notifications, and how far the process's peak memory rose.
 */
function postFresh(bytes, name, limitChars) {
  const input = path.join(childTmp, `input-${process.hrtime.bigint()}`);
  fs.writeFileSync(input, bytes);
  const script = `
const fs = require("fs");
const path = require("path");
const sp = require(${JSON.stringify(path.join(__dirname, "helpers", "sheet-provider.js"))});
const { watchMemory } = require(${JSON.stringify(path.join(__dirname, "helpers", "memory-watch.js"))});
const bytes = new Uint8Array(fs.readFileSync(${JSON.stringify(input)}));
(async () => {
  global.gc();
  sp.fake.postAsJson = true;
  const setPostLimit = require(path.join(sp.tmp, "provider.js")).setPostLimit;
  if (setPostLimit) setPostLimit(${limitChars});
  const memory = await watchMemory();
  let error;
  let s;
  try {
    s = await sp.open(bytes, ${JSON.stringify(name)}, { unread: true });
    await s.send({ type: "ready" });
    await new Promise((r) => setTimeout(r, 100));
  } catch (e) {
    error = e instanceof Error ? e.message : String(e);
  }
  const peakGrewMb = memory.peakGrewMb();
  const posts = s ? s.posts : [];
  process.stdout.write(JSON.stringify({
    error,
    types: posts.map((m) => m.type),
    shown: posts.filter((m) => m.type === "unshown").map((m) => m.message),
    longest: Math.max(0, ...sp.fake.postedChars),
    warnings: sp.fake.warnings.map((w) => w.message),
    peakGrewMb,
    how: memory.how,
  }));
  if (s) s.close();
  await memory.stop();
  await sp.cleanup();
  process.exit(0);
})();`;
  return new Promise((resolve) => {
    execFile(process.execPath, ["--expose-gc", "-e", script], { cwd: repo, encoding: "utf8", timeout: 120000, maxBuffer: 1 << 20 }, (err, stdout) => {
      fs.rmSync(input, { force: true });
      if (err && !stdout) resolve({ ended: String(err.message).slice(0, 300) });
      else resolve(JSON.parse(stdout));
    });
  });
}

test("a workbook whose grid message would pass the bound is not posted: the editor area says why, and the host does not build it", async (t) => {
  // 6,000 cells that share one formula of 7,739 characters: about 93,000,000 characters of
  // JSON for the grid (each cell's text and its formula cache), against a bound of 16 MB here.
  const got = await postFresh(books.xlsShared(5999), "shared.xls", 16 * MB);
  t.diagnostic(`the host's peak rose by ${Math.round(got.peakGrewMb)} MB (${got.how}); the longest post took ${got.longest} characters`);
  assert.equal(got.ended, undefined, got.ended);
  assert.equal(got.error, undefined, "the editor opens, to say why it shows no grid");
  assert.deepEqual(got.types.filter((t) => t === "init"), [], `posted: ${got.types.join(", ")}; the longest post took ${got.longest} characters`);
  assert.equal(got.shown.length, 1, JSON.stringify(got.shown));
  assert.match(got.shown[0], /^Sheet Editor cannot open "(?:[a-z0-9]+-)?shared\.xls": it is too large to show here \(its grid would take more than 16 MB of text to send to the editor\)\. The file is unchanged\.$/);
  assert.deepEqual(got.warnings, [], "said once, in the editor area");
  assert.ok(got.longest < 64 * 1024, `the longest post took ${got.longest} characters`);
  // The 93 MB message is never built. The model's texts are shared, so the host holds little.
  assert.ok(got.peakGrewMb < 48, `the host's peak rose by ${Math.round(got.peakGrewMb)} MB (${got.how})`);
});

test("a post that fails, by a rejection as VS Code's does or by a throw, is said once in the editor area, and the next ready sends the grid", async () => {
  const sp = require("./helpers/sheet-provider");
  for (const how of ["postRejects", "postThrows"]) {
    sp.resetFake();
    const s = await sp.open(Buffer.from("a,b\n1,2\n"), `fails-${how}.csv`);
    sp.fake[how] = 1;
    await s.send({ type: "ready" });
    await new Promise((r) => setTimeout(r, 20));
    assert.deepEqual(s.posts.map((m) => m.type), ["unshown"], how);
    assert.match(s.posts[0].message, /could not be shown: Invalid string length/);
    assert.deepEqual(sp.fake.warnings, [], "said once, in the editor area");
    // Hidden: the webview's edits are not taken.
    await s.edit(0, 0, 0, "x");
    assert.equal(s.doc.model.sheets[0].cells[0][0], "a");
    // The next ready (the webview reloaded) posts the grid.
    await s.send({ type: "ready" });
    assert.deepEqual(s.posts.map((m) => m.type), ["unshown", "init"]);
    s.close();
  }
});

/** A CSV of `rows` rows of 10 columns, and an open editor of it whose grid has had its init. */
async function openWide(sp, name, rows = 3) {
  const line = Array.from({ length: 10 }, (_, c) => `c${c}`).join(",");
  const s = await sp.open(Buffer.from(Array.from({ length: rows }, () => line).join("\n") + "\n"), name);
  await s.send({ type: "ready" });
  return s;
}

test("a grid that edits take past the bound takes no edit from the webview until it is shown again, and undo shows it with the whole model", async () => {
  const sp = require("./helpers/sheet-provider");
  const { setPostLimit } = require(path.join(sp.tmp, "provider.js"));
  sp.resetFake();
  const s = await openWide(sp, "hidden.csv");
  // The bound: 20 characters more than the grid as sent. A row of ten blanks takes 32.
  setPostLimit(JSON.stringify(s.posts[0]).length + 20);
  try {
    await s.send({ type: "structural", sheet: 0, op: "addRow", index: 1 });
    assert.deepEqual(s.posts.map((m) => m.type), ["init", "unshown"]);
    assert.match(s.posts[1].message, /^"(?:[a-z0-9]+-)?hidden\.csv" is too large to show here \(its grid would take more than [0-9.,]+ MB of text to send to the editor\)\. Undo the last edits to show it again\. Saving writes the file as it is now, which may then not open here\.$/);
    const steps = s.edits.length;
    const before = JSON.stringify(s.doc.model.sheets[0].cells);
    // The webview still had the old grid: what it sends for its old selection is not taken.
    await s.edit(1, 0, 0, "lands on the new row");
    await s.send({ type: "paste", sheet: 0, row: 1, col: 0, values: [["p"]] });
    await s.send({ type: "structural", sheet: 0, op: "delRow", index: 0 });
    assert.equal(JSON.stringify(s.doc.model.sheets[0].cells), before);
    assert.equal(s.edits.length, steps);
    // Undo, as VS Code runs it: the model fits again, and the grid gets all of it.
    s.undo();
    await new Promise((r) => setTimeout(r, 20));
    assert.deepEqual(s.posts.map((m) => m.type), ["init", "unshown", "init"]);
    assert.equal(s.posts[2].sheets[0].cells.length, 3);
    // Shown again: edits are taken.
    await s.edit(0, 0, 0, "taken");
    assert.equal(s.doc.model.sheets[0].cells[0][0], "taken");
  } finally {
    setPostLimit();
  }
  s.close();
});

test("a grid hidden after edits comes back when an undo of a cell fits it again: the whole model is sent, not the cell", async () => {
  // Fix round 2, A1 sequence 2: the text typed in the grid is not counted (the grid has it);
  // a row added after it passes the bound; undoing the row leaves it over; undoing the text
  // gives a cell diff, which alone would leave the grid hidden.
  const sp = require("./helpers/sheet-provider");
  const { setPostLimit } = require(path.join(sp.tmp, "provider.js"));
  sp.resetFake();
  const s = await openWide(sp, "back.csv");
  setPostLimit(JSON.stringify(s.posts[0]).length + 20);
  try {
    await s.edit(0, 0, 0, "x".repeat(30));
    assert.deepEqual(s.posts.map((m) => m.type), ["init"], "the grid has the text it sent");
    await s.send({ type: "structural", sheet: 0, op: "addRow", index: 1 });
    s.undo(); // the row
    await new Promise((r) => setTimeout(r, 20));
    assert.deepEqual(s.posts.map((m) => m.type), ["init", "unshown", "unshown"]);
    s.undo(); // the text
    await new Promise((r) => setTimeout(r, 20));
    assert.deepEqual(s.posts.map((m) => m.type), ["init", "unshown", "unshown", "init"]);
    assert.equal(s.posts[3].sheets[0].cells[0][0], "c0");
  } finally {
    setPostLimit();
  }
  s.close();
});

test("a message that cannot be counted (a value JSON does not take) is said in the editor area as a post that failed", async () => {
  const sp = require("./helpers/sheet-provider");
  sp.resetFake();
  const s = await sp.open(Buffer.from("a,b\n1,2\n"), "uncounted.csv");
  // A value no reader gives, so that counting it throws; and the model counted afresh.
  s.doc.model.sheets[0].cells[0][0] = 1n;
  s.doc.checked = undefined;
  await s.send({ type: "ready" });
  await new Promise((r) => setTimeout(r, 20));
  assert.deepEqual(s.posts.map((m) => m.type), ["unshown"]);
  assert.match(s.posts[0].message, /^"(?:[a-z0-9]+-)?uncounted\.csv" could not be shown: .+\. Close it and open it again\.$/);
  s.close();
});
