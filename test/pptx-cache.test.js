// The per-session slide cache: shared jobs, private job folders, the manifest re-check
// inside the export queue, and no deck read on a cache hit. Fake PowerShell only.
const { test, after } = require("node:test");
const assert = require("node:assert/strict");
const fs = require("fs");
const os = require("os");
const path = require("path");
const lib = require(path.join(__dirname, "..", "dist", "powerpoint.js"));
const { writeFakes, withEnv, lines, sleep, recorder, ZIP_HEAD } = require("./pptx-fakes");

const posixOnly = process.platform === "win32" ? { skip: "uses a POSIX shell as the PowerShell stand-in" } : {};
const tmpRoot = fs.mkdtempSync(path.join(os.tmpdir(), "sve-cache-test-"));
process.env.TMPDIR = tmpRoot; // the Windows-side work folder (os.tmpdir()/sve-pptx) lands here
after(() => fs.rmSync(tmpRoot, { recursive: true, force: true }));
const fakes = process.platform === "win32" ? {} : writeFakes(tmpRoot);
const scriptSource = path.join(__dirname, "..", "scripts", "export-slides.ps1");

let n = 0;
function newCache(fake = "ok", root) {
  return new lib.SlideCache({
    root: root ?? path.join(tmpRoot, `session-${++n}`),
    scriptSource,
    width: 1920,
    host: () => ({ kind: "win32", powershell: fakes[fake] }),
  });
}
const key = (s) => require("crypto").createHash("sha1").update(s).digest("hex");
function reader() {
  const r = { calls: 0, read: async () => (r.calls++, ZIP_HEAD) };
  return r;
}

test("two panels on one deck share one export; the late one gets the slides so far first", posixOnly, async () => {
  const log = path.join(tmpRoot, "join.log");
  await withEnv({ FAKE_LOG: log, FAKE_SLIDES: "4", FAKE_DELAY: "0.15" }, async () => {
    const cache = newCache();
    const r = reader();
    const a = recorder();
    cache.open({ key: key("join"), ext: "pptx", force: false, read: r.read }, a);
    while (a.slides().length < 2) await sleep(20);
    const b = recorder();
    cache.open({ key: key("join"), ext: "pptx", force: false, read: r.read }, b);
    assert.equal(b.events[0].type, "start", "the late panel starts with slidesStart");
    assert.ok(b.slides().length >= 2, "and the slides already exported");
    assert.equal(await a.ended, "done");
    assert.equal(await b.ended, "done");
    assert.deepEqual(b.slides().map((s) => s.index), [1, 2, 3, 4]);
    assert.equal(r.calls, 1, "the deck was read once");
  });
  assert.equal(lines(log).length, 1, "PowerShell ran once for both panels");
});

test("a cache hit never reads the deck (review finding: cache hit read the whole deck)", posixOnly, async () => {
  const cache = newCache();
  const first = reader();
  const a = recorder();
  cache.open({ key: key("hit"), ext: "pptx", force: false, read: first.read }, a);
  assert.equal(await a.ended, "done");
  const second = reader();
  const b = recorder();
  cache.open({ key: key("hit"), ext: "pptx", force: false, read: second.read }, b);
  assert.equal(second.calls, 0);
  assert.deepEqual(b.events.at(-1), { type: "done", fromCache: true, ms: 0 });
  assert.deepEqual(
    b.slides().map((s) => s.path),
    a.slides().map((s) => s.path),
    "the same files, so the webview can reuse what it already loaded",
  );
});

test("a job queued behind another export of the same key serves the finished cache instead of exporting again", posixOnly, async () => {
  // Two caches over one folder: what two windows sharing a folder did before sessions.
  const log = path.join(tmpRoot, "recheck.log");
  await withEnv({ FAKE_LOG: log, FAKE_SLIDES: "3", FAKE_DELAY: "0.1" }, async () => {
    const root = path.join(tmpRoot, "shared-root");
    const c1 = newCache("ok", root);
    const c2 = newCache("ok", root);
    const a = recorder();
    const b = recorder();
    c1.open({ key: key("recheck"), ext: "pptx", force: false, read: reader().read }, a);
    await sleep(30);
    c2.open({ key: key("recheck"), ext: "pptx", force: false, read: reader().read }, b);
    assert.equal(await a.ended, "done");
    assert.equal(await b.ended, "done");
    assert.equal(b.events.at(-1).fromCache, true);
  });
  assert.equal(lines(log).length, 1, "the second job re-checked the manifest inside the queue");
});

test("a failed Re-render deletes only its own folder: every slide URL already sent still exists", posixOnly, async () => {
  const cache = newCache();
  const k = key("failwipe");
  const a = recorder();
  cache.open({ key: k, ext: "pptx", force: false, read: reader().read }, a);
  assert.equal(await a.ended, "done");
  const sent = a.slides().map((s) => s.path);

  const b = recorder();
  await withEnv({ FAKE_FAIL_AT: "2" }, async () => {
    cache.open({ key: k, ext: "pptx", force: true, read: reader().read }, b);
    assert.equal(await b.ended, "fail");
  });
  const failed = b.slides().map((s) => s.path);
  assert.equal(failed.length, 1);
  for (const p of sent) assert.ok(fs.existsSync(p), `still there: ${p}`);
  assert.equal(fs.existsSync(path.dirname(failed[0])), false, "the failed job's own folder is gone");
  assert.ok(lib.readManifest(cache.root, k), "the earlier export is still the cache entry");
  assert.equal(typeof b.events.at(-1).outline, "function", "the panel can fall back to the slide text");

  // A successful Re-render swaps the manifest; the older files stay for panels still showing them.
  const c = recorder();
  cache.open({ key: k, ext: "pptx", force: true, read: reader().read }, c);
  assert.equal(await c.ended, "done");
  for (const p of sent) assert.ok(fs.existsSync(p));
  assert.equal(lib.readManifest(cache.root, k).dir, path.basename(path.dirname(c.slides()[0].path)));
});

test("Re-render while the same deck is still exporting joins that export instead of restarting it", posixOnly, async () => {
  const log = path.join(tmpRoot, "rerender-join.log");
  await withEnv({ FAKE_LOG: log, FAKE_SLIDES: "4", FAKE_DELAY: "0.1" }, async () => {
    const cache = newCache();
    const a = recorder();
    const subA = cache.open({ key: key("rj"), ext: "pptx", force: false, read: reader().read }, a);
    while (a.slides().length < 1) await sleep(10);
    const b = recorder();
    cache.open({ key: key("rj"), ext: "pptx", force: true, read: reader().read }, b);
    subA.close(); // the panel lets go of its old subscription after joining
    assert.equal(await b.ended, "done");
  });
  assert.equal(lines(log).length, 1);
});

test("when the last panel leaves, the job is cancelled through the flag and its folder removed", posixOnly, async () => {
  const cleanupLog = path.join(tmpRoot, "leave.cleanup");
  const done = path.join(tmpRoot, "leave.done");
  await withEnv({ FAKE_SLIDES: "20", FAKE_DELAY: "0.1", FAKE_CLEANUP_LOG: cleanupLog, FAKE_DONE: done }, async () => {
    const cache = newCache();
    const a = recorder();
    const sub = cache.open({ key: key("leave"), ext: "pptx", force: false, read: reader().read }, a);
    while (a.slides().length < 1) await sleep(10);
    const dir = path.dirname(a.slides()[0].path);
    sub.close();
    const started = Date.now();
    while (cache.pending) await sleep(20);
    assert.ok(Date.now() - started < 2000, "stopped at the next slide");
    assert.equal(fs.existsSync(dir), false);
    assert.equal(lib.readManifest(cache.root, key("leave")), undefined);
    assert.ok(!a.events.some((e) => e.type === "fail"), "a cancel is not reported as a failure");
  });
  assert.deepEqual(lines(cleanupLog), [], "no kill, so no cleanup");
  assert.deepEqual(lines(done), ["done"], "the script reached its own end");
});

test("'not installed' is remembered: later decks skip PowerShell and go straight to the outline", posixOnly, async () => {
  const log = path.join(tmpRoot, "notinstalled.log");
  await withEnv({ FAKE_LOG: log }, async () => {
    const cache = newCache("notInstalled");
    const a = recorder();
    cache.open({ key: key("ni1"), ext: "pptx", force: false, read: reader().read }, a);
    assert.equal(await a.ended, "fail");
    assert.equal(a.events.at(-1).err.code, "not-installed");
    assert.match(lib.describeExportError(a.events.at(-1).err), /isn't installed/);
    const b = recorder();
    cache.open({ key: key("ni2"), ext: "pptx", force: false, read: reader().read }, b);
    assert.equal(await b.ended, "fail");
    assert.equal(b.events.at(-1).err.code, "not-installed");
  });
  assert.equal(lines(log).length, 1, "PowerShell started only for the first deck");
});

test("each cached slide has its thumbnail, and a manifest missing one thumbnail is not a cache hit (plan Task 3)", posixOnly, async () => {
  const cache = newCache();
  const k = key("thumbs");
  const a = recorder();
  cache.open({ key: k, ext: "pptx", force: false, read: reader().read }, a);
  assert.equal(await a.ended, "done");
  for (const s of a.slides()) {
    assert.equal(path.basename(s.thumb), `thumb${s.index}.png`);
    assert.equal(path.dirname(s.thumb), path.dirname(s.path));
    assert.ok(fs.existsSync(s.thumb));
  }
  const m = lib.readManifest(cache.root, k);
  assert.ok(m);
  assert.deepEqual(m.slides.map((s) => s.thumb), ["thumb1.png", "thumb2.png", "thumb3.png"]);
  fs.rmSync(a.slides()[1].thumb);
  assert.equal(lib.readManifest(cache.root, k), undefined, "one thumbnail gone: the export is redone");
});

test("an export that leaves out a slide's thumbnail fails as incomplete and writes no manifest", posixOnly, async () => {
  await withEnv({ FAKE_SLIDES: "3", FAKE_NO_THUMB_AT: "2" }, async () => {
    const cache = newCache();
    const a = recorder();
    cache.open({ key: key("nothumb"), ext: "pptx", force: false, read: reader().read }, a);
    assert.equal(await a.ended, "fail");
    assert.equal(a.events.at(-1).err.code, "incomplete");
    assert.equal(lib.readManifest(cache.root, key("nothumb")), undefined);
  });
});

test("the scan hook runs once on the deck an export reads; its result reaches listeners and cache hits from the manifest", posixOnly, async () => {
  let scans = 0;
  const cache = new lib.SlideCache({
    root: path.join(tmpRoot, `session-${++n}`),
    scriptSource,
    width: 1920,
    host: () => ({ kind: "win32", powershell: fakes.ok }),
    scan: (bytes) => (scans++, { slides: bytes.length }),
  });
  const media = [];
  const a = recorder();
  a.media = (m) => media.push(["a", m, a.events.length]);
  cache.open({ key: key("scan"), ext: "pptx", force: false, read: reader().read }, a);
  assert.equal(await a.ended, "done");
  assert.deepEqual(media[0].slice(0, 2), ["a", { slides: ZIP_HEAD.length }]);
  assert.equal(media[0][2], 1, "right after start, before the first slide");
  const b = recorder();
  const second = reader();
  b.media = (m) => media.push(["b", m]);
  cache.open({ key: key("scan"), ext: "pptx", force: false, read: second.read }, b);
  assert.equal(second.calls, 0, "no deck read on a cache hit");
  assert.deepEqual(media[1], ["b", { slides: ZIP_HEAD.length }]);
  assert.equal(scans, 1);
  // A throwing scan never fails the export.
  const c = new lib.SlideCache({
    root: path.join(tmpRoot, `session-${++n}`),
    scriptSource,
    width: 1920,
    host: () => ({ kind: "win32", powershell: fakes.ok }),
    scan: () => {
      throw new Error("bad deck");
    },
  });
  const r = recorder();
  c.open({ key: key("scan-throw"), ext: "pptx", force: false, read: reader().read }, r);
  assert.equal(await r.ended, "done");
});
