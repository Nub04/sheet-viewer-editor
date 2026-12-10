// The per-session slide cache: shared jobs, private job folders, the manifest re-check
// inside the export queue, and no deck read on a cache hit. Fake PowerShell only.
const { test, after } = require("node:test");
const assert = require("node:assert/strict");
const fs = require("fs");
const os = require("os");
const path = require("path");
const lib = require(path.join(__dirname, "..", "dist", "powerpoint.js"));
const { writeFakes, withEnv, lines, sleep, recorder, PLAIN_DECK } = require("./pptx-fakes");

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
  const r = { calls: 0, read: async () => (r.calls++, PLAIN_DECK) };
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

test("a failed Re-render deletes only its own folder and sends the cached slides again, with a notice", posixOnly, async () => {
  const cache = newCache();
  const k = key("failwipe");
  const a = recorder();
  const subA = cache.open({ key: k, ext: "pptx", force: false, read: reader().read }, a);
  assert.equal(await a.ended, "done");
  const sent = a.slides().map((s) => s.path);

  const b = recorder();
  let subB;
  await withEnv({ FAKE_FAIL_AT: "2" }, async () => {
    subB = cache.open({ key: k, ext: "pptx", force: true, read: reader().read }, b);
    assert.equal(await b.ended, "done");
  });
  // Review finding: the failed Re-render showed the outline although a good render was cached.
  assert.equal(b.events.filter((e) => e.type === "fail").length, 0, "no fall back to the outline");
  const notice = b.events.find((e) => e.type === "notice");
  assert.ok(notice && /^Re-render failed: /.test(notice.message), `notice: ${notice && notice.message}`);
  const failed = b.slides()[0].path;
  assert.equal(fs.existsSync(path.dirname(failed)), false, "the failed job's own folder is gone");
  assert.deepEqual(b.slides().slice(1).map((s) => s.path), sent, "then every cached slide again");
  assert.equal(b.events.at(-2).fromCache, true);
  for (const p of sent) assert.ok(fs.existsSync(p), `still there: ${p}`);
  assert.ok(lib.readManifest(cache.root, k), "the earlier export is still the cache entry");

  // A successful Re-render swaps the manifest; the older files stay while panels still show them.
  const c = recorder();
  const subC = cache.open({ key: k, ext: "pptx", force: true, read: reader().read }, c);
  assert.equal(await c.ended, "done");
  for (const p of sent) assert.ok(fs.existsSync(p));
  assert.equal(lib.readManifest(cache.root, k).dir, path.basename(path.dirname(c.slides()[0].path)));
  // Review finding: every Re-render left a whole job folder until the session ended.
  subA.close();
  await sleep(50);
  assert.ok(fs.existsSync(sent[0]), "panel B still shows the old folder");
  subB.close();
  for (let i = 0; i < 50 && fs.existsSync(path.dirname(sent[0])); i++) await sleep(20);
  assert.equal(fs.existsSync(path.dirname(sent[0])), false, "the old folder goes once no panel shows it");
  assert.ok(fs.existsSync(c.slides()[0].path), "the current manifest's folder stays");
  subC.close();
  await sleep(50);
  assert.ok(lib.readManifest(cache.root, k), "a cache entry is never deleted by closing its last panel");
});

test("a failed export with nothing cached falls back to the slide text, reading the deck only if asked", posixOnly, async () => {
  const cache = newCache();
  const r = reader();
  const b = recorder();
  await withEnv({ FAKE_FAIL_AT: "1" }, async () => {
    cache.open({ key: key("fail-nocache"), ext: "pptx", force: true, read: r.read }, b);
    assert.equal(await b.ended, "fail");
  });
  assert.equal(typeof b.events.at(-1).outline, "function", "the panel can fall back to the slide text");
  const notInst = newCache("notInstalled");
  const x = recorder();
  notInst.open({ key: key("ni-1"), ext: "pptx", force: false, read: reader().read }, x);
  assert.equal(await x.ended, "fail");
  // The second deck fails before the queue, without reading the deck...
  const r2 = reader();
  const y = recorder();
  notInst.open({ key: key("ni-2"), ext: "pptx", force: false, read: r2.read }, y);
  assert.equal(await y.ended, "fail");
  assert.equal(r2.calls, 0, "not read for an export that can't run");
  // ...and reads it once the outline is wanted.
  await y.events.at(-1).outline().catch(() => undefined);
  assert.equal(r2.calls, 1);
});

test("decks waiting in the export queue are not read until their turn (review finding: all held in memory)", posixOnly, async () => {
  await withEnv({ FAKE_SLIDES: "3", FAKE_DELAY: "0.1" }, async () => {
    const cache = newCache();
    const r1 = reader();
    const r2 = reader();
    const a = recorder();
    const b = recorder();
    cache.open({ key: key("q-1"), ext: "pptx", force: false, read: r1.read }, a);
    cache.open({ key: key("q-2"), ext: "pptx", force: false, read: r2.read }, b);
    while (a.slides().length < 1) await sleep(10);
    assert.equal(r1.calls, 1);
    assert.equal(r2.calls, 0, "the second deck is still unread while the first exports");
    assert.equal(await a.ended, "done");
    assert.equal(await b.ended, "done");
    assert.equal(r2.calls, 1);
  });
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
  assert.deepEqual(media[0].slice(0, 2), ["a", { slides: PLAIN_DECK.length }]);
  assert.equal(media[0][2], 1, "right after start, before the first slide");
  const b = recorder();
  const second = reader();
  b.media = (m) => media.push(["b", m]);
  cache.open({ key: key("scan"), ext: "pptx", force: false, read: second.read }, b);
  assert.equal(second.calls, 0, "no deck read on a cache hit");
  assert.deepEqual(media[1], ["b", { slides: PLAIN_DECK.length }]);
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
  // The real scan is async: a rejected one counts as no result too.
  const d = new lib.SlideCache({
    root: path.join(tmpRoot, `session-${++n}`),
    scriptSource,
    width: 1920,
    host: () => ({ kind: "win32", powershell: fakes.ok }),
    scan: async () => {
      throw new Error("bad deck");
    },
  });
  const q = recorder();
  d.open({ key: key("scan-reject"), ext: "pptx", force: false, read: reader().read }, q);
  assert.equal(await q.ended, "done");
});

test("the cache holds its module while an export runs, and lets it go when one fails with nothing exported", posixOnly, async () => {
  const cache = newCache("notInstalled");
  assert.equal(cache.holding, false);
  const a = recorder();
  const sub = cache.open({ key: key("held"), ext: "pptx", force: false, read: reader().read }, a);
  // Running, before any slide or manifest: held.
  assert.equal(cache.holding, true);
  assert.equal(await a.ended, "fail");
  await sleep(50);
  assert.equal(cache.holding, false);
  sub.close();
});
