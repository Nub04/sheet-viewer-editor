// Session-scoped caches: one folder per extension host, deleted on shutdown, swept at
// the next start when its host is gone. Fake PowerShell only.
const { test, after } = require("node:test");
const assert = require("node:assert/strict");
const fs = require("fs");
const os = require("os");
const path = require("path");
const { spawn } = require("child_process");
const lib = require(path.join(__dirname, "..", "dist", "powerpoint.js"));
const { writeFakes, withEnv, lines, sleep, recorder, PLAIN_DECK } = require("./pptx-fakes");

const posixOnly = process.platform === "win32" ? { skip: "uses a POSIX shell as the PowerShell stand-in" } : {};
const tmpRoot = fs.mkdtempSync(path.join(os.tmpdir(), "sve-session-test-"));
process.env.TMPDIR = tmpRoot;
after(() => fs.rmSync(tmpRoot, { recursive: true, force: true }));
const fakes = process.platform === "win32" ? {} : writeFakes(tmpRoot);
const scriptSource = path.join(__dirname, "..", "scripts", "export-slides.ps1");
const DAY = 24 * 60 * 60 * 1000;
const key = (s) => require("crypto").createHash("sha1").update(s).digest("hex");

const cacheAt = (root, fake = "ok") =>
  new lib.SlideCache({ root, scriptSource, width: 1920, host: () => ({ kind: "win32", powershell: fakes[fake] }) });

test("sessionDir is <root>/s-<pid>", () => {
  assert.equal(lib.sessionDir("/x/pptx-cache", 4242), path.join("/x/pptx-cache", "s-4242"));
});

test("isProcessAlive: this process is alive, an exited child is not, nonsense ids are not", async () => {
  assert.equal(lib.isProcessAlive(process.pid), true);
  const child = spawn(process.execPath, ["-e", ""]);
  const pid = child.pid;
  await new Promise((r) => child.on("exit", r));
  await sleep(50);
  assert.equal(lib.isProcessAlive(pid), false);
  for (const bad of [0, -1, NaN, 1.5]) assert.equal(lib.isProcessAlive(bad), false);
});

test("sweepSessions keeps live hosts' folders, removes dead ones, and leaves other names alone", async () => {
  const root = fs.mkdtempSync(path.join(tmpRoot, "sweep-"));
  for (const name of ["s-100", "s-200", "s-300", "notes", "s-abc"]) {
    fs.mkdirSync(path.join(root, name));
    fs.writeFileSync(path.join(root, name, "f.png"), "x");
  }
  const alive = new Set([100, 300]);
  const removed = await lib.sweepSessions(root, (pid) => alive.has(pid));
  assert.deepEqual(removed, [path.join(root, "s-200")]);
  assert.deepEqual(fs.readdirSync(root).sort(), ["notes", "s-100", "s-300", "s-abc"]);
  assert.deepEqual(await lib.sweepSessions(path.join(root, "missing"), () => false), []);
});

test("sweepSessions removes pre-session folders only once they are a day old", async () => {
  const root = fs.mkdtempSync(path.join(tmpRoot, "legacy-"));
  const old = key("old");
  const young = key("young");
  fs.mkdirSync(path.join(root, old));
  fs.mkdirSync(path.join(root, young));
  const past = (Date.now() - 2 * DAY) / 1000;
  fs.utimesSync(path.join(root, old), past, past);
  const removed = await lib.sweepSessions(root, () => true, { legacy: /^[0-9a-f]{40}$/ });
  assert.deepEqual(removed, [path.join(root, old)]);
  assert.ok(fs.existsSync(path.join(root, young)));
});

test("two windows on one deck: closing one deletes only its own folder; the other keeps its slides (Review Focus 1)", posixOnly, async () => {
  const parent = fs.mkdtempSync(path.join(tmpRoot, "two-"));
  const pidA = 111111;
  const pidB = 222222;
  const winA = cacheAt(lib.sessionDir(parent, pidA));
  const winB = cacheAt(lib.sessionDir(parent, pidB));
  const k = key("same deck");
  const a = recorder();
  const b = recorder();
  winA.open({ key: k, ext: "pptx", force: false, read: async () => PLAIN_DECK }, a);
  winB.open({ key: k, ext: "pptx", force: false, read: async () => PLAIN_DECK }, b);
  assert.equal(await a.ended, "done");
  assert.equal(await b.ended, "done");

  assert.equal(await winA.shutdown(2000), true);
  assert.equal(fs.existsSync(lib.sessionDir(parent, pidA)), false, "window A's folder is gone");
  for (const s of b.slides()) assert.ok(fs.existsSync(s.path), "window B's slides still load");
  assert.ok(lib.readManifest(winB.root, k), "window B's cache entry is intact");

  // Window A's next start sweeps nothing of B's while B lives...
  assert.deepEqual(await lib.sweepSessions(parent, (pid) => pid === pidB), []);
  // ...and after B was killed (no deactivate), the next start removes its folder (Review Focus 2).
  assert.deepEqual(await lib.sweepSessions(parent, () => false), [lib.sessionDir(parent, pidB)]);
});

test("shutdown lets a running export stop at its next slide, then deletes the folder", posixOnly, async () => {
  const cleanupLog = path.join(tmpRoot, "shutdown.cleanup");
  const done = path.join(tmpRoot, "shutdown.done");
  await withEnv({ FAKE_SLIDES: "30", FAKE_DELAY: "0.1", FAKE_CLEANUP_LOG: cleanupLog, FAKE_DONE: done }, async () => {
    const root = path.join(tmpRoot, "shutdown-ok");
    const cache = cacheAt(root);
    const a = recorder();
    cache.open({ key: key("busy"), ext: "pptx", force: false, read: async () => PLAIN_DECK }, a);
    while (a.slides().length < 1) await sleep(10);
    const started = Date.now();
    assert.equal(await cache.shutdown(5000), true);
    assert.ok(Date.now() - started < 2000, `settled in ${Date.now() - started} ms`);
    assert.equal(fs.existsSync(root), false);
    assert.equal(cache.pending, 0);
  });
  assert.deepEqual(lines(cleanupLog), [], "nothing was killed");
  assert.deepEqual(lines(done), ["done"]);
});

test("shutdown never kills: an export that cannot stop in time keeps the folder for the next start's sweep", posixOnly, async () => {
  const cleanupLog = path.join(tmpRoot, "shutdown-slow.cleanup");
  const done = path.join(tmpRoot, "shutdown-slow.done");
  const root = path.join(tmpRoot, "shutdown-slow");
  const cache = cacheAt(root);
  // A finished deck first, so the session folder exists with real files in it.
  const first = recorder();
  cache.open({ key: key("finished"), ext: "pptx", force: false, read: async () => PLAIN_DECK }, first);
  assert.equal(await first.ended, "done");
  await withEnv({ FAKE_OPEN_DELAY: "1.5", FAKE_CLEANUP_LOG: cleanupLog, FAKE_DONE: done }, async () => {
    const a = recorder();
    cache.open({ key: key("slow"), ext: "pptx", force: false, read: async () => PLAIN_DECK }, a);
    await sleep(300); // PowerShell is "inside Presentations.Open"
    assert.equal(await cache.shutdown(200), false);
    assert.ok(fs.existsSync(root), "nothing deleted while the export may still write");
    for (const s of first.slides()) assert.ok(fs.existsSync(s.path), `kept: ${s.path}`);
    assert.ok(lib.readManifest(root, key("finished")), "the finished deck's cache entry survives");
    // The script ends on its own (it sees the cancel flag after Open) and runs its finally.
    while (cache.pending) await sleep(50);
  });
  assert.deepEqual(lines(done), ["done"]);
  assert.deepEqual(lines(cleanupLog), [], "nothing was killed");
});
