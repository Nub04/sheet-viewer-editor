// PowerPoint export helpers: JSON-line parsing, cache keys, eviction and host detection.
// The live PowerPoint run is skipped unless SVE_POWERPOINT=1 (and SVE_PPTX_DECK names a deck).
const { test, after } = require("node:test");
const assert = require("node:assert/strict");
const fs = require("fs");
const os = require("os");
const path = require("path");
const crypto = require("crypto");
const lib = require(path.join(__dirname, "..", "dist", "powerpoint.js"));

const DAY = 24 * 60 * 60 * 1000;

test("parseExportLine accepts the four script events and ignores everything else", () => {
  assert.deepEqual(parseLine('{"type":"info","count":3,"width":1920,"height":1440}'), {
    type: "info",
    count: 3,
    width: 1920,
    height: 1440,
  });
  assert.deepEqual(parseLine('{"type":"slide","index":2,"file":"slide2.png","hidden":true,"notes":"hi"}'), {
    type: "slide",
    index: 2,
    file: "slide2.png",
    hidden: true,
    notes: "hi",
  });
  assert.deepEqual(parseLine('{"type":"slide","index":1,"file":"slide1.png","hidden":false}').notes, "");
  assert.deepEqual(parseLine('{"type":"cancelled"}'), { type: "cancelled" });
  assert.deepEqual(parseLine('{"type":"error","code":"not-installed","message":"nope"}'), {
    type: "error",
    code: "not-installed",
    message: "nope",
  });
  // Byte-order mark and CRLF are tolerated; PowerShell noise is ignored.
  assert.equal(parseLine('\uFEFF{"type":"cancelled"}\r').type, "cancelled");
  assert.equal(parseLine("Write-Warning: something"), undefined);
  assert.equal(parseLine("{not json"), undefined);
  assert.equal(parseLine('{"type":"info","count":-1,"width":1,"height":1}'), undefined);
  assert.equal(parseLine('{"type":"slide","index":1,"file":"../../evil.png"}'), undefined);
});

function parseLine(line) {
  return lib.parseExportLine(line);
}

test("the line parser copes with chunks that split lines and with a last line that has no newline", () => {
  const got = [];
  const parser = lib.createLineParser((ev) => got.push(ev));
  const text =
    '\uFEFF{"type":"info","count":2,"width":10,"height":5}\r\n' +
    "noise line\n" +
    '{"type":"slide","index":1,"file":"slide1.png","hidden":false,"notes":"line\\nbreak"}\n' +
    '{"type":"slide","index":2,"file":"slide2.png","hidden":false,"notes":""}';
  // Feed in awkward pieces: mid-line and mid-token splits.
  for (let i = 0; i < text.length; i += 7) parser.push(text.slice(i, i + 7));
  parser.end();
  assert.deepEqual(
    got.map((e) => [e.type, e.index ?? e.count]),
    [
      ["info", 2],
      ["slide", 1],
      ["slide", 2],
    ],
  );
  assert.equal(got[1].notes, "line\nbreak");
});

test("cache keys change with the file identity and the export width, and are stable", () => {
  const base = lib.exportCacheKey("file:///a/deck.pptx", 1000, 5000, 1920);
  assert.match(base, /^[0-9a-f]{40}$/);
  assert.equal(lib.exportCacheKey("file:///a/deck.pptx", 1000, 5000, 1920), base);
  assert.notEqual(lib.exportCacheKey("file:///a/deck.pptx", 1001, 5000, 1920), base);
  assert.notEqual(lib.exportCacheKey("file:///a/deck.pptx", 1000, 5001, 1920), base);
  assert.notEqual(lib.exportCacheKey("file:///a/deck.pptx", 1000, 5000, 1280), base);
  assert.notEqual(lib.exportCacheKey("file:///b/deck.pptx", 1000, 5000, 1920), base);
});

test("eviction keeps the 30 most recently used decks and anything newer than 14 days", () => {
  const now = 100 * DAY;
  const entries = [];
  // 25 recently used decks, then 2 old ones: still inside the top 30 by recency.
  for (let i = 0; i < 25; i++) entries.push({ key: `r${i}`, lastUsed: now - i * 1000 });
  entries.push({ key: "old-top", lastUsed: now - 20 * DAY });
  entries.push({ key: "old-top2", lastUsed: now - 21 * DAY });
  assert.deepEqual(lib.selectEvictions(entries, now), []);

  // 35 recently used decks: the old ones now rank beyond 30 and go.
  const crowded = [];
  for (let i = 0; i < 35; i++) crowded.push({ key: `c${i}`, lastUsed: now - i * 1000 });
  crowded.push({ key: "old-deep", lastUsed: now - 20 * DAY });
  assert.deepEqual(lib.selectEvictions(crowded, now), ["old-deep"]);

  // Now only old decks, more than 30 of them: everything past the top 30 goes.
  const old = [];
  for (let i = 0; i < 33; i++) old.push({ key: `o${i}`, lastUsed: now - (20 + i) * DAY });
  const removed = lib.selectEvictions(old, now).sort();
  assert.equal(removed.length, 3);
  assert.deepEqual(removed, ["o30", "o31", "o32"]);

  // A deck just beyond the top 30 but younger than 14 days survives.
  const mixed = [];
  for (let i = 0; i < 31; i++) mixed.push({ key: `m${i}`, lastUsed: now - (i < 30 ? 1000 * i : 5 * DAY) });
  assert.deepEqual(lib.selectEvictions(mixed, now), []);
});

test("evictCache removes only expired folders named like cache keys", async () => {
  const root = fs.mkdtempSync(path.join(os.tmpdir(), "sve-evict-"));
  try {
    const keyOld = crypto.createHash("sha1").update("old").digest("hex");
    const keyNew = crypto.createHash("sha1").update("new").digest("hex");
    for (const k of [keyOld, keyNew]) {
      fs.mkdirSync(path.join(root, k));
      fs.writeFileSync(path.join(root, k, "manifest.json"), "{}");
    }
    fs.mkdirSync(path.join(root, "not-a-key"));
    const past = (Date.now() - 30 * DAY) / 1000;
    fs.utimesSync(path.join(root, keyOld, "manifest.json"), past, past);
    // Make keyOld rank beyond the keep count by filling the top 30 with fresh decks.
    for (let i = 0; i < 30; i++) {
      const k = crypto.createHash("sha1").update(`fresh${i}`).digest("hex");
      fs.mkdirSync(path.join(root, k));
      fs.writeFileSync(path.join(root, k, "manifest.json"), "{}");
    }
    const removed = await lib.evictCache(root);
    assert.deepEqual(removed, [keyOld]);
    assert.ok(fs.existsSync(path.join(root, keyNew)));
    assert.ok(fs.existsSync(path.join(root, "not-a-key")));
  } finally {
    fs.rmSync(root, { recursive: true, force: true });
  }
});

test("host detection: Windows, WSL (drive found from mounts), WSL without PowerShell, and other platforms", () => {
  const win = lib.detectHost({
    platform: "win32",
    env: { SystemRoot: "C:\\WINDOWS" },
    osRelease: "10.0.19045",
    exists: () => false,
    mountsText: () => "",
  });
  assert.deepEqual(win, {
    kind: "win32",
    powershell: "C:\\WINDOWS\\System32\\WindowsPowerShell\\v1.0\\powershell.exe",
  });

  const mounts = "C:\\ /mnt/c 9p rw,noatime 0 0\nD:\\ /mnt/d 9p rw 0 0\n/dev/sda1 / ext4 rw 0 0\n";
  const wsl = lib.detectHost({
    platform: "linux",
    env: { WSL_DISTRO_NAME: "Fedora" },
    osRelease: "6.18.0-microsoft-standard-WSL2",
    exists: (p) => p === "/mnt/c/Windows/System32/WindowsPowerShell/v1.0/powershell.exe",
    mountsText: () => mounts,
  });
  assert.deepEqual(wsl, {
    kind: "wsl",
    powershell: "/mnt/c/Windows/System32/WindowsPowerShell/v1.0/powershell.exe",
  });

  const noPs = lib.detectHost({
    platform: "linux",
    env: { WSL_DISTRO_NAME: "Fedora" },
    osRelease: "6.18.0-microsoft-standard-WSL2",
    exists: () => false,
    mountsText: () => mounts,
  });
  assert.equal(noPs.kind, "unavailable");
  assert.match(noPs.reason, /WSL/);

  const linux = lib.detectHost({
    platform: "linux",
    env: {},
    osRelease: "6.8.0-generic",
    exists: () => false,
    mountsText: () => "",
  });
  assert.deepEqual(linux, { kind: "unavailable", reason: "PowerPoint isn't available here (Linux)" });

  const mac = lib.detectHost({ platform: "darwin", env: {}, osRelease: "23.0.0", exists: () => false, mountsText: () => "" });
  assert.equal(mac.kind, "unavailable");
  assert.match(mac.reason, /macOS/);
});

test("windowsMountCandidates lists Windows drive mounts with /mnt/c first", () => {
  assert.deepEqual(
    lib.windowsMountCandidates("D:\\ /mnt/d drvfs rw 0 0\nC:\\ /mnt/c 9p rw 0 0\nx /mnt/data 9p rw 0 0\n"),
    ["/mnt/c", "/mnt/d"],
  );
});

// Real PowerPoint: opt-in only. Exports one deck through the same path the preview uses.
const live = process.env.SVE_POWERPOINT === "1" && process.env.SVE_PPTX_DECK;
test(
  "live: PowerPoint exports every slide as a PNG at the deck's aspect ratio",
  { skip: live ? false : "set SVE_POWERPOINT=1 and SVE_PPTX_DECK to run" },
  async () => {
    const host = lib.currentHost();
    assert.notEqual(host.kind, "unavailable", host.kind === "unavailable" ? host.reason : "");
    const bytes = fs.readFileSync(process.env.SVE_PPTX_DECK);
    const ext = path.extname(process.env.SVE_PPTX_DECK).slice(1).toLowerCase();
    const outDir = fs.mkdtempSync(path.join(os.tmpdir(), "sve-live-"));
    const seen = [];
    let info;
    try {
      const job = new lib.DeckExport({
        bytes,
        ext,
        width: 1920,
        host,
        scriptSource: path.join(__dirname, "..", "scripts", "export-slides.ps1"),
        onInfo: (i) => {
          info = i;
        },
        onSlide: (s) => {
          const dest = path.join(outDir, path.basename(s.pngPath));
          fs.copyFileSync(s.pngPath, dest);
          seen.push({ index: s.index, hidden: s.hidden, notes: s.notes, file: dest });
        },
      });
      const summary = await lib.runExclusive(() => job.run());
      assert.equal(summary.count, info.count);
      assert.equal(seen.length, info.count);
      for (const s of seen) {
        const png = fs.readFileSync(s.file);
        assert.equal(png.toString("ascii", 1, 4), "PNG");
        const width = png.readUInt32BE(16);
        const height = png.readUInt32BE(20);
        assert.equal(width, 1920);
        assert.equal(height, info.height);
      }
    } finally {
      fs.rmSync(outDir, { recursive: true, force: true });
    }
  },
);

// ---------------------------------------------------------------------------
// Export runs against a stand-in for powershell.exe (a POSIX script with the same
// argv and the same JSON lines). They run on any POSIX host and need no PowerPoint.
// ---------------------------------------------------------------------------

const isWin = process.platform === "win32";
const posixOnly = isWin ? { skip: "uses a POSIX shell as the PowerShell stand-in" } : {};
const tmpRoot = fs.mkdtempSync(path.join(os.tmpdir(), "sve-export-test-"));
process.env.TMPDIR = tmpRoot; // os.tmpdir() reads this on POSIX, so the work folder lands here.
const scriptSource = path.join(__dirname, "..", "scripts", "export-slides.ps1");
after(() => fs.rmSync(tmpRoot, { recursive: true, force: true }));

const OUT_PARSE = `OUT=""
for ((a=1;a<=$#;a++)); do if [ "\${!a}" = "-Out" ]; then b=$((a+1)); OUT="\${!b}"; fi; done
OUT=$(printf "%s" "$OUT" | tr '\\\\' '/')
[ -n "$FAKE_LOG" ] && echo spawned >> "$FAKE_LOG"
mkdir -p "$OUT"
`;
const FAKES = {
  // Prints info, then one slide per FAKE_DELAY, honouring cancel.flag like the real script.
  ok: `#!/bin/bash\n${OUT_PARSE}N=\${FAKE_SLIDES:-3}
echo "{\\"type\\":\\"info\\",\\"count\\":$N,\\"width\\":1920,\\"height\\":1080}"
for ((i=1;i<=N;i++)); do
  if [ -e "$OUT/cancel.flag" ]; then echo '{"type":"cancelled"}'; exit 0; fi
  sleep "\${FAKE_DELAY:-0}"
  printf 'x' > "$OUT/slide$i.png"
  echo "{\\"type\\":\\"slide\\",\\"index\\":$i,\\"file\\":\\"slide$i.png\\",\\"hidden\\":false,\\"notes\\":\\"\\"}"
done
exit 0
`,
  // Prints info, then keeps a grandchild holding stdout open, so only a forced settle ends the run.
  hangPipe: `#!/bin/bash\n${OUT_PARSE}echo '{"type":"info","count":2,"width":1920,"height":1080}'
sleep 60 &
echo $! > "$FAKE_PID"
wait
`,
  // Replaces itself with sleep, so a kill ends the process and its pipes close normally.
  hangExec: `#!/bin/bash\n${OUT_PARSE}exec sleep 60\n`,
};
const fakePaths = {};
if (!isWin) {
  for (const [name, body] of Object.entries(FAKES)) {
    const p = path.join(tmpRoot, `fake-${name}.sh`);
    fs.writeFileSync(p, body, { mode: 0o755 });
    fakePaths[name] = p;
  }
}
const fakeHost = (name) => ({ kind: "win32", powershell: fakePaths[name] });

function withEnv(vars, fn) {
  const saved = {};
  for (const k of Object.keys(vars)) {
    saved[k] = process.env[k];
    process.env[k] = vars[k];
  }
  const restore = () => {
    for (const k of Object.keys(saved)) {
      if (saved[k] === undefined) delete process.env[k];
      else process.env[k] = saved[k];
    }
  };
  return Promise.resolve().then(fn).finally(restore);
}

const ZIP_HEAD = new Uint8Array([0x50, 0x4b, 0x03, 0x04, 0, 0, 0, 0]);

function makeJob(extra) {
  return new lib.DeckExport({
    bytes: ZIP_HEAD,
    ext: "pptx",
    width: 1920,
    host: fakeHost("ok"),
    scriptSource,
    onSlide: () => {},
    ...extra,
  });
}

test("checkPackage: OLE containers are encrypted, non-zip bytes are invalid, zip passes", () => {
  const ole = new Uint8Array([0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1, 0, 0]);
  assert.equal(lib.checkPackage(ole).code, "encrypted");
  assert.equal(lib.checkPackage(new Uint8Array([1, 2, 3, 4, 5])).code, "invalid-package");
  assert.equal(lib.checkPackage(ZIP_HEAD), undefined);
});

test("describeExportError gives a readable reason for each known code", () => {
  const e = (code) => new lib.ExportError(code, "raw detail C:\\secret\\path");
  assert.match(lib.describeExportError(e("not-installed")), /isn't installed/);
  assert.match(lib.describeExportError(e("encrypted")), /password protected/);
  assert.match(lib.describeExportError(e("invalid-package")), /valid PowerPoint package/);
  assert.match(lib.describeExportError(e("open-failed")), /couldn't open/);
  assert.match(lib.describeExportError(e("timeout")), /too long/);
});

test("buildStartCommand opens the file with -FilePath, and a quote in the path cannot end the literal", () => {
  const cmd = lib.buildStartCommand("C:\\Users\\a b\\x'; Write-Output INJECTED; '.pptx");
  assert.match(cmd, /^Start-Process -FilePath '/);
  assert.doesNotMatch(cmd, /-LiteralPath/);
  assert.equal(cmd, "Start-Process -FilePath 'C:\\Users\\a b\\x''; Write-Output INJECTED; ''.pptx'");
  assert.equal(lib.buildStartCommand("C:\\a\u2019b.pptx"), "Start-Process -FilePath 'C:\\a\u2019\u2019b.pptx'");
});

test("an encrypted deck is refused before any temp copy or PowerShell start", posixOnly, async () => {
  const log = path.join(tmpRoot, "spawn-encrypted.log");
  await withEnv({ FAKE_LOG: log }, async () => {
    const enc = new Uint8Array([0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1, 0, 0, 0, 0]);
    const job = makeJob({ bytes: enc });
    await assert.rejects(job.run(), (err) => err.code === "encrypted");
  });
  assert.equal(fs.existsSync(log), false, "PowerShell must not be started for an encrypted deck");
});

test("cancel before the run starts: nothing is spawned", posixOnly, async () => {
  const log = path.join(tmpRoot, "spawn-precancel.log");
  await withEnv({ FAKE_LOG: log }, async () => {
    const job = makeJob({});
    const p = job.run();
    job.cancel(); // lands during the work-folder and script-copy awaits
    await assert.rejects(p, (err) => err.code === "cancelled");
  });
  assert.equal(fs.existsSync(log), false, "a cancelled export must not start PowerShell");
});

test("cancel during the export stops after the current slide", posixOnly, async () => {
  await withEnv({ FAKE_SLIDES: "10", FAKE_DELAY: "0.15" }, async () => {
    let got = 0;
    let job;
    job = makeJob({
      onSlide: () => {
        got++;
        if (got === 2) job.cancel();
      },
    });
    const started = Date.now();
    await assert.rejects(job.run(), (err) => err.code === "cancelled");
    assert.ok(got >= 2 && got <= 3, `slides delivered after cancel: ${got}`);
    assert.ok(Date.now() - started < 4000, "the script stops at the next slide, it does not finish the deck");
  });
});

test("a PowerShell that never reports 'close' is settled at the deadline, and the queue moves on", posixOnly, async () => {
  const pidFile = path.join(tmpRoot, "hang-pipe.pid");
  const timeouts = { totalMs: 400, perSlideMs: 0, cancelGraceMs: 100, settleMs: 300 };
  let grandchild;
  try {
    await withEnv({ FAKE_PID: pidFile }, async () => {
      const hung = makeJob({ host: fakeHost("hangPipe"), timeouts });
      const next = makeJob({ host: fakeHost("ok"), timeouts });
      const started = Date.now();
      const first = lib.runExclusive(() => hung.run());
      const second = lib.runExclusive(() => next.run());
      await assert.rejects(first, (err) => err.code === "timeout");
      const summary = await second;
      assert.equal(summary.count, 3, "the queued export ran after the hung one");
      assert.ok(Date.now() - started < 4000, `took ${Date.now() - started} ms`);
    });
    grandchild = Number(fs.readFileSync(pidFile, "utf8"));
  } finally {
    // The orphaned sleep holds the pipe open on purpose; the test owns it and ends it here.
    if (grandchild) {
      try {
        process.kill(grandchild, "SIGKILL");
      } catch {
        /* already gone */
      }
    }
  }
});

test("a timeout kills PowerShell and reports it as a timeout", posixOnly, async () => {
  const job = makeJob({
    host: fakeHost("hangExec"),
    timeouts: { totalMs: 300, perSlideMs: 0, cancelGraceMs: 100, settleMs: 2000 },
  });
  const started = Date.now();
  await assert.rejects(job.run(), (err) => err.code === "timeout");
  assert.ok(Date.now() - started < 2000);
});

test("a normal run streams every slide, then removes its temp deck and out folder", posixOnly, async () => {
  await withEnv({ FAKE_SLIDES: "3", FAKE_DELAY: "0" }, async () => {
    const seen = [];
    const job = makeJob({
      onSlide: (s) => {
        assert.ok(fs.existsSync(s.pngPath), "the PNG exists when its event arrives");
        seen.push(s.index);
      },
    });
    const summary = await lib.runExclusive(() => job.run());
    assert.equal(summary.count, 3);
    assert.deepEqual(seen, [1, 2, 3]);
  });
  const leftovers = fs.readdirSync(path.join(tmpRoot, "sve-pptx")).filter((n) => /^(deck|out)-/.test(n));
  assert.deepEqual(leftovers, []);
});

test("eviction keeps a young folder that has no manifest yet (an export in progress) and removes an old one", async () => {
  const root = fs.mkdtempSync(path.join(os.tmpdir(), "sve-evict2-"));
  try {
    const key = (s) => crypto.createHash("sha1").update(s).digest("hex");
    for (let i = 0; i < 30; i++) {
      const k = key(`fresh${i}`);
      fs.mkdirSync(path.join(root, k));
      fs.writeFileSync(path.join(root, k, "manifest.json"), "{}");
    }
    const running = key("running");
    fs.mkdirSync(path.join(root, running));
    fs.writeFileSync(path.join(root, running, "slide1.png"), "x");
    const abandoned = key("abandoned");
    fs.mkdirSync(path.join(root, abandoned));
    fs.writeFileSync(path.join(root, abandoned, "slide1.png"), "x");
    const old = (Date.now() - 30 * DAY) / 1000;
    fs.utimesSync(path.join(root, abandoned), old, old);
    const removed = await lib.evictCache(root);
    assert.deepEqual(removed, [abandoned]);
    assert.ok(fs.existsSync(path.join(root, running)));
  } finally {
    fs.rmSync(root, { recursive: true, force: true });
  }
});
