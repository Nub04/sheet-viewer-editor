// PowerPoint export helpers: JSON-line parsing, cache keys, host detection and the export run.
// The live PowerPoint run is skipped unless SVE_POWERPOINT=1 (and SVE_PPTX_DECK names a deck).
const { test, after } = require("node:test");
const assert = require("node:assert/strict");
const fs = require("fs");
const os = require("os");
const path = require("path");
const crypto = require("crypto");
const lib = require(path.join(__dirname, "..", "dist", "powerpoint.js"));

const { writeFakes, withEnv, lines, sleep } = require("./pptx-fakes");
const { zipSync, strToU8 } = require("fflate");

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

test("a custom WSL automount root is found from the mount source or its path= option (review finding)", () => {
  // /proc/mounts writes the backslash as \134. wsl.conf automount root=/ gives /c.
  const rootSlash = "C:\\134 /c 9p rw,noatime,aname=drvfs;path=C:\\134;uid=1000 0 0\nD:\\134 /d 9p rw 0 0\n";
  assert.deepEqual(lib.windowsMountCandidates(rootSlash), ["/c", "/d"]);
  const custom = "drvfs /win/c 9p rw,aname=drvfs;path=C:\\;symlinkroot=/win/ 0 0\nnone /usr/lib/wsl/drivers 9p ro,aname=drivers; 0 0\n";
  assert.deepEqual(lib.windowsMountCandidates(custom), ["/win/c"]);
  const host = lib.detectHost({
    platform: "linux",
    env: { WSL_DISTRO_NAME: "Fedora" },
    osRelease: "6.18.0-microsoft-standard-WSL2",
    exists: (p) => p === "/c/Windows/System32/WindowsPowerShell/v1.0/powershell.exe",
    mountsText: () => rootSlash,
  });
  assert.deepEqual(host, { kind: "wsl", powershell: "/c/Windows/System32/WindowsPowerShell/v1.0/powershell.exe" });
});

test("the Windows temp path is read as UTF-8, so a non-ASCII user name survives (review finding)", () => {
  assert.match(lib.WINDOWS_TEMP_COMMAND, /^\[Console\]::OutputEncoding = \[Text\.UTF8Encoding\]::new\(\$false\); /);
  assert.match(lib.WINDOWS_TEMP_COMMAND, /\[IO\.Path\]::GetTempPath\(\)$/);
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
          const thumb = path.join(outDir, path.basename(s.thumbPath));
          fs.copyFileSync(s.thumbPath, thumb);
          seen.push({ index: s.index, hidden: s.hidden, notes: s.notes, file: dest, thumb });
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
        const t = fs.readFileSync(s.thumb);
        assert.equal(t.readUInt32BE(16), lib.THUMB_WIDTH);
        assert.equal(t.readUInt32BE(20), Math.max(1, Math.round((lib.THUMB_WIDTH * info.height) / info.width)));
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

const fakePaths = isWin ? {} : writeFakes(tmpRoot);
const fakeHost = (name) => ({ kind: "win32", powershell: fakePaths[name] });

const { PLAIN_DECK } = require("./pptx-fakes");

function makeJob(extra) {
  return new lib.DeckExport({
    bytes: PLAIN_DECK,
    ext: "pptx",
    width: 1920,
    host: fakeHost("ok"),
    scriptSource,
    onSlide: () => {},
    ...extra,
  });
}

test("checkPackage: OLE containers are encrypted, non-zip bytes are invalid, a readable package passes", () => {
  const ole = new Uint8Array([0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1, 0, 0]);
  assert.equal(lib.checkPackage(ole).code, "encrypted");
  assert.equal(lib.checkPackage(new Uint8Array([1, 2, 3, 4, 5])).code, "invalid-package");
  assert.equal(lib.checkPackage(PLAIN_DECK), undefined);
  assert.equal(lib.zipLayoutProblem(PLAIN_DECK), undefined);
  // A zip header with nothing after it cannot be checked for outside links, so it is not opened.
  assert.equal(lib.checkPackage(new Uint8Array([0x50, 0x4b, 0x03, 0x04, 0, 0, 0, 0])).code, "invalid-package");
});

test("describeExportError gives a readable reason for each known code", () => {
  const e = (code) => new lib.ExportError(code, "raw detail C:\\secret\\path");
  assert.match(lib.describeExportError(e("not-installed")), /isn't installed/);
  assert.match(lib.describeExportError(e("encrypted")), /password protected/);
  assert.match(lib.describeExportError(e("invalid-package")), /valid PowerPoint package/);
  assert.match(lib.describeExportError(e("open-failed")), /couldn't open/);
  assert.match(lib.describeExportError(e("timeout")), /too long/);
});

test("buildStartCommand opens the file with Invoke-Item -LiteralPath, and a quote in the path cannot end the literal", () => {
  const cmd = lib.buildStartCommand("C:\\Users\\a b\\x'; Write-Output INJECTED; '.pptx");
  assert.match(cmd, /^Invoke-Item -LiteralPath '/);
  assert.equal(cmd, "Invoke-Item -LiteralPath 'C:\\Users\\a b\\x''; Write-Output INJECTED; ''.pptx'");
  assert.equal(lib.buildStartCommand("C:\\a\u2019b.pptx"), "Invoke-Item -LiteralPath 'C:\\a\u2019\u2019b.pptx'");
  // Review finding: Start-Process -FilePath globs, so "a [b].pptx" opened a sibling "a b.pptx".
  const bracket = lib.buildStartCommand("C:\\d\\a [b].pptx");
  assert.equal(bracket, "Invoke-Item -LiteralPath 'C:\\d\\a [b].pptx'");
  assert.doesNotMatch(bracket, /Start-Process|-FilePath|-Path /);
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


// ---------------------------------------------------------------------------
// Review findings: kills, cleanup and late callbacks (fake PowerShell only).
// ---------------------------------------------------------------------------

test("a deck with a password to modify is refused before PowerPoint, but its text still reads", async () => {
  const pres =
    '<?xml version="1.0"?><p:presentation xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">' +
    '<p:modifyVerifier p:cryptProviderType="rsaAES" p:hashValue="x" p:saltValue="y" p:spinValue="100000"/>' +
    "<p:sldIdLst/></p:presentation>";
  const bytes = zipSync({ "ppt/presentation.xml": strToU8(pres) });
  assert.equal(lib.zipLayoutProblem(bytes), undefined);
  const bad = lib.checkPackage(bytes);
  assert.equal(bad && bad.code, "write-protected");
  assert.match(lib.describeExportError(bad), /password to modify/);
  assert.deepEqual(await lib.extractOutline(bytes), []);
  const plain = zipSync({ "ppt/presentation.xml": strToU8(pres.replace(/<p:modifyVerifier[^>]*\/>/, "")) });
  assert.equal(lib.zipLayoutProblem(plain), undefined);
  assert.equal(lib.checkPackage(plain), undefined);
});

test("cancel never kills: PowerShell busy in Open runs to its own end, and no cleanup is needed", posixOnly, async () => {
  const done = path.join(tmpRoot, "slowopen.done");
  const cleanupLog = path.join(tmpRoot, "slowopen.cleanup");
  await withEnv({ FAKE_OPEN_DELAY: "1.2", FAKE_SLIDES: "5", FAKE_DONE: done, FAKE_CLEANUP_LOG: cleanupLog }, async () => {
    // The old code killed 4 s after a cancel; a tiny grace here would have killed at once.
    const job = makeJob({ timeouts: { totalMs: 20_000, settleMs: 500, cancelGraceMs: 1 } });
    const p = job.run();
    await sleep(300);
    job.cancel();
    const started = Date.now();
    await assert.rejects(p, (err) => err.code === "cancelled");
    assert.ok(Date.now() - started > 500, "the run waited for the script instead of killing it");
    assert.equal(job.wasKilled, false);
  });
  assert.deepEqual(lines(done), ["done"], "the script reached its end (its finally would close the deck)");
  assert.deepEqual(lines(cleanupLog), [], "no cleanup run after a cooperative cancel");
});

test("a deadline kill runs the cleanup script before the temp deck and out folder are removed", posixOnly, async () => {
  const cleanupLog = path.join(tmpRoot, "deadline.cleanup");
  await withEnv({ FAKE_CLEANUP_LOG: cleanupLog }, async () => {
    const job = makeJob({ host: fakeHost("hangExec"), timeouts: { totalMs: 300, perSlideMs: 0, settleMs: 2000 } });
    await assert.rejects(job.run(), (err) => err.code === "timeout");
    assert.equal(job.wasKilled, true);
  });
  assert.deepEqual(lines(cleanupLog), ["cleanup outExists=1 deckExists=1"]);
  const leftovers = fs.readdirSync(path.join(tmpRoot, "sve-pptx")).filter((n) => /^(deck|out)-/.test(n));
  assert.deepEqual(leftovers, [], "the temp deck and out folder are removed after the cleanup");
});

test("a failing slide callback stops the script through the cancel flag, not a kill", posixOnly, async () => {
  const cleanupLog = path.join(tmpRoot, "callback.cleanup");
  await withEnv({ FAKE_SLIDES: "10", FAKE_DELAY: "0.1", FAKE_CLEANUP_LOG: cleanupLog }, async () => {
    let calls = 0;
    const job = makeJob({
      onSlide: () => {
        calls++;
        throw new Error("disk full");
      },
    });
    const started = Date.now();
    await assert.rejects(job.run(), /disk full/);
    assert.equal(calls, 1, "later slides are not handed to a callback that failed");
    assert.equal(job.wasKilled, false);
    assert.ok(Date.now() - started < 2500, "the script stopped at its next slide");
  });
  assert.deepEqual(lines(cleanupLog), []);
});

test("after a deadline settle, queued slide callbacks never run (no stale or relative PNG paths)", posixOnly, async () => {
  const pidFile = path.join(tmpRoot, "late.pid");
  const calls = [];
  let settledAt = 0;
  try {
    await withEnv({ FAKE_PID: pidFile }, async () => {
      const job = makeJob({
        host: fakeHost("slidesThenHang"),
        timeouts: { totalMs: 250, perSlideMs: 0, settleMs: 150 },
        onSlide: async (s) => {
          calls.push({ at: Date.now(), pngPath: s.pngPath });
          await sleep(400);
        },
      });
      await assert.rejects(job.run(), (err) => err.code === "timeout");
      settledAt = Date.now();
    });
    await sleep(1000);
    assert.ok(calls.length >= 1 && calls.length < 3, `callbacks started: ${calls.length}`);
    for (const c of calls) {
      assert.ok(c.at <= settledAt, "no callback starts after the run has settled");
      assert.ok(path.isAbsolute(c.pngPath), `absolute path: ${c.pngPath}`);
    }
  } finally {
    const pid = Number(fs.existsSync(pidFile) ? fs.readFileSync(pidFile, "utf8") : 0);
    if (pid) {
      try {
        process.kill(pid, "SIGKILL");
      } catch {
        /* already gone */
      }
    }
  }
});

test("export-slides.ps1: both 'not installed' HRESULTs, exact work-folder match, guarded Quit, cleanup mode, 1-day sweep", () => {
  const text = fs.readFileSync(scriptSource, "utf8");
  // 0x80040154 (class not registered) was missing: only 0x800401F3 was checked.
  assert.match(text, /\$HR_NOT_INSTALLED = @\(-2147221164, -2147221005\)/);
  assert.doesNotMatch(text, /-eq \$HR_CLASS_NOT_REGISTERED/);
  // Close-Orphans compares the deck's folder with the work folder, not just a folder named sve-pptx.
  assert.match(text, /\[string\]::Equals\(\$dir, \$WorkDir, \[StringComparison\]::OrdinalIgnoreCase\)/);
  assert.doesNotMatch(text, /\(Split-Path -Leaf \$dir\) -eq 'sve-pptx'/);
  // Quit needs: started by us, nothing open, not visible.
  assert.match(text, /function Test-MayQuit/);
  assert.match(text, /\[int\]\$visible -eq -1/);
  assert.match(text, /\[switch\]\$Cleanup/);
  assert.match(text, /AddDays\(-1\)/);
  assert.match(text, /\$app\.AutomationSecurity = 3/);
});

test("export-slides.ps1 holds one machine-wide lock around the whole COM session (review finding: two windows left ppAlertsNone/ForceDisable)", () => {
  const text = fs.readFileSync(scriptSource, "utf8");
  assert.match(text, /\$LockName = 'Local\\sve-pptx-export'/);
  assert.match(text, /\[System\.Threading\.Mutex\]::new\(\$false, \$LockName\)/);
  // A holder that was killed leaves the mutex abandoned: that wait succeeds.
  assert.match(text, /AbandonedMutexException/);
  assert.match(text, /code = 'busy'/);
  const lockAt = text.indexOf("$got = Enter-Lock $LockWaitMs");
  const lockedAt = text.indexOf("Emit ([ordered]@{ type = 'locked' })");
  const runningAt = text.indexOf("$started = @(Get-Process -Name POWERPNT");
  const comAt = text.indexOf("$app = New-Object -ComObject PowerPoint.Application", lockAt);
  const oldAt = text.indexOf("$oldAlerts = $app.DisplayAlerts");
  assert.ok(lockAt > 0 && lockAt < lockedAt && lockedAt < runningAt && runningAt < comAt && comAt < oldAt, "lock, locked line, then PowerPoint");
  // "Was it running" is read inside the lock (review finding: the quit race on wasRunning).
  assert.doesNotMatch(text, /\$wasRunning/);
  // Released last, after the settings are restored.
  const finallyAt = text.lastIndexOf("} finally {");
  assert.ok(text.indexOf("$app.DisplayAlerts = $oldAlerts", finallyAt) < text.indexOf("Exit-Lock", finallyAt));
  // -Cleanup and -Sweep take the same lock.
  const cleanupAt = text.indexOf("if ($Cleanup -or $Sweep) {");
  assert.ok(cleanupAt > 0 && text.indexOf("Enter-Lock $LockWaitMs ''", cleanupAt) > cleanupAt);
});

test("export-slides.ps1: Test-MayQuit never quits on a COM value that wasn't read (review finding: $null passed the guard)", () => {
  const text = fs.readFileSync(scriptSource, "utf8");
  const fn = text.slice(text.indexOf("function Test-MayQuit"), text.indexOf("\n}\n", text.indexOf("function Test-MayQuit")));
  assert.match(fn, /if \(\$null -eq \$presentations\) \{ return \$false \}/);
  assert.match(fn, /if \(\$null -eq \$count -or \$null -eq \$visible\) \{ return \$false \}/);
  assert.doesNotMatch(fn, /\[int\]\$app\.Presentations\.Count/, "no $null.Count (which is 0)");
});

test("export-slides.ps1: a run whose PowerShell is gone without ended=1 is an orphan: deck closed, settings restored, newest first", () => {
  const text = fs.readFileSync(scriptSource, "utf8");
  const fn = text.slice(text.indexOf("function Close-Orphans"), text.indexOf("function Remove-StaleItems"));
  assert.match(fn, /Sort-Object CreationTimeUtc -Descending/);
  assert.match(fn, /-not \$st\.ContainsKey\('pid'\) -or \$st\['ended'\] -eq '1' -or \(Test-RunAlive \$st\)/);
  assert.match(fn, /\$app\.DisplayAlerts = \[int\]\$st\['alerts'\]/);
  assert.match(fn, /\$app\.AutomationSecurity = \[int\]\$st\['security'\]/);
  assert.match(fn, /'ended=1'/);
  // Orphans are handled before this run reads the settings it will restore.
  const main = text.slice(text.indexOf("$got = Enter-Lock"));
  assert.ok(main.indexOf("Close-Orphans $app") < main.indexOf("$oldAlerts = $app.DisplayAlerts"));
  // The run records its PowerShell process and start time, and ended=1 once its settings are back.
  assert.match(text, /\$script:Run\['pid'\]/);
  assert.match(text, /\$script:Run\['pidstart'\]/);
  assert.match(text, /\$script:Run\['ended'\] = '1'/);
  assert.match(text, /GetProcessById/);
});

test("parseExportLine reads the locked line", () => {
  assert.deepEqual(parseLine('{"type":"locked"}'), { type: "locked" });
  assert.match(lib.describeExportError(new lib.ExportError("busy", "x")), /busy exporting a deck for another window/);
});

test("the locked line re-arms the limit: waiting for another window's export never counts against the open", posixOnly, async () => {
  // Limit 1.5 s. The lock comes after 1 s and the info 1 s later: 2 s in all, over the limit
  // without the re-arm, well inside it with it.
  await withEnv({ FAKE_LOCK_DELAY: "1", FAKE_OPEN_DELAY: "1" }, async () => {
    const seen = [];
    const job = makeJob({ host: fakeHost("lockedLate"), timeouts: { totalMs: 1500, settleMs: 500 }, onSlide: (s) => seen.push(s.index) });
    const summary = await lib.runExclusive(() => job.run());
    assert.equal(summary.count, 1);
    assert.equal(job.wasKilled, false);
  });
});

test("the script gets -LockWaitMs inside the pre-lock limit, and the out folder carries an owner file before the spawn", posixOnly, async () => {
  const argv = path.join(tmpRoot, "argv.txt");
  const owner = path.join(tmpRoot, "owner.json");
  await withEnv({ FAKE_ARGV: argv, FAKE_OWNER: owner, FAKE_SLIDES: "1" }, async () => {
    await lib.runExclusive(() => makeJob({ timeouts: { totalMs: 60_000 } }).run());
  });
  const args = fs.readFileSync(argv, "utf8").split("\n");
  assert.equal(args[args.indexOf("-LockWaitMs") + 1], "50000");
  assert.equal(lib.lockWaitMs(5_000), 1_000);
  const o = JSON.parse(fs.readFileSync(owner, "utf8"));
  assert.deepEqual(o, { kind: "win32", pid: process.pid });
});

// ---------------------------------------------------------------------------
// Leftovers of a dead extension host (review finding: on WSL a killed host left its deck
// open in PowerPoint with the settings changed, and nothing cleaned it up).
// ---------------------------------------------------------------------------

test("ownerIsDead judges only owners of the same kind and distro: other boot, gone pid or reused pid", () => {
  const me = { kind: "wsl", distro: "D", boot: "B1", pid: 100, start: "5" };
  const probe = { isAlive: (pid) => pid === 100 || pid === 200, startOf: (pid) => (pid === 200 ? "7" : pid === 100 ? "5" : undefined) };
  const dead = (o) => lib.ownerIsDead(o, me, probe);
  assert.equal(dead({ kind: "wsl", distro: "D", boot: "B1", pid: 100, start: "5" }), false, "this host");
  assert.equal(dead({ kind: "wsl", distro: "D", boot: "B1", pid: 300, start: "9" }), true, "pid gone");
  assert.equal(dead({ kind: "wsl", distro: "D", boot: "B1", pid: 200, start: "6" }), true, "pid reused (start time differs)");
  assert.equal(dead({ kind: "wsl", distro: "D", boot: "B1", pid: 200, start: "7" }), false, "alive");
  assert.equal(dead({ kind: "wsl", distro: "D", boot: "B0", pid: 100, start: "5" }), true, "the distro restarted since");
  assert.equal(dead({ kind: "wsl", distro: "Other", boot: "X", pid: 300 }), false, "another distro: can't judge");
  assert.equal(dead({ kind: "win32", pid: 300 }), false, "a Windows host: can't judge from WSL");
  assert.equal(dead({ kind: "wsl", distro: "D", boot: "B1", pid: -1 }), false, "malformed");
  assert.equal(dead(null), false);
  const self = lib.currentOwner("wsl");
  assert.equal(self.pid, process.pid);
  if (process.platform === "linux") assert.match(self.start ?? "", /^\d+$/);
});

function leftovers(name, entries) {
  const work = path.join(tmpRoot, name, "sve-pptx");
  fs.mkdirSync(work, { recursive: true });
  for (const [id, { owner, state, deck = true }] of Object.entries(entries)) {
    const out = path.join(work, `out-${id}`);
    fs.mkdirSync(out);
    if (owner) fs.writeFileSync(path.join(out, "owner.txt"), JSON.stringify(owner));
    if (state !== undefined) fs.writeFileSync(path.join(out, "state.txt"), state);
    if (deck) fs.writeFileSync(path.join(work, `deck-${id}.pptx`), "x");
  }
  return { local: work, win: work };
}

test("sweepExportLeftovers removes dead owners' files; PowerShell runs only for a run that may still have a deck open", posixOnly, async () => {
  const deadOwner = { kind: "win32", pid: 999_999_9 };
  const work = leftovers("sweep-1", {
    aaaaaaaaaaaa: { owner: deadOwner, state: "pid=1\nstarted=0\nended=1\n" }, // ended normally: files only
    bbbbbbbbbbbb: { owner: deadOwner, state: "pid=1\nstarted=0\nalerts=2\nsecurity=1\n" }, // killed: needs the script
    cccccccccccc: { owner: { kind: "win32", pid: process.pid }, state: "pid=1\n" }, // this host
    dddddddddddd: { state: "pid=1\n" }, // no owner file: left to the one-day rule
    eeeeeeeeeeee: { owner: { kind: "wsl", distro: "x", boot: "y", pid: 1 }, state: "pid=1\n" }, // can't judge
    ffffffffffff: { owner: deadOwner }, // killed before the lock: nothing changed
  });
  const log = path.join(tmpRoot, "sweep-1.log");
  const host = fakeHost("ok");
  // The script couldn't handle bbbb (PowerPoint busy, say): it stays for the next start.
  let removed = await withEnv({ FAKE_CLEANUP_LOG: log, FAKE_SWEEP_MARK: "0" }, () => lib.sweepExportLeftovers({ host, work, scriptSource }));
  assert.deepEqual(removed.sort(), ["aaaaaaaaaaaa", "ffffffffffff"]);
  assert.deepEqual(lines(log), [`sweep work=${work.local}`]);
  assert.deepEqual(fs.readdirSync(work.local).filter((n) => /^(deck|out)-/.test(n)).sort(), [
    "deck-bbbbbbbbbbbb.pptx", "deck-cccccccccccc.pptx", "deck-dddddddddddd.pptx", "deck-eeeeeeeeeeee.pptx",
    "out-bbbbbbbbbbbb", "out-cccccccccccc", "out-dddddddddddd", "out-eeeeeeeeeeee",
  ]);
  // Next start: the script handles it (closes the deck, restores the settings, marks ended=1).
  removed = await withEnv({ FAKE_CLEANUP_LOG: log, FAKE_SWEEP_MARK: "1" }, () => lib.sweepExportLeftovers({ host, work, scriptSource }));
  assert.deepEqual(removed, ["bbbbbbbbbbbb"]);
  assert.equal(fs.existsSync(path.join(work.local, "deck-bbbbbbbbbbbb.pptx")), false);
  // Nothing left to do: no PowerShell at all.
  fs.rmSync(log, { force: true });
  removed = await withEnv({ FAKE_CLEANUP_LOG: log }, () => lib.sweepExportLeftovers({ host, work, scriptSource }));
  assert.deepEqual(removed, []);
  assert.equal(fs.existsSync(log), false, "PowerShell didn't run");
  assert.deepEqual(await lib.sweepExportLeftovers({ host: { kind: "unavailable", reason: "" }, work, scriptSource }), []);
  assert.deepEqual(await lib.sweepExportLeftovers({ host, work: { local: path.join(tmpRoot, "nope"), win: "x" }, scriptSource }), []);
});

// ---------------------------------------------------------------------------
// Small thumbnails (plan Task 3): 60 decoded 1920 px slides cost about 500 MB in the webview.
// ---------------------------------------------------------------------------

test("parseExportLine accepts thumb events and refuses thumb file names that aren't thumbN.png", () => {
  assert.deepEqual(parseLine('{"type":"thumb","index":4,"file":"thumb4.png"}'), { type: "thumb", index: 4, file: "thumb4.png" });
  assert.equal(parseLine('{"type":"thumb","index":4,"file":"slide4.png"}'), undefined);
  assert.equal(parseLine('{"type":"thumb","index":4,"file":"..\\\\thumb4.png"}'), undefined);
  assert.equal(parseLine('{"type":"thumb","index":-1,"file":"thumb1.png"}'), undefined);
});

test("a fake-PowerShell run reports each slide with its thumbnail, both on disk when the slide arrives", posixOnly, async () => {
  await withEnv({ FAKE_SLIDES: "3", FAKE_DELAY: "0" }, async () => {
    const seen = [];
    const job = makeJob({
      onSlide: (s) => {
        assert.ok(fs.existsSync(s.pngPath));
        assert.ok(s.thumbPath && fs.existsSync(s.thumbPath), "the thumbnail exists when its slide arrives");
        assert.equal(path.basename(s.thumbPath), `thumb${s.index}.png`);
        seen.push(s.index);
      },
    });
    await lib.runExclusive(() => job.run());
    assert.deepEqual(seen, [1, 2, 3]);
  });
});

test("export-slides.ps1 exports a 320 px thumbnail in the same COM loop and reports it before the slide", () => {
  const text = fs.readFileSync(scriptSource, "utf8");
  assert.match(text, /\[int\]\$ThumbWidth = 320/);
  assert.match(text, /\$slide\.Export\(\(Join-Path \$Out \$thumb\), 'PNG', \$ThumbWidth, \$thumbHeight\)/);
  const thumbAt = text.indexOf("type = 'thumb'");
  const slideAt = text.indexOf("type = 'slide'");
  assert.ok(thumbAt > 0 && thumbAt < slideAt, "the thumb line comes before its slide line");
  assert.equal(lib.THUMB_WIDTH, 320);
});
