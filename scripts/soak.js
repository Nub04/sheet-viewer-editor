"use strict";
// A simulated day, in rounds, for finding memory that grows with use or stays held after it.
// Run as `npm run soak` (node --expose-gc scripts/soak.js). It loads the built code the way the
// tests do: the providers bundled from src against the tests' vscode stand-in, with the files
// dist/ builds (run `node esbuild.js` first). No real VS Code, no Office program: the PowerPoint
// preview is told PowerPoint is not here, so it shows the slide text.
//
// Each round opens, edits, saves and closes a .csv, an .xlsx of a few thousand rows, a .mat, a
// .docx (in its preview's text editor) and a .pptx (its slide text); reloads an .xlsx changed on
// disk; and runs the grid's Find over the .xlsx (the grid's own code, in the tests' fake page).
// After each round it forces GC and records the measures below. It prints the first, median and
// last value of each, the slope per round over the second half (least squares), and a verdict;
// it exits with 1 when a measure grows by more than its noise threshold.
//
// Options:
//   --rounds N      rounds (default 200). The heap's threshold is 0.008 MB a round from 80 rounds
//                   on and 0.02 below: a shorter run can miss a leak of about 0.02 MB a round
//   --idle          the idle variant: after each round every file is closed and the idle delays
//                   pass (shortened, see IDLE_MS) before the measures are taken
//   --repeat N      run the soak N times, each in its own process, and print the median of each
//                   figure (use 5 for reported numbers)
//   --pending-replies  leave every notification with buttons up, its reply pending, as a user who
//                   never answers them (each round adds one "Saved day.docx. [Undo save]")
//   --plant-leak    keep 100 KB more each round, and one file watcher with a listener left open
//                   (for the self-check)
//   --self-check    check that a planted leak is found: a short run with --plant-leak must
//                   report heap, watcher and listener growth and exit with 1
//   --json          print the measures as JSON (used by --repeat)
const fs = require("fs");
const path = require("path");
const { execFileSync, spawnSync } = require("child_process");

const args = process.argv.slice(2);
const opt = (name, fallback) => {
  const i = args.indexOf(name);
  return i >= 0 ? Number(args[i + 1]) : fallback;
};
const flag = (name) => args.includes(name);
const ROUNDS = opt("--rounds", 200);
const REPEAT = opt("--repeat", 1);
const JSON_OUT = flag("--json");
const IDLE = flag("--idle");
const PLANT = flag("--plant-leak");
const PENDING = flag("--pending-replies");
/** The idle-release delay as the idle variant shortens it, in ms (the extension's is 5 minutes). */
const IDLE_MS = 50;

const repo = path.join(__dirname, "..");
const MB = 1024 * 1024;

/**
 * Measures, with the growth per round (over the second half) past which the verdict is "grows".
 * The heap's is for runs under 80 rounds, whose slopes are noisier (clean 40-round runs give
 * about 0.008); from 80 rounds on it is HEAP_LONG_RUN (clean 80-round runs: about 0.004; 200-round
 * runs: 0.0022 to 0.0038).
 */
const MEASURES = {
  heapUsedMb: 0.02,
  externalMb: 0.05,
  arrayBuffersMb: 0.05,
  activeResources: 0.01,
  childProcesses: 0.01,
  watchersOpen: 0.01,
  watcherListeners: 0.01,
  readsQueued: 0.01,
  documentsAlive: 0.01,
  progressListeners: 0.01,
  modulesLoaded: 0.01,
  extensionModules: 0.01,
};

/** The heap's threshold for runs of 80 rounds or more: 0.02 let a 0.016 MB-a-round leak pass at 200, and a 0.017 one at 80. */
const HEAP_LONG_RUN = 0.008;

/** The threshold of measure `k` for a run of `rounds` rounds. */
const limitOf = (k, rounds) => (k === "heapUsedMb" && rounds >= 80 ? HEAP_LONG_RUN : MEASURES[k]);

function slope(values) {
  const half = values.slice(Math.floor(values.length / 2));
  const n = half.length;
  if (n < 2) return 0;
  const mx = (n - 1) / 2;
  const my = half.reduce((a, b) => a + b, 0) / n;
  let num = 0;
  let den = 0;
  half.forEach((y, x) => {
    num += (x - mx) * (y - my);
    den += (x - mx) ** 2;
  });
  return num / den;
}

const median = (v) => {
  const s = [...v].sort((a, b) => a - b);
  return s.length % 2 ? s[(s.length - 1) / 2] : (s[s.length / 2 - 1] + s[s.length / 2]) / 2;
};

function summary(series) {
  const out = {};
  for (const [k, v] of Object.entries(series)) out[k] = { first: v[0], median: median(v), last: v[v.length - 1], slope: slope(v) };
  return out;
}

function report(sum, label) {
  let grows = false;
  const fmt = (x) => (Math.abs(x) >= 100 ? x.toFixed(0) : Math.abs(x) >= 1 ? x.toFixed(2) : x.toFixed(4));
  console.log(`\n${label}`);
  console.log("measure".padEnd(18) + "first".padStart(10) + "median".padStart(10) + "last".padStart(10) + "slope/round".padStart(14) + "  verdict");
  for (const [k, s] of Object.entries(sum)) {
    const limit = limitOf(k, ROUNDS);
    const bad = s.slope > limit;
    grows ||= bad;
    const verdict = bad ? `grows by ${fmt(s.slope)} per round (threshold ${limit})` : "flat";
    console.log(k.padEnd(18) + fmt(s.first).padStart(10) + fmt(s.median).padStart(10) + fmt(s.last).padStart(10) + fmt(s.slope).padStart(14) + `  ${verdict}`);
  }
  return grows;
}

// The files of the day are generated in a child process (this script with --make-files), so the
// libraries that write them (SheetJS, fflate) are not loaded in the process that is measured.
if (flag("--make-files")) {
  makeFiles(args[args.indexOf("--make-files") + 1]);
  process.exit(0);
}

// ------------------------------------------------------------------ --self-check and --repeat
if (flag("--self-check")) {
  const r = spawnSync(process.execPath, ["--expose-gc", __filename, "--rounds", "40", "--plant-leak"], { encoding: "utf8", env: process.env });
  const grew = (k) => new RegExp(`${k}\\s.*grows by`).test(r.stdout);
  const found = r.status === 1 && grew("heapUsedMb") && grew("watchersOpen") && grew("watcherListeners");
  console.log(r.stdout);
  console.log(
    found
      ? "self-check: the planted leaks were found (exit 1; heapUsedMb, watchersOpen and watcherListeners grow)"
      : "self-check FAILED: a planted leak was not found",
  );
  process.exit(found ? 0 : 2);
}
if (REPEAT > 1) {
  const runs = [];
  for (let i = 0; i < REPEAT; i++) {
    const pass = args.filter((a, j) => a !== "--repeat" && args[j - 1] !== "--repeat");
    const out = execFileSync(process.execPath, ["--expose-gc", __filename, ...pass, "--json"], { encoding: "utf8", env: process.env, maxBuffer: 64 * MB });
    runs.push(JSON.parse(out.trim().split("\n").pop()));
    const last = runs[i].summary;
    console.log(`run ${i + 1} of ${REPEAT}: heapUsedMb last ${last.heapUsedMb.last.toFixed(2)}, externalMb last ${last.externalMb.last.toFixed(2)}, csv open ${runs[i].extra.medianCsvOpenMs.toFixed(2)} ms`);
  }
  const med = {};
  for (const k of Object.keys(runs[0].summary)) {
    med[k] = {};
    for (const f of ["first", "median", "last", "slope"]) med[k][f] = median(runs.map((r) => r.summary[k][f]));
  }
  if (!JSON_OUT) console.log("child processes at the end:", JSON.stringify(childProcesses(true)));
  const extra = {};
  for (const k of Object.keys(runs[0].extra)) extra[k] = median(runs.map((r) => r.extra[k]));
  const grows = report(med, `median of ${REPEAT} runs of ${ROUNDS} rounds${IDLE ? " (idle variant)" : ""}${PENDING ? " (replies left pending)" : ""}`);
  console.log("\n" + Object.entries(extra).map(([k, v]) => `${k}: ${v.toFixed(2)}`).join("\n"));
  process.exit(grows ? 1 : 0);
}

// ------------------------------------------------------------------ the day
if (typeof global.gc !== "function") {
  console.error("Run with --expose-gc (npm run soak does).");
  process.exit(2);
}
for (const f of ["workbook.js", "formula.js", "workbookReader.js", "docxedit.js"]) {
  if (!fs.existsSync(path.join(repo, "dist", f))) {
    console.error(`dist/${f} is missing: run node esbuild.js first.`);
    process.exit(2);
  }
}


// The tests' stand-in: it bundles the sheet and preview providers into its own folder under TMPDIR.
const sp = require(path.join(repo, "test", "helpers", "sheet-provider.js"));
// One provider of each kind for the whole day, as VS Code keeps one per session: what a provider
// keeps between files is measured too.
const sheetProvider = sp.sheetProvider();
const previewProvider = sp.previewProvider();
/** Notifications left up (--pending-replies), kept across rounds as VS Code keeps them. */
const pendingReplies = [];
/** Every progress notification shown that still has a listener (resetFake forgets them each round). */
const progressShown = [];
const { installDom, flush } = require(path.join(repo, "test", "webview-logic-dom.js"));
sp.preview();
const providerFile = path.join(sp.tmp, "provider.js");
const previewFile = path.join(sp.tmp, "preview.js");
/** The idle-release hooks, when the code has them (it has not before item 6). */
const sheetIdle = () => require(providerFile).sheetIdleForTesting;
const previewIdle = () => require(previewFile).previewIdleForTesting;

const dir = fs.mkdtempSync(path.join(sp.tmp, "soak-"));
execFileSync(process.execPath, [__filename, "--make-files", dir], { stdio: "inherit" });
const files = {
  csv: path.join(dir, "day.csv"),
  xlsx: path.join(dir, "day.xlsx"),
  reload: path.join(dir, "reload.xlsx"),
  mat: path.join(dir, "day.mat"),
  docx: path.join(dir, "day.docx"),
  pptx: path.join(dir, "day.pptx"),
};
const XLSX_A = fs.readFileSync(path.join(dir, "a.xlsx"));
const XLSX_B = fs.readFileSync(path.join(dir, "b.xlsx"));

// Every watcher, to count those left open and the listeners left on them (resetFake forgets them).
const vscode = require.cache.vscode.exports;
const watchers = [];
const makeWatcher = vscode.workspace.createFileSystemWatcher;
vscode.workspace.createFileSystemWatcher = (pattern) => {
  const w = makeWatcher(pattern);
  watchers.push(sp.fake.watchers[sp.fake.watchers.length - 1]);
  return w;
};
/** Every sheet document opened, held weakly: those not collected after GC are counted. */
const documents = [];
/** Time to open the .csv each round, in ms: after a release this includes loading workbook.js again. */
const openMs = [];

// The idle variant: the release checks run on real timers shortened to IDLE_MS, when the code has
// them; each round ends with a gap of 5 x IDLE_MS (two checks: the first sees the round's uses).
if (IDLE) {
  const short = { setTimeout: (f) => setTimeout(f, IDLE_MS).unref(), clearTimeout: (t) => clearTimeout(t) };
  sheetIdle()?.timers(short);
  previewIdle()?.timers(short);
}
const idleGap = () => wait(IDLE_MS * 5);

const wait = (ms) => new Promise((r) => setTimeout(r, ms));
async function until(cond, what, ms = 20000) {
  for (const t = Date.now(); !cond(); ) {
    if (Date.now() - t > ms) throw new Error(`timed out waiting for ${what}`);
    await wait(5);
  }
}

/** Open, edit one cell, save and close a sheet file. */
async function sheetDay(file, round) {
  const t = performance.now();
  const s = await sp.open(undefined, path.basename(file), { file, provider: sheetProvider });
  if (file === files.csv) openMs.push(performance.now() - t);
  documents.push(new WeakRef(s.doc));
  await s.send({ type: "ready" });
  await s.edit(0, 1, 1, `edited ${round}`);
  await s.save();
  const posted = s.posts.find((m) => m.type === "init");
  s.close();
  s.doc.dispose();
  return posted;
}

/** Open an .xlsx, change it on disk, wait for the reload, close. */
async function reloadDay(round) {
  fs.writeFileSync(files.reload, round % 2 ? XLSX_B : XLSX_A);
  const s = await sp.open(undefined, "reload.xlsx", { file: files.reload, provider: sheetProvider });
  documents.push(new WeakRef(s.doc));
  await s.send({ type: "ready" });
  fs.writeFileSync(files.reload, round % 2 ? XLSX_A : XLSX_B);
  const w = sp.fake.watchers.find((x) => x.folder === dir && !x.disposed);
  const before = sp.fake.status.length;
  w.change.fire(sp.Uri.file(files.reload));
  await until(() => sp.fake.status.slice(before).some((t) => t.startsWith("Reloaded")), "the reload");
  s.close();
  s.doc.dispose();
}

async function docxDay(round) {
  const p = await sp.openPreview(files.docx, undefined, previewProvider);
  await p.send({ type: "ready" });
  await p.send({ type: "docxParas" });
  const list = p.posted.find((m) => m.type === "docxParas");
  await p.send({ type: "docxSave", edits: { 0: `Paragraph 1, edit ${round}.` }, digest: list.digest });
  await until(() => p.posted.some((m) => m.type === "docxSaved"), "the docx save");
  if (!p.posted.find((m) => m.type === "docxSaved").ok) throw new Error("the docx save failed");
  p.close();
}

async function pptxDay() {
  // Told before every deck that PowerPoint is not here (a released pptx.js forgets it), so the
  // preview shows the slide text and nothing starts PowerPoint.
  sp.setPptxHost({ kind: "unavailable", reason: "PowerPoint isn't available here (soak)" });
  const p = await sp.openPreview(files.pptx, undefined, previewProvider);
  await p.send({ type: "ready" });
  await until(() => p.posted.length > 0, "the slide text");
  if (p.posted[0].type !== "outline") throw new Error(`the deck did not show its slide text: ${p.posted[0].type}`);
  p.close();
}

// The grid's own page, for Find.
const dom = installDom({
  ids: ["grid-wrap", "grid", "tabs", "filename", "status", "search", "matches", "matlabBtn", "fx", "fname", "addRow", "addCol", "delRow", "delCol", "notice"],
  tags: { search: "input", fx: "input", matlabBtn: "button" },
});
require(path.join(repo, "test", "helpers", "bundle.js")).loadTs("src/webview/grid.ts");
async function findDay(init) {
  await dom.message(init);
  const search = dom.document.getElementById("search");
  search.value = "item 1";
  dom.fire(search, "input");
  await flush();
  search.value = "";
  dom.fire(search, "input");
  await flush();
}

const planted = [];
async function round(n) {
  progressShown.push(...sp.fake.progress);
  progressShown.splice(0, progressShown.length, ...progressShown.filter((p) => p.listening() > 0));
  sp.resetFake();
  if (PENDING) sp.fake.replies = pendingReplies;
  watchers.splice(0, watchers.length, ...watchers.filter((w) => !w.disposed));
  documents.splice(0, documents.length, ...documents.filter((d) => d.deref() !== undefined));
  await sheetDay(files.csv, n);
  const init = await sheetDay(files.xlsx, n);
  await sheetDay(files.mat, n);
  await reloadDay(n);
  await docxDay(n);
  await pptxDay();
  if (init) await findDay(init);
  dom.posted.length = 0;
  // 12,800 numbers: 100 KB of heap kept each round.
  if (PLANT) {
    planted.push(Array.from({ length: 12_800 }, (_, i) => i + n + 0.5));
    // And a watcher with a listener, never disposed.
    vscode.workspace.createFileSystemWatcher(new vscode.RelativePattern(sp.Uri.file(dir), `planted-${n}`)).onDidChange(() => {});
  }
  if (IDLE) await idleGap();
}

/** The extension's child processes alive (Linux; elsewhere 0), with their commands when `names` is set. */
function childProcesses(names) {
  if (process.platform !== "linux") return 0;
  const found = [];
  let n = 0;
  for (const pid of fs.readdirSync("/proc")) {
    if (!/^\d+$/.test(pid)) continue;
    try {
      const stat = fs.readFileSync(`/proc/${pid}/stat`, "utf8");
      if (Number(stat.slice(stat.lastIndexOf(")") + 2).split(" ")[1]) !== process.pid) continue;
      // esbuild's own service, which bundling the providers started, is not the extension's.
      const cmd = fs.readFileSync(`/proc/${pid}/cmdline`, "utf8").replace(/\0/g, " ");
      if (/esbuild --service/.test(cmd)) continue;
      n++;
      if (names) found.push(cmd.slice(0, 120));
    } catch {
      /* gone */
    }
  }
  return names ? found : n;
}

async function measure() {
  for (let i = 0; i < 4; i++) {
    global.gc();
    await new Promise((r) => setImmediate(r));
  }
  const m = process.memoryUsage();
  // Through the module cache: a reference here would keep a released workbook.js alive.
  const state = require.cache[sp.workbookFile]?.exports.readState() ?? { running: false, waiting: 0 };
  return {
    heapUsedMb: m.heapUsed / MB,
    externalMb: m.external / MB,
    arrayBuffersMb: m.arrayBuffers / MB,
    activeResources: process.getActiveResourcesInfo().filter((r) => r !== "TTYWrap").length,
    childProcesses: childProcesses(),
    watchersOpen: watchers.filter((w) => !w.disposed).length,
    watcherListeners: watchers.filter((w) => !w.disposed).reduce((a, w) => a + w.change.listeners.length + w.create.listeners.length, 0),
    readsQueued: (state.running ? 1 : 0) + (state.waiting ?? 0),
    documentsAlive: documents.filter((d) => d.deref() !== undefined).length,
    progressListeners: [...progressShown, ...sp.fake.progress].reduce((a, p) => a + p.listening(), 0),
    modulesLoaded: [sp.workbookFile, path.join(sp.tmp, "docxedit.js"), path.join(sp.tmp, "pptx.js")].filter((f) => require.cache[f]).length,
    extensionModules: Object.keys(require.cache).filter((k) => k.startsWith(sp.tmp)).length,
  };
}

(async () => {
  const series = Object.fromEntries(Object.keys(MEASURES).map((k) => [k, []]));
  const start = await measure();
  const t0 = Date.now();
  let firstRoundMs = 0;
  for (let n = 0; n < ROUNDS; n++) {
    const t = Date.now();
    await round(n);
    if (n === 0) firstRoundMs = Date.now() - t;
    const m = await measure();
    for (const k of Object.keys(series)) series[k].push(m[k]);
  }
  if (!JSON_OUT) console.log("child processes at the end:", JSON.stringify(childProcesses(true)));
  const extra = {
    heapAfterActivationMb: start.heapUsedMb,
    medianCsvOpenMs: median(openMs),
    heapAfterFirstRoundMb: series.heapUsedMb[0],
    firstRoundMs,
    meanRoundMs: (Date.now() - t0) / ROUNDS,
  };
  const sum = summary(series);
  if (JSON_OUT) {
    console.log(JSON.stringify({ summary: sum, extra }));
  } else {
    const grows = report(sum, `${ROUNDS} rounds${IDLE ? " (idle variant)" : ""}${PENDING ? " (replies left pending)" : ""}${PLANT ? " with a planted leak" : ""}`);
    console.log("\n" + Object.entries(extra).map(([k, v]) => `${k}: ${v.toFixed(2)}`).join("\n"));
    process.exitCode = grows ? 1 : 0;
  }
  await sp.cleanup();
  process.exit(process.exitCode ?? 0);
})().catch(async (err) => {
  console.error(err);
  await sp.cleanup().catch(() => {});
  process.exit(2);
});

function makeFiles(out) {
  const XLSX = require("xlsx");
  const { zipSync, strToU8 } = require("fflate");
  function xlsxBytes(rows, seed) {
    const aoa = [["id", "name", "qty", "price", "total"]];
    for (let r = 1; r <= rows; r++) aoa.push([r, `item ${r}`, (r * seed) % 97, ((r * 7) % 50) + 0.5, { f: `C${r + 1}*D${r + 1}` }]);
    const book = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(book, XLSX.utils.aoa_to_sheet(aoa), "Data");
    return new Uint8Array(XLSX.write(book, { type: "buffer", bookType: "xlsx" }));
  }
  function csvBytes() {
    let s = "id,name,qty\n";
    for (let r = 1; r <= 2000; r++) s += `${r},item ${r},${r % 37}\n`;
    return Buffer.from(s);
  }
  /** A MAT v5 file with one double matrix `v` of rows x cols. */
  function matBytes(rows, cols) {
    const header = Buffer.alloc(128, 0x20);
    header.write("MATLAB 5.0 MAT-file, generated", 0);
    header.writeUInt16LE(0x0100, 124);
    header.write("IM", 126);
    const el = (type, data) => {
      const pad = (8 - (data.length % 8)) % 8;
      const tag = Buffer.alloc(8);
      tag.writeUInt32LE(type, 0);
      tag.writeUInt32LE(data.length, 4);
      return Buffer.concat([tag, data, Buffer.alloc(pad)]);
    };
    const flags = Buffer.alloc(8);
    flags.writeUInt32LE(6, 0); // mxDOUBLE_CLASS
    const dims = Buffer.alloc(8);
    dims.writeInt32LE(rows, 0);
    dims.writeInt32LE(cols, 4);
    const data = Buffer.alloc(rows * cols * 8);
    for (let i = 0; i < rows * cols; i++) data.writeDoubleLE(i * 0.5, i * 8);
    const body = Buffer.concat([el(6, flags), el(5, dims), el(1, Buffer.from("v")), el(9, data)]);
    return Buffer.concat([header, el(14, body)]);
  }
  function docxBytes() {
    const w = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"';
    const paras = Array.from({ length: 40 }, (_, i) => `<w:p><w:r><w:t>Paragraph ${i + 1} of a generated document.</w:t></w:r></w:p>`).join("");
    return zipSync({
      "[Content_Types].xml": strToU8(
        '<?xml version="1.0" encoding="UTF-8"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' +
          '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/>' +
          '<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>',
      ),
      "_rels/.rels": strToU8(
        '<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
          '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>',
      ),
      "word/document.xml": strToU8(`<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document ${w}><w:body>${paras}</w:body></w:document>`),
    });
  }
  function pptxBytes() {
    const NS =
      'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" ' +
      'xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"';
    const REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide";
    const rels = (entries) =>
      '<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
      entries.map(([id, type, target]) => `<Relationship Id="${id}" Type="${type}" Target="${target}"/>`).join("") +
      "</Relationships>";
    const files = {};
    const ids = [];
    for (let i = 1; i <= 10; i++) {
      files[`ppt/slides/slide${i}.xml`] = strToU8(
        `<?xml version="1.0" encoding="UTF-8"?><p:sld ${NS}><p:cSld><p:spTree><p:sp><p:nvSpPr><p:cNvPr id="2" name="t"/><p:cNvSpPr/><p:nvPr><p:ph type="title"/></p:nvPr></p:nvSpPr>` +
          `<p:spPr/><p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:t>Slide ${i}</a:t></a:r></a:p></p:txBody></p:sp></p:spTree></p:cSld></p:sld>`,
      );
      ids.push([`rId${i}`, REL, `slides/slide${i}.xml`]);
    }
    files["ppt/presentation.xml"] = strToU8(
      `<?xml version="1.0" encoding="UTF-8"?><p:presentation ${NS}><p:sldIdLst>${ids.map(([id], i) => `<p:sldId id="${256 + i}" r:id="${id}"/>`).join("")}</p:sldIdLst></p:presentation>`,
    );
    files["ppt/_rels/presentation.xml.rels"] = strToU8(rels(ids));
    files["_rels/.rels"] = strToU8(rels([["rId1", "http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument", "ppt/presentation.xml"]]));
    files["[Content_Types].xml"] = strToU8(
      '<?xml version="1.0" encoding="UTF-8"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' +
        '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/></Types>',
    );
    return zipSync(files);
  }


  const write = (name, bytes) => fs.writeFileSync(path.join(out, name), bytes);
  const a = xlsxBytes(3000, 3);
  write("a.xlsx", a);
  write("b.xlsx", xlsxBytes(3000, 5));
  write("day.xlsx", a);
  write("reload.xlsx", a);
  write("day.csv", csvBytes());
  write("day.mat", matBytes(200, 20));
  write("day.docx", docxBytes());
  write("day.pptx", pptxBytes());
}
