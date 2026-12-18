"use strict";
// Tests for the spreadsheet editor provider (src/sheet/provider.ts) against a
// small stand-in for the vscode module: undo and redo of a cell edit send a
// cell diff instead of the whole model, a row insert that moves cells asks
// before it runs, and a save that would lose formatting asks before writing.
// The provider is bundled here with esbuild into a temporary folder, next to
// copies of dist/workbook.js, the reader (dist/workbookReader.js, dist/workbookReadThread.js) and dist/formula.js.
const test = require("node:test");
const assert = require("node:assert/strict");
const fs = require("fs");
const os = require("os");
const path = require("path");
const Module = require("module");
const esbuild = require("esbuild");
const fx = require("./xlsx-fixtures.js");

// ------------------------------------------------------------ fake vscode

class Uri {
  constructor(p) {
    this.fsPath = p;
    this.path = p;
    this.scheme = "file";
  }
  static file(p) {
    return new Uri(p);
  }
  static parse(s) {
    return new Uri(s.replace(/^file:\/\//, ""));
  }
  static joinPath(u, ...s) {
    return new Uri(path.join(u.fsPath, ...s));
  }
  toString() {
    return "file://" + this.fsPath;
  }
}

class EventEmitter {
  constructor() {
    this.listeners = [];
    this.event = (f) => {
      this.listeners.push(f);
      return { dispose: () => (this.listeners = this.listeners.filter((x) => x !== f)) };
    };
  }
  fire(e) {
    for (const f of this.listeners) f(e);
  }
  dispose() {
    this.listeners = [];
  }
}

const fake = {
  /** Every warning shown: { message, modal, items }. */
  warnings: [],
  /** What the next modal warnings answer, in order; undefined dismisses. */
  answers: [],
  writes: 0,
};

const vscodeStub = {
  Uri,
  EventEmitter,
  workspace: {
    fs: {
      readFile: async (u) => new Uint8Array(fs.readFileSync(u.fsPath)),
      writeFile: async (u, b) => {
        fake.writes++;
        fs.writeFileSync(u.fsPath, b);
      },
      delete: async (u) => fs.unlinkSync(u.fsPath),
      stat: async (u) => {
        const st = fs.statSync(u.fsPath);
        return { mtime: st.mtimeMs, size: st.size, type: 1 };
      },
    },
    // Each open sheet watches its folder; these tests never fire it.
    createFileSystemWatcher: () => ({ onDidChange: () => ({ dispose() {} }), onDidCreate: () => ({ dispose() {} }), dispose() {} }),
  },
  RelativePattern: class {
    constructor(base, pattern) {
      this.baseUri = base;
      this.pattern = pattern;
    }
  },
  window: {
    showWarningMessage: async (message, ...rest) => {
      const modal = typeof rest[0] === "object" && rest[0] !== null && rest[0].modal === true;
      const items = rest.filter((x) => typeof x === "string");
      fake.warnings.push({ message, modal, items });
      return modal ? fake.answers.shift() : undefined;
    },
    terminals: [],
    // A read that runs over 2 s shows a notification (see provider.ts's readWithProgress).
    withProgress: (options, task) => Promise.resolve(task({ report() {} }, { isCancellationRequested: false, onCancellationRequested: () => ({ dispose() {} }) })),
  },
  ProgressLocation: { Notification: 15 },
  CancellationError: class CancellationError extends Error {},
  commands: { executeCommand: async () => {} },
  extensions: { getExtension: () => undefined },
  env: {},
};

// ------------------------------------------------------------ build

const tmp = fs.mkdtempSync(path.join(os.tmpdir(), "sve-xlsx-provider-"));
const root = path.join(__dirname, "..");
esbuild.buildSync({
  entryPoints: [path.join(root, "src/sheet/provider.ts")],
  bundle: true,
  platform: "node",
  format: "cjs",
  target: "node18",
  outfile: path.join(tmp, "provider.js"),
  external: ["vscode"],
  logLevel: "error",
});
fs.copyFileSync(path.join(root, "dist/workbook.js"), path.join(tmp, "workbook.js"));
fs.copyFileSync(path.join(root, "dist/formula.js"), path.join(tmp, "formula.js"));
for (const f of ["workbookReader.js", "workbookReadThread.js", "workbookWriter.js"]) fs.copyFileSync(path.join(root, "dist", f), path.join(tmp, f));

const resolve = Module._resolveFilename;
Module._resolveFilename = function (request, ...rest) {
  if (request === "vscode") return "vscode";
  return resolve.call(this, request, ...rest);
};
require.cache.vscode = { id: "vscode", filename: "vscode", loaded: true, exports: vscodeStub };
const { SheetEditorProvider } = require(path.join(tmp, "provider.js"));

// A reader child runs in this folder (its own), and Windows does not remove a folder a process
// runs in: so first the reads end (stopped, and their children gone).
test.after(async () => {
  const wb = require(path.join(tmp, "workbook.js"));
  wb.stopAllReads();
  for (let i = 0; i < 500 && (wb.readState().running || wb.readState().waiting); i++) await new Promise((r) => setTimeout(r, 10));
  fs.rmSync(tmp, { recursive: true, force: true, maxRetries: 10, retryDelay: 100 });
});

/** Open a copy of `bytes` in a provider with a fake webview panel. */
async function open(bytes, name = "book.xlsx") {
  const file = path.join(tmp, `${Math.random().toString(36).slice(2)}-${name}`);
  fs.writeFileSync(file, bytes);
  const provider = new SheetEditorProvider({ extensionUri: Uri.file(root) });
  const doc = await provider.openCustomDocument(Uri.file(file), {});
  const edits = [];
  doc.onDidChangeCustomDocument((e) => edits.push(e));
  const posted = [];
  const onMessage = new EventEmitter();
  const panel = {
    webview: {
      options: {},
      html: "",
      cspSource: "vscode-resource:",
      asWebviewUri: (u) => u,
      postMessage: (m) => {
        posted.push(m);
        return Promise.resolve(true);
      },
      onDidReceiveMessage: onMessage.event,
    },
    active: true,
    onDidChangeViewState: () => ({ dispose() {} }),
    onDidDispose: () => ({ dispose() {} }),
  };
  await provider.resolveCustomEditor(doc, panel);
  const send = async (msg) => {
    onMessage.fire(msg);
    // Let an async handler (a confirm) finish.
    await new Promise((r) => setImmediate(r));
  };
  return { file, provider, doc, edits, posted, send };
}

function reset() {
  fake.warnings.length = 0;
  fake.answers.length = 0;
  fake.writes = 0;
}

// ------------------------------------------------------------ tests

test("undo and redo of a cell edit post only the changed cell", async () => {
  reset();
  const { doc, edits, posted, send } = await open(fx.buildWorkbook());
  await send({ type: "ready" });
  assert.equal(posted.filter((m) => m.type === "init").length, 1);
  await send({ type: "editCell", sheet: 0, row: 1, col: 0, value: "99" });
  assert.equal(doc.model.sheets[0].cells[1][0], "99");
  posted.length = 0;
  edits[0].undo();
  assert.deepEqual(posted, [{ type: "cells", sheet: 0, updates: [[1, 0, "2"]] }]);
  assert.equal(doc.model.sheets[0].cells[1][0], "2");
  posted.length = 0;
  edits[0].redo();
  assert.deepEqual(posted, [{ type: "cells", sheet: 0, updates: [[1, 0, "99"]] }]);
});

test("paste undo restores the sheet without holding sheet copies, and resends the model", async () => {
  reset();
  const { doc, edits, posted, send } = await open(fx.buildWorkbook());
  const before = JSON.stringify(doc.model.sheets[0].cells);
  await send({ type: "paste", sheet: 0, row: 4, col: 2, values: [["a", "b"], ["c"], ["d"]] });
  assert.equal(doc.model.sheets[0].cells[6][2], "d");
  posted.length = 0;
  edits[0].undo();
  assert.equal(JSON.stringify(doc.model.sheets[0].cells), before);
  assert.equal(posted[0].type, "init");
});

test("a row insert that moves cells in an xlsx asks first; No leaves the sheet as it was", async () => {
  reset();
  const { doc, edits, send } = await open(fx.buildWorkbook());
  const rows = doc.model.sheets[0].cells.length;
  fake.answers.push(undefined);
  await send({ type: "structural", sheet: 0, op: "addRow", index: 2 });
  assert.equal(fake.warnings.length, 1);
  assert.ok(fake.warnings[0].modal);
  assert.match(fake.warnings[0].message, /rebuild .*merged cells.*charts/);
  assert.equal(doc.model.sheets[0].cells.length, rows);
  assert.equal(edits.length, 0);

  // Continue runs it; the next op and the save do not ask again.
  fake.answers.push("Continue");
  await send({ type: "structural", sheet: 0, op: "addRow", index: 2 });
  assert.equal(doc.model.sheets[0].cells.length, rows + 1);
  await send({ type: "structural", sheet: 0, op: "delCol", index: 0 });
  await doc.save();
  assert.equal(fake.warnings.length, 2);
  assert.equal(fake.writes, 1);
});

test("appending a row moves no cells and does not ask", async () => {
  reset();
  const { doc, send } = await open(fx.buildWorkbook());
  const rows = doc.model.sheets[0].cells.length;
  await send({ type: "structural", sheet: 0, op: "addRow" });
  assert.equal(fake.warnings.length, 0);
  assert.equal(doc.model.sheets[0].cells.length, rows + 1);
});

test("a save that would lose formatting asks before writing; cancelling writes nothing", async () => {
  reset();
  const orig = fx.buildWorkbook({ table: true });
  const { file, provider, doc } = await open(orig);
  provider.editCell(doc, 0, 0, 0, "Customer"); // a table header: cannot be patched
  fake.answers.push(undefined);
  await assert.rejects(doc.save(), /Save cancelled/);
  assert.equal(fake.writes, 0);
  assert.deepEqual(new Uint8Array(fs.readFileSync(file)), orig);

  fake.answers.push("Save anyway");
  await doc.save();
  assert.equal(fake.writes, 1);
  // Accepted once per document.
  provider.editCell(doc, 0, 1, 0, "7");
  await doc.save();
  assert.equal(fake.warnings.filter((w) => w.modal).length, 2);
  assert.equal(fake.writes, 2);
});

test("Save As another workbook type asks separately from an in-place rebuild", async () => {
  reset();
  const { file, provider, doc, send } = await open(fx.buildWorkbook());
  fake.answers.push("Continue");
  await send({ type: "structural", sheet: 0, op: "addRow", index: 1 });
  const target = Uri.file(file.replace(/\.xlsx$/, ".xlsm"));
  fake.answers.push(undefined);
  await assert.rejects(provider.saveCustomDocumentAs(doc, target), /Save cancelled/);
  assert.equal(fs.existsSync(target.fsPath), false);
  assert.match(fake.warnings[1].message, /\.xlsx workbook as \.xlsm/);
  fake.answers.push("Save anyway");
  await provider.saveCustomDocumentAs(doc, target);
  assert.equal(fs.existsSync(target.fsPath), true);
  void provider;
});

test("a hot-exit backup after a lossy edit never asks and is always written", async () => {
  reset();
  const { file, provider, doc } = await open(fx.buildWorkbook({ table: true }));
  provider.editCell(doc, 0, 0, 0, "Customer"); // a table header: a save would ask
  const destination = Uri.file(file + ".backup");
  const backup = await provider.backupCustomDocument(doc, { destination });
  assert.equal(fake.warnings.length, 0);
  assert.ok(fs.statSync(destination.fsPath).size > 0);
  await backup.delete();
});

test("an ordinary save of a patched cell asks nothing", async () => {
  reset();
  const { provider, doc } = await open(fx.buildWorkbook());
  provider.editCell(doc, 0, 1, 0, "7");
  await doc.save();
  assert.equal(fake.warnings.length, 0);
  assert.equal(fake.writes, 1);
});

// ------------------------------------------------------------ fixes from verification

test("undo after File: Revert changes the reverted model, so the webview and the saved file agree", async () => {
  reset();
  const { file, doc, edits, posted, send } = await open(fx.buildWorkbook());
  await send({ type: "editCell", sheet: 0, row: 1, col: 0, value: "111" });
  await doc.save();
  await send({ type: "editCell", sheet: 0, row: 1, col: 1, value: "222" });
  await doc.revert();
  assert.equal(doc.model.sheets[0].cells[1][0], "111");
  posted.length = 0;
  // VS Code keeps the edits up to the save point after a revert, so Ctrl+Z reaches the first one.
  edits[0].undo();
  assert.deepEqual(posted, [{ type: "cells", sheet: 0, updates: [[1, 0, "2"]] }]);
  assert.equal(doc.model.sheets[0].cells[1][0], "2");
  await doc.save();
  const saved = await require(path.join(tmp, "workbook.js")).parseModel(new Uint8Array(fs.readFileSync(file)), "xlsx");
  assert.equal(saved.sheets[0].cells[1][0], "2");
});

test("paste undo and redo around an edit that grew the sheet: every redo works", async () => {
  reset();
  const { doc, edits, send } = await open(fx.buildWorkbook());
  const rows = doc.model.sheets[0].cells.length;
  await send({ type: "paste", sheet: 0, row: 0, col: 0, values: [["p"]] });
  await send({ type: "editCell", sheet: 0, row: rows + 3, col: 1, value: "far" });
  assert.equal(doc.model.sheets[0].cells.length, rows + 4);
  edits[1].undo();
  // The edit takes back the rows it added.
  assert.equal(doc.model.sheets[0].cells.length, rows);
  edits[0].undo();
  edits[0].redo();
  edits[1].redo();
  assert.equal(doc.model.sheets[0].cells[rows + 3][1], "far");
  assert.equal(doc.model.sheets[0].cells[0][0], "p");
});

test("a row insert in an xlsx adjusts the formulas, and undo restores them", async () => {
  reset();
  const { doc, edits, send } = await open(fx.buildWorkbook());
  fake.answers.push("Continue");
  await send({ type: "structural", sheet: 0, op: "addRow", index: 0 });
  const cells = () => doc.model.sheets[0].cells;
  assert.deepEqual(cells()[2].slice(0, 3), ["2", "1.5", "=A3*B3"]);
  assert.equal(doc.model.sheets[0].shifts, 1);
  edits[0].undo();
  assert.deepEqual(cells()[1].slice(0, 3), ["2", "1.5", "=A2*B2"]);
  assert.equal(doc.model.sheets[0].shifts, 0);
  // Back as opened: the save patches (no question) and returns the original bytes.
  await doc.save();
  assert.equal(fake.warnings.length, 1);
});

test("an insert taken back by a delete, then an edit, saves as a patch without asking again", async () => {
  reset();
  const { doc, send } = await open(fx.buildWorkbook());
  fake.answers.push("Continue");
  await send({ type: "structural", sheet: 0, op: "addRow", index: 1 });
  await send({ type: "structural", sheet: 0, op: "delRow", index: 1 });
  await send({ type: "editCell", sheet: 0, row: 1, col: 0, value: "42" });
  assert.equal(doc.model.sheets[0].shifts, 0);
  await doc.save();
  // Only the confirm before the insert; the save itself reports no lost formatting.
  assert.equal(fake.warnings.length, 1);
  assert.equal(fake.writes, 1);
});
