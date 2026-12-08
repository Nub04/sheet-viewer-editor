"use strict";
// The Word "Edit text" wiring in src/preview/provider.ts, with a stubbed
// `vscode`: undo offers hold a ticket rather than the previous file, an older
// offer answers "superseded", closing the preview releases the kept bytes,
// and an undo cut short by a full disk can be tried again.
const { test, before, after } = require("node:test");
const assert = require("node:assert/strict");
const fs = require("fs");
const os = require("os");
const path = require("path");
const Module = require("module");
const { run, para, buildDocx } = require("./docx-fixtures.js");
const edit = require("../dist/docxedit.js");

const repo = path.join(__dirname, "..");
const tmpRoot = fs.mkdtempSync(path.join(os.tmpdir(), "sve-docx-provider-"));

/**
 * A file Uri as VS Code makes one: `fsPath` in the system's form, `path` always with "/" (on
 * Windows "/c:/folder/name.docx"), which the provider takes the file's name from.
 */
const WINDOWS = process.platform === "win32";
const posixOf = (fsPath) => (WINDOWS ? "/" + fsPath.replace(/\\/g, "/").replace(/^([A-Za-z]):/, (m, d) => `${d.toLowerCase()}:`) : fsPath);
const fsPathOf = (posix) => (WINDOWS ? posix.replace(/^\/([A-Za-z]):/, "$1:").replace(/\//g, "\\") : posix);
class Uri {
  constructor(fsPath, posix = posixOf(fsPath)) {
    this.scheme = "file";
    this.fsPath = fsPath;
    this.path = posix;
  }
  static file(p) {
    return new Uri(p);
  }
  static joinPath(base, ...parts) {
    return new Uri(path.join(base.fsPath, ...parts));
  }
  static parse(s) {
    return new Uri(s, s);
  }
  with({ path: p }) {
    return new Uri(fsPathOf(p), p);
  }
  toString() {
    return `file://${this.fsPath}`;
  }
}

/** Every notification shown, with a way to answer it. */
const notices = [];
function notify(kind) {
  return (message, ...items) =>
    new Promise((resolve) => {
      notices.push({ kind, message, items, answer: resolve });
    });
}
let writeHook;
const vscodeStub = {
  Uri,
  RelativePattern: class {},
  ProgressLocation: { Notification: 15 },
  workspace: {
    fs: {
      stat: async (u) => ({ mtime: 0, size: fs.statSync(u.fsPath).size, type: 1 }),
      readFile: async (u) => new Uint8Array(fs.readFileSync(u.fsPath)),
      writeFile: async (u, data) => {
        if (writeHook) return writeHook(u, data);
        fs.writeFileSync(u.fsPath, data);
      },
      delete: async () => {},
    },
    createFileSystemWatcher: () => ({ onDidChange: () => {}, onDidCreate: () => {}, dispose: () => {} }),
  },
  window: {
    showErrorMessage: notify("error"),
    showInformationMessage: notify("info"),
    showWarningMessage: notify("warning"),
    withProgress: async (_opts, task) => task({ report: () => {} }, { isCancellationRequested: false }),
  },
  commands: { executeCommand: async () => {} },
  env: { openExternal: async () => true },
};

let PreviewProvider;
let restoreLoad;
before(async () => {
  const out = path.join(tmpRoot, "provider-under-test.js");
  await require("esbuild").build({
    entryPoints: [path.join(repo, "src/preview/provider.ts")],
    bundle: true,
    platform: "node",
    format: "cjs",
    target: "node18",
    external: ["vscode"],
    outfile: out,
    logLevel: "error",
  });
  // The provider loads the Word editor from its own folder on first use.
  fs.copyFileSync(path.join(repo, "dist", "docxedit.js"), path.join(tmpRoot, "docxedit.js"));
  const original = Module._load;
  Module._load = function (request, ...rest) {
    return request === "vscode" ? vscodeStub : original.call(this, request, ...rest);
  };
  restoreLoad = () => (Module._load = original);
  ({ PreviewProvider } = require(out));
});
after(() => {
  restoreLoad?.();
  fs.rmSync(tmpRoot, { recursive: true, force: true });
});

const tick = () => new Promise((r) => setTimeout(r, 20));

async function openDocx(name, bytes) {
  const file = path.join(tmpRoot, name);
  fs.writeFileSync(file, bytes);
  const dir = fs.mkdtempSync(path.join(tmpRoot, "panel-"));
  const context = { globalStorageUri: Uri.file(path.join(dir, "gs")), extensionUri: Uri.file(path.join(dir, "ext")) };
  const posted = [];
  const disposers = [];
  let onMessage;
  const panel = {
    webview: {
      html: "",
      options: {},
      cspSource: "vscode-resource:",
      postMessage: async (m) => (posted.push(m), true),
      asWebviewUri: (u) => ({ toString: () => `vscode-resource:${u.fsPath}` }),
      onDidReceiveMessage: (fn) => ((onMessage = fn), { dispose() {} }),
    },
    onDidDispose: (fn) => (disposers.push(fn), { dispose() {} }),
  };
  const provider = new PreviewProvider(context);
  await provider.resolveCustomEditor(provider.openCustomDocument(Uri.file(file)), panel);
  const send = (m) => onMessage(m);
  const save = async (text) => {
    await send({ type: "docxParas" });
    const digest = posted.filter((m) => m.type === "docxParas").at(-1).digest;
    await send({ type: "docxSave", edits: { 0: text }, digest });
    return notices.at(-1);
  };
  const texts = async () => (await edit.listParas(new Uint8Array(fs.readFileSync(file)))).map((p) => p.text);
  return { file, posted, send, save, texts, close: () => disposers.forEach((fn) => fn()) };
}

test("only the latest save can be undone, and closing the preview ends the undo offers", async () => {
  const doc = await openDocx("a.docx", buildDocx(para(run("Version zero"))));
  const first = await doc.save("Version one");
  const second = await doc.save("Version two");
  assert.deepEqual([first.message, second.message], ["Saved a.docx.", "Saved a.docx."]);
  first.answer("Undo save");
  await tick();
  assert.equal(notices.at(-1).message, "Only the most recent save can be undone.");
  assert.deepEqual(await doc.texts(), ["Version two"]);
  doc.close();
  second.answer("Undo save");
  await tick();
  assert.match(notices.at(-1).message, /was closed, so its save can no longer be undone/);
  assert.deepEqual(await doc.texts(), ["Version two"]);
});

test("an undo cut short by a full disk can be tried again and brings the file back", async () => {
  const original = buildDocx(para(run("Good original")));
  const doc = await openDocx("b.docx", original);
  const saved = await doc.save("Unwanted edit");
  writeHook = (u, data) => {
    fs.writeFileSync(u.fsPath, data.slice(0, data.length >> 1));
    throw new Error("ENOSPC: no space left on device");
  };
  saved.answer("Undo save");
  await tick();
  const failure = notices.at(-1);
  assert.equal(failure.kind, "error");
  assert.deepEqual(failure.items, ["Try again"]);
  writeHook = undefined; // the user frees space
  failure.answer("Try again");
  await tick();
  assert.deepEqual(await doc.texts(), ["Good original"]);
  assert.equal(notices.at(-1), failure, "no further warning: the restore went through");
});

test("an undo cut short by a full disk, then the preview closed: \"Try again\" still brings the file back", async () => {
  const original = buildDocx(para(run("Good original")));
  const doc = await openDocx("d.docx", original);
  const saved = await doc.save("Unwanted edit");
  writeHook = (u, data) => {
    fs.writeFileSync(u.fsPath, data.slice(0, 10));
    throw new Error("ENOSPC: no space left on device");
  };
  saved.answer("Undo save");
  await tick();
  const failure = notices.at(-1);
  assert.deepEqual(failure.items, ["Try again"]);
  assert.equal(fs.statSync(doc.file).size, 10, "the file is left cut short");
  writeHook = undefined;
  doc.close();
  failure.answer("Try again");
  await tick();
  assert.deepEqual(await doc.texts(), ["Good original"]);
  assert.match(notices.at(-1).message, /^Restored the previous version of d\.docx\.$/);
});

test("after a save fails partway and the preview is closed, \"Restore previous version\" still restores the file", async () => {
  const original = buildDocx(para(run("Good original")));
  const doc = await openDocx("c.docx", original);
  writeHook = (u, data) => {
    fs.writeFileSync(u.fsPath, data.slice(0, 64));
    throw new Error("ENOSPC: no space left on device");
  };
  await doc.send({ type: "docxParas" });
  const digest = doc.posted.filter((m) => m.type === "docxParas").at(-1).digest;
  await doc.send({ type: "docxSave", edits: { 0: "Edited" }, digest });
  writeHook = undefined;
  const offer = notices.find((n) => n.items.includes("Restore previous version"));
  assert.ok(offer, "a restore is offered");
  assert.equal(fs.statSync(doc.file).size, 64, "the file is left cut short");
  doc.close();
  offer.answer("Restore previous version");
  await tick();
  assert.deepEqual(await doc.texts(), ["Good original"]);
  assert.match(notices.at(-1).message, /^Restored the previous version of c\.docx\.$/);
});
