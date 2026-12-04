"use strict";
// Loads src/sheet/provider.ts against a small stand-in for the vscode module,
// the same way test/xlsx-provider.test.js does, so save-path tests can drive
// edits, undo, redo, paste and row/column ops exactly as the webview sends
// them and then call the real save. Used by csv-save.test.js and mat-save.test.js.
const fs = require("fs");
const os = require("os");
const path = require("path");
const Module = require("module");
const esbuild = require("esbuild");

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

const fake = { warnings: [], answers: [] };

const vscodeStub = {
  Uri,
  EventEmitter,
  workspace: {
    fs: {
      readFile: async (u) => new Uint8Array(fs.readFileSync(u.fsPath)),
      writeFile: async (u, b) => fs.writeFileSync(u.fsPath, b),
      delete: async (u) => fs.unlinkSync(u.fsPath),
    },
  },
  window: {
    showWarningMessage: async (message, ...rest) => {
      const modal = typeof rest[0] === "object" && rest[0] !== null && rest[0].modal === true;
      fake.warnings.push({ message, modal });
      // Modal questions are answered "yes" (the action button) unless a test queued another answer.
      if (!modal) return undefined;
      if (fake.answers.length > 0) return fake.answers.shift();
      return rest.find((x) => typeof x === "string");
    },
    terminals: [],
  },
  commands: { executeCommand: async () => {} },
  extensions: { getExtension: () => undefined },
  env: {},
};

const root = path.join(__dirname, "..", "..");
const tmp = fs.mkdtempSync(path.join(os.tmpdir(), "sve-sheet-"));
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

const resolve = Module._resolveFilename;
Module._resolveFilename = function (request, ...rest) {
  if (request === "vscode") return "vscode";
  return resolve.call(this, request, ...rest);
};
require.cache.vscode = { id: "vscode", filename: "vscode", loaded: true, exports: vscodeStub };
const { SheetEditorProvider } = require(path.join(tmp, "provider.js"));
const workbook = require(path.join(tmp, "workbook.js"));

/**
 * Open a copy of `bytes` as `name` and return helpers:
 * send(msg) posts a webview message, undo()/redo() run the last VS Code edit
 * steps, save() runs the real save and returns the written bytes.
 */
async function open(bytes, name) {
  const file = path.join(tmp, `${Math.random().toString(36).slice(2)}-${name}`);
  fs.writeFileSync(file, bytes);
  const provider = new SheetEditorProvider({ extensionUri: Uri.file(root) });
  const doc = await provider.openCustomDocument(Uri.file(file), {});
  const edits = [];
  doc.onDidChangeCustomDocument((e) => edits.push(e));
  const onMessage = new EventEmitter();
  // What the extension posted to the webview, newest last.
  const posts = [];
  const panel = {
    webview: {
      options: {},
      html: "",
      cspSource: "vscode-resource:",
      asWebviewUri: (u) => u,
      postMessage: (m) => {
        posts.push(m);
        return Promise.resolve(true);
      },
      onDidReceiveMessage: onMessage.event,
    },
    active: true,
    onDidChangeViewState: () => ({ dispose() {} }),
    onDidDispose: () => ({ dispose() {} }),
  };
  await provider.resolveCustomEditor(doc, panel);
  // Undo pointer: VS Code undoes the newest step that has not been undone.
  let done = 0;
  return {
    file,
    doc,
    provider,
    posts,
    async send(msg) {
      onMessage.fire(msg);
      await new Promise((r) => setImmediate(r));
      done = edits.length;
    },
    edit(sheet, row, col, value) {
      return this.send({ type: "editCell", sheet, row, col, value });
    },
    undo() {
      edits[--done].undo();
    },
    redo() {
      edits[done++].redo();
    },
    async save() {
      await provider.saveCustomDocument(doc);
      return new Uint8Array(fs.readFileSync(file));
    },
    async saveAs(target) {
      const out = path.join(tmp, `${Math.random().toString(36).slice(2)}-${target}`);
      await provider.saveCustomDocumentAs(doc, Uri.file(out));
      return new Uint8Array(fs.readFileSync(out));
    },
  };
}

function cleanup() {
  fs.rmSync(tmp, { recursive: true, force: true });
}

module.exports = { open, cleanup, fake, workbook, tmp };
