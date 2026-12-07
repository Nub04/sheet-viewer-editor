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

const fake = {
  warnings: [],
  answers: [],
  /** Answers for the next non-modal messages with buttons, in order; undefined dismisses. */
  toastAnswers: [],
  /** Every file watcher created: { folder, glob, change, create } with change/create EventEmitters. */
  watchers: [],
  /** Status bar messages shown. */
  status: [],
  /** Every executeCommand call: [id, ...args]. */
  commands: [],
  /** Handlers a test installs for commands, by id. */
  handlers: {},
  /** Extensions a test marks as installed, by id. */
  installed: new Set(),
  /** Milliseconds each readFile waits after reading. */
  readDelay: 0,
  /** Information messages shown. */
  infos: [],
  /** Progress notifications shown: { title, cancellable, messages, cancel(), done }. */
  progress: [],
  /**
   * Posts to the webview are turned into JSON as VS Code does (and fail as it does when too
   * large); the lengths are kept in `postedChars`. `postThrows` makes the next posts throw.
   */
  postAsJson: false,
  postedChars: [],
  postThrows: 0,
  postRejects: 0,
};

/** VS Code's error for a cancelled operation, as the API makes it. */
class CancellationError extends Error {
  constructor() {
    super("Canceled");
    this.name = "Canceled";
  }
}

/** window.withProgress: records the notification; its cancel() presses its Cancel button. */
function withProgress(options, task) {
  const listeners = [];
  const shown = { title: options.title, cancellable: options.cancellable, location: options.location, messages: [], done: false };
  shown.cancel = () => {
    token.isCancellationRequested = true;
    for (const f of listeners) f();
  };
  // Like VS Code's token: dispose removes the listener. `listening()` counts those left.
  const token = {
    isCancellationRequested: false,
    onCancellationRequested: (f) => {
      listeners.push(f);
      return { dispose: () => listeners.includes(f) && listeners.splice(listeners.indexOf(f), 1) };
    },
  };
  shown.listening = () => listeners.length;
  fake.progress.push(shown);
  return Promise.resolve(task({ report: (v) => shown.messages.push(v.message) }, token)).finally(() => (shown.done = true));
}

class RelativePattern {
  constructor(base, pattern) {
    this.baseUri = base;
    this.pattern = pattern;
  }
}

const vscodeStub = {
  Uri,
  EventEmitter,
  CancellationError,
  ProgressLocation: { SourceControl: 1, Window: 10, Notification: 15 },
  workspace: {
    fs: {
      readFile: async (u) => {
        // A Node Buffer, as VS Code's readFile gives in the extension host. A test can make
        // reads slow, to land an edit while one is in flight.
        const bytes = fs.readFileSync(u.fsPath);
        // A test can follow what becomes of each file read.
        fake.onRead?.(bytes, u);
        if (fake.readDelay) await new Promise((r) => setTimeout(r, fake.readDelay));
        return bytes;
      },
      writeFile: async (u, b) => fs.writeFileSync(u.fsPath, b),
      delete: async (u) => fs.unlinkSync(u.fsPath),
      stat: async (u) => {
        const st = fs.statSync(u.fsPath);
        return { mtime: st.mtimeMs, size: st.size, type: 1 };
      },
    },
    createFileSystemWatcher: (pattern) => {
      const w = { folder: pattern.baseUri.fsPath, glob: pattern.pattern, change: new EventEmitter(), create: new EventEmitter(), disposed: false };
      fake.watchers.push(w);
      return { onDidChange: w.change.event, onDidCreate: w.create.event, dispose: () => (w.disposed = true) };
    },
  },
  RelativePattern,
  window: {
    showWarningMessage: async (message, ...rest) => {
      const modal = typeof rest[0] === "object" && rest[0] !== null && rest[0].modal === true;
      fake.warnings.push({ message, modal, items: rest.filter((x) => typeof x === "string") });
      // Modal questions are answered "yes" (the action button) unless a test queued another answer.
      if (!modal) return fake.toastAnswers.shift();
      if (fake.answers.length > 0) return fake.answers.shift();
      return rest.find((x) => typeof x === "string");
    },
    terminals: [],
    showInformationMessage: async (message) => {
      fake.infos.push(message);
      return undefined;
    },
    setStatusBarMessage: (text) => {
      fake.status.push(text);
      return { dispose() {} };
    },
    withProgress,
  },
  commands: {
    executeCommand: async (id, ...args) => {
      fake.commands.push([id, ...args]);
      if (fake.handlers[id]) return fake.handlers[id](...args);
    },
  },
  extensions: { getExtension: (id) => (fake.installed.has(id) ? { id } : undefined) },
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
// The reader that reads workbooks in a child process, when the build has one (it resolves next to workbook.js).
for (const f of ["workbookReader.js", "workbookReadThread.js"]) if (fs.existsSync(path.join(root, "dist", f))) fs.copyFileSync(path.join(root, "dist", f), path.join(tmp, f));

const resolve = Module._resolveFilename;
Module._resolveFilename = function (request, ...rest) {
  if (request === "vscode") return "vscode";
  return resolve.call(this, request, ...rest);
};
require.cache.vscode = { id: "vscode", filename: "vscode", loaded: true, exports: vscodeStub };
const { SheetEditorProvider } = require(path.join(tmp, "provider.js"));
const workbook = require(path.join(tmp, "workbook.js"));

/**
 * Open a copy of `bytes` as `name` and return helpers (a file that is not read throws its
 * reason, unless `unread` asks for the document that shows it):
 * send(msg) posts a webview message, undo()/redo() run the last VS Code edit
 * steps, save() runs the real save and returns the written bytes.
 */
async function open(bytes, name, { unread = false, file: existing, backupId } = {}) {
  // `existing`: open that file as it is (bytes unused); `backupId`: restored from that backup.
  const file = existing ?? path.join(tmp, `${Math.random().toString(36).slice(2)}-${name}`);
  if (!existing) fs.writeFileSync(file, bytes);
  const provider = new SheetEditorProvider({ extensionUri: Uri.file(root) });
  const doc = await provider.openCustomDocument(Uri.file(file), { backupId });
  // A file that was not read opens as a document that says why (see SheetDocument.unread). Most
  // tests want that reason as the open's error; those about that document ask for it.
  if (doc.unread && !unread) {
    doc.dispose();
    throw Object.assign(new Error(doc.unread.message), { unread: doc.unread });
  }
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
        // VS Code's postMessage is async: a message it cannot send rejects (postRejects). A
        // synchronous throw (postThrows) is kept for a webview of another kind.
        if (fake.postThrows > 0) {
          fake.postThrows--;
          throw new RangeError("Invalid string length");
        }
        if (fake.postRejects > 0) {
          fake.postRejects--;
          return Promise.reject(new RangeError("Invalid string length"));
        }
        if (fake.postAsJson) fake.postedChars.push(JSON.stringify(m).length);
        posts.push(m);
        return Promise.resolve(true);
      },
      onDidReceiveMessage: onMessage.event,
    },
    active: true,
    reveal() {
      this.active = true;
    },
    onDidChangeViewState: () => ({ dispose() {} }),
    onDidDispose: (f) => {
      disposers.push(f);
      return { dispose() {} };
    },
  };
  const disposers = [];
  await provider.resolveCustomEditor(doc, panel);
  // Undo pointer: VS Code undoes the newest step that has not been undone.
  let done = 0;
  return {
    file,
    doc,
    provider,
    panel,
    posts,
    edits,
    /** Close the editor tab, as VS Code does. */
    close() {
      for (const f of disposers) f();
    },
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

/**
 * Removes the copies. A reader child runs in their folder (its own), and Windows does not remove
 * a folder a process runs in: so first the reads end (stopped, and their children gone).
 */
async function cleanup() {
  workbook.stopAllReads();
  for (let i = 0; i < 500 && (workbook.readState().running || workbook.readState().waiting); i++) await new Promise((r) => setTimeout(r, 10));
  fs.rmSync(tmp, { recursive: true, force: true, maxRetries: 10, retryDelay: 100 });
}

/** Clear what the fake vscode recorded. */
function resetFake() {
  fake.warnings.length = 0;
  fake.answers.length = 0;
  fake.toastAnswers.length = 0;
  fake.watchers.length = 0;
  fake.status.length = 0;
  fake.commands.length = 0;
  fake.handlers = {};
  fake.installed.clear();
  fake.readDelay = 0;
  fake.infos.length = 0;
  fake.progress.length = 0;
  fake.postAsJson = false;
  fake.postedChars.length = 0;
  fake.postThrows = 0;
  fake.postRejects = 0;
}

module.exports = { open, cleanup, fake, resetFake, workbook, tmp, Uri: vscodeStub.Uri, CancellationError };
