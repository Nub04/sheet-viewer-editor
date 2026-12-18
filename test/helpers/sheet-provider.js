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

/**
 * A file URI as VS Code's: `fsPath` is the platform's path, `path` always uses "/" (on Windows
 * "/C:/Users/..."), so code that takes a name from `path` sees what it sees in VS Code.
 */
class Uri {
  constructor(p) {
    this.fsPath = p;
    this.path = path.sep === "\\" ? p.replace(/\\/g, "/").replace(/^(?=[A-Za-z]:)/, "/") : p;
    this.scheme = "file";
  }
  static file(p) {
    return new Uri(p);
  }
  /** The URI whose `path` is `p` (the inverse of the constructor's `path`). */
  static fromPath(p) {
    return new Uri(path.sep === "\\" ? p.replace(/^\/(?=[A-Za-z]:)/, "").replace(/\//g, "\\") : p);
  }
  static parse(s) {
    return Uri.fromPath(s.replace(/^file:\/\//, ""));
  }
  static joinPath(u, ...s) {
    return new Uri(path.join(u.fsPath, ...s));
  }
  with({ path: p }) {
    return p === undefined ? this : Uri.fromPath(p);
  }
  toString() {
    return "file://" + this.path;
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
  /** Error messages shown. */
  errors: [],
  /** When set, every workspace.fs.writeFile waits for it. */
  writeGate: undefined,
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
  /**
   * When set (an array), a notification with buttons waits for its reply, as one in VS Code
   * stays up until it is answered: { message, items, answer(choice) } is pushed here.
   */
  replies: undefined,
  /** When set, workspace.fs.writeFile calls it with (uri, bytes) in place of writing. */
  onWrite: undefined,
};

/**
 * The reply to a notification with buttons `items`: pending when fake.replies is set, else
 * `otherwise()`, called only then (so a queued answer is taken only by a reply given at once).
 */
function replyTo(message, items, otherwise) {
  if (!fake.replies || items.length === 0) return otherwise();
  return new Promise((resolve) => fake.replies.push({ message, items, answer: resolve }));
}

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
  FileType: { Unknown: 0, File: 1, Directory: 2, SymbolicLink: 64 },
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
      // A test can hold writes back (fake.writeGate, a promise) to land something while a save is
      // in flight, or take a write over (fake.onWrite, which may write part of it and throw).
      writeFile: async (u, b) => {
        await fake.writeGate;
        if (fake.onWrite) return fake.onWrite(u, b);
        fs.writeFileSync(u.fsPath, b);
      },
      delete: async (u) => fs.unlinkSync(u.fsPath),
      stat: async (u) => {
        const st = fs.statSync(u.fsPath);
        return { mtime: st.mtimeMs, size: st.size, type: 1 };
      },
    },
    createFileSystemWatcher: (pattern) => {
      const w = { folder: pattern.baseUri.fsPath, glob: pattern.pattern, change: new EventEmitter(), create: new EventEmitter(), disposed: false };
      fake.watchers.push(w);
      // Disposing a watcher drops its listeners, as VS Code's does (it disposes its emitters).
      const dispose = () => {
        w.disposed = true;
        w.change.dispose();
        w.create.dispose();
      };
      return { onDidChange: w.change.event, onDidCreate: w.create.event, dispose };
    },
  },
  RelativePattern,
  window: {
    showWarningMessage: async (message, ...rest) => {
      const modal = typeof rest[0] === "object" && rest[0] !== null && rest[0].modal === true;
      fake.warnings.push({ message, modal, items: rest.filter((x) => typeof x === "string") });
      // Modal questions are answered "yes" (the action button) unless a test queued another answer.
      if (!modal) return replyTo(message, rest.filter((x) => typeof x === "string"), () => fake.toastAnswers.shift());
      if (fake.answers.length > 0) return fake.answers.shift();
      return rest.find((x) => typeof x === "string");
    },
    terminals: [],
    showErrorMessage: async (message, ...items) => {
      fake.errors.push(message);
      return replyTo(message, items.filter((x) => typeof x === "string"), () => undefined);
    },
    showInformationMessage: async (message, ...items) => {
      fake.infos.push(message);
      return replyTo(message, items.filter((x) => typeof x === "string"), () => undefined);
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
  env: { openExternal: async () => true },
};

const root = path.join(__dirname, "..", "..");
// Its real path: Node keys its module cache by the real path, and on macOS the temporary folder is a link.
const tmp = fs.realpathSync(fs.mkdtempSync(path.join(os.tmpdir(), "sve-sheet-")));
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
for (const f of ["workbookReader.js", "workbookReadThread.js", "workbookWriter.js"]) if (fs.existsSync(path.join(root, "dist", f))) fs.copyFileSync(path.join(root, "dist", f), path.join(tmp, f));

const resolve = Module._resolveFilename;
Module._resolveFilename = function (request, ...rest) {
  if (request === "vscode") return "vscode";
  return resolve.call(this, request, ...rest);
};
require.cache.vscode = { id: "vscode", filename: "vscode", loaded: true, exports: vscodeStub };
const { SheetEditorProvider } = require(path.join(tmp, "provider.js"));
const workbookFile = path.join(tmp, "workbook.js");
/**
 * The workbook module the provider uses, loaded now if it is not. Not kept here: the provider gives
 * it back when idle (see idleRelease.ts), and a reference here would keep it alive.
 */
const workbookNow = () => require(workbookFile);

/**
 * Open a copy of `bytes` as `name` and return helpers (a file that is not read throws its
 * reason, unless `unread` asks for the document that shows it):
 * send(msg) posts a webview message, undo()/redo() run the last VS Code edit
 * steps, save() runs the real save and returns the written bytes.
 */
async function open(bytes, name, { unread = false, file: existing, backupId, provider: shared } = {}) {
  // `existing`: open that file as it is (bytes unused); `backupId`: restored from that backup;
  // `provider`: one made by sheetProvider(), kept across opens as VS Code keeps one per session.
  const file = existing ?? path.join(tmp, `${Math.random().toString(36).slice(2)}-${name}`);
  if (!existing) fs.writeFileSync(file, bytes);
  const provider = shared ?? sheetProvider();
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

let previewBuilt;
/**
 * The preview provider (src/preview/provider.ts) against the same stand-in, with docxedit.js and a
 * pptx.js next to it as in dist/ (pptx.js also exports setHostForTesting). Built on first use.
 */
function preview() {
  if (!previewBuilt) {
    esbuild.buildSync({
      entryPoints: [path.join(root, "src/preview/provider.ts")],
      bundle: true,
      platform: "node",
      format: "cjs",
      target: "node18",
      outfile: path.join(tmp, "preview.js"),
      external: ["vscode"],
      logLevel: "error",
    });
    esbuild.buildSync({
      stdin: { contents: 'export * from "./src/preview/pptx"; export { setHostForTesting } from "./src/preview/powerpoint";', resolveDir: root, loader: "ts" },
      bundle: true,
      platform: "node",
      format: "cjs",
      target: "node18",
      outfile: path.join(tmp, "pptx.js"),
      external: ["vscode"],
      logLevel: "error",
    });
    fs.copyFileSync(path.join(root, "dist", "docxedit.js"), path.join(tmp, "docxedit.js"));
    previewBuilt = require(path.join(tmp, "preview.js"));
  }
  return previewBuilt;
}

/**
 * Sets the PowerPoint host for the next deck (default: not available, so a deck shows its slide
 * text and nothing starts PowerPoint). Loads pptx.js if it is not loaded, and keeps no reference.
 */
function setPptxHost(host = { kind: "unavailable", reason: "PowerPoint isn't available here (test)" }) {
  require(path.join(tmp, "pptx.js")).setHostForTesting(host);
}

/**
 * Open `file` in a preview panel. Returns what was posted, send(msg) (awaits the handler) and
 * close(). `context` defaults to storage under the copies' folder.
 */
/** A sheet editor provider, as open() makes for each file unless it is given one. */
function sheetProvider() {
  return new SheetEditorProvider({ extensionUri: Uri.file(root) });
}

/** A preview provider for `context`, as openPreview() makes for each file unless it is given one. */
function previewProvider(context = { globalStorageUri: Uri.file(path.join(tmp, "gs")), extensionUri: Uri.file(root) }) {
  return new (preview().PreviewProvider)(context);
}

async function openPreview(file, context = { globalStorageUri: Uri.file(path.join(tmp, "gs")), extensionUri: Uri.file(root) }, shared) {
  const posted = [];
  let onMessage;
  const disposers = [];
  const panel = {
    webview: {
      html: "",
      options: {},
      cspSource: "vscode-resource:",
      postMessage: async (m) => (posted.push(m), true),
      asWebviewUri: (u) => ({ toString: () => `vscode-resource:${u.fsPath}` }),
      onDidReceiveMessage: (fn) => ((onMessage = fn), { dispose: () => (onMessage = undefined) }),
    },
    onDidDispose: (f) => (disposers.push(f), { dispose() {} }),
  };
  const provider = shared ?? previewProvider(context);
  await provider.resolveCustomEditor(provider.openCustomDocument(Uri.file(file)), panel);
  return {
    posted,
    provider,
    panel,
    send: async (m) => onMessage && (await onMessage(m)),
    close: () => disposers.forEach((f) => f()),
  };
}

/**
 * Removes the copies. A reader child runs in their folder (its own), and Windows does not remove
 * a folder a process runs in: so first the reads end (stopped, and their children gone).
 */
async function cleanup() {
  const workbook = require.cache[workbookFile]?.exports;
  workbook?.stopAllReads();
  for (let i = 0; workbook && i < 500 && (workbook.readState().running || workbook.readState().waiting); i++) await new Promise((r) => setTimeout(r, 10));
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
  fake.errors.length = 0;
  fake.writeGate = undefined;
  fake.progress.length = 0;
  fake.postAsJson = false;
  fake.postedChars.length = 0;
  fake.postThrows = 0;
  fake.postRejects = 0;
  fake.replies = undefined;
  fake.onWrite = undefined;
}

module.exports = {
  open,
  sheetProvider,
  previewProvider,
  cleanup,
  fake,
  resetFake,
  /** The workbook module as the provider has it now (see workbookNow). */
  get workbook() {
    return workbookNow();
  },
  workbookFile,
  preview,
  openPreview,
  setPptxHost,
  tmp,
  Uri: vscodeStub.Uri,
  CancellationError,
};
