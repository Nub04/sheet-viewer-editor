// The read-only preview provider (src/preview/provider.ts) with a stubbed `vscode`:
// archive entry replies echo the request number, entry failures stay in the
// preview pane, Extract writes every file from one batched read, and the HEIC
// page fetches its decoder instead of receiving it in every load message.
const { test, before, after } = require("node:test");
const assert = require("node:assert/strict");
const fs = require("fs");
const os = require("os");
const path = require("path");
const Module = require("module");
const { zipSync, strToU8 } = require("fflate");

const repo = path.join(__dirname, "..");
const tmpRoot = fs.mkdtempSync(path.join(os.tmpdir(), "sve-provider-test-"));

class Uri {
  constructor(p) {
    this.scheme = "file";
    this.fsPath = p;
    this.path = p;
  }
  static file(p) {
    return new Uri(p);
  }
  static joinPath(base, ...parts) {
    return new Uri(path.join(base.fsPath, ...parts));
  }
  static parse(s) {
    return new Uri(s);
  }
  with({ path: p }) {
    return new Uri(p);
  }
  toString() {
    return `file://${this.fsPath}`;
  }
}

const notices = [];
let pickedFolder;
/** The answer the next modal warning gets (undefined closes it). */
let warningAnswer;
const FileType = { Unknown: 0, File: 1, Directory: 2, SymbolicLink: 64 };
const vscodeStub = {
  Uri,
  FileType,
  RelativePattern: class {},
  ProgressLocation: { Notification: 15 },
  workspace: {
    fs: {
      // As VS Code's: a link is followed for File or Directory and also carries SymbolicLink;
      // a link to nothing is SymbolicLink alone; a missing path throws.
      stat: async (u) => {
        const own = fs.lstatSync(u.fsPath);
        let st = own;
        let type = FileType.Unknown;
        if (own.isSymbolicLink()) {
          type = FileType.SymbolicLink;
          try {
            st = fs.statSync(u.fsPath);
          } catch {
            st = undefined;
          }
        }
        if (st?.isFile()) type |= FileType.File;
        else if (st?.isDirectory()) type |= FileType.Directory;
        return { mtime: (st ?? own).mtimeMs, size: (st ?? own).size, type };
      },
      readFile: async (u) => new Uint8Array(fs.readFileSync(u.fsPath)),
      writeFile: async (u, data) => {
        fs.mkdirSync(path.dirname(u.fsPath), { recursive: true });
        fs.writeFileSync(u.fsPath, data);
      },
      delete: async () => {},
    },
    createFileSystemWatcher: () => ({ onDidChange: () => {}, onDidCreate: () => {}, dispose: () => {} }),
  },
  window: {
    showErrorMessage: async (m) => void notices.push(["error", m]),
    showInformationMessage: async (m) => void notices.push(["info", m]),
    showWarningMessage: async (m, ...rest) => {
      notices.push(["warning", m]);
      return typeof rest[0] === "object" && rest[0]?.modal ? warningAnswer : undefined;
    },
    showOpenDialog: async () => [pickedFolder],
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

/** How many posts to the next panels fail. */
let failPosts = 0;

/** Open `file` in a fake panel; returns the posted messages and a way to send messages. */
async function openPanel(file) {
  const dir = fs.mkdtempSync(path.join(tmpRoot, "panel-"));
  const context = { globalStorageUri: Uri.file(path.join(dir, "gs")), extensionUri: Uri.file(path.join(dir, "ext")) };
  const posted = [];
  let onMessage;
  const panel = {
    webview: {
      html: "",
      options: {},
      cspSource: "vscode-resource:",
      // Throws, as VS Code's does for a message it cannot turn into JSON, while `failPosts` is set.
      postMessage: (m) => {
        if (failPosts > 0) {
          failPosts--;
          throw new RangeError("Invalid string length");
        }
        posted.push(m);
        return Promise.resolve(true);
      },
      asWebviewUri: (u) => ({ toString: () => `vscode-resource:${u.fsPath}` }),
      onDidReceiveMessage: (fn) => ((onMessage = fn), { dispose() {} }),
    },
    onDidDispose: () => ({ dispose() {} }),
  };
  const provider = new PreviewProvider(context);
  const uri = Uri.file(file);
  await provider.resolveCustomEditor(provider.openCustomDocument(uri), panel);
  return { panel, posted, send: (m) => onMessage(m), dir };
}

function writeZip(name, files) {
  const file = path.join(tmpRoot, name);
  fs.writeFileSync(file, zipSync(files));
  return file;
}

test("a post that fails is replaced by the reason, which the preview shows", async () => {
  const zip = writeZip("fails.zip", { "a.txt": strToU8("hello") });
  const { posted, send } = await openPanel(zip);
  failPosts = 1;
  try {
    await send({ type: "ready" });
  } finally {
    failPosts = 0;
  }
  assert.deepEqual(posted, [{ type: "error", message: "This file is too large to show here: Invalid string length." }]);
});

test("entry replies echo the request number; a missing entry is an entry error, not a panel error", async () => {
  const zip = writeZip("a.zip", { "a.txt": strToU8("hello"), "img/b.png": new Uint8Array([137, 80, 78, 71]) });
  const { posted, send } = await openPanel(zip);
  await send({ type: "ready" });
  assert.deepEqual(posted.shift().entries.map((e) => e.path), ["a.txt", "img/b.png"]);
  await send({ type: "entry", path: "a.txt", seq: 7 });
  assert.equal(posted.length, 1);
  assert.equal(posted[0].view, "text");
  assert.equal(posted[0].text, "hello");
  assert.equal(posted[0].seq, 7);
  posted.length = 0;
  await send({ type: "entry", path: "gone.txt", seq: 8 });
  assert.deepEqual(posted, [{ type: "entry", path: "gone.txt", view: "error", message: "gone.txt is not in the archive.", seq: 8 }]);
});

test("a failed Open is a notification and leaves the archive view alone", async () => {
  const zip = writeZip("b.zip", { "a.txt": strToU8("x") });
  const { posted, send } = await openPanel(zip);
  await send({ type: "ready" });
  posted.length = 0;
  notices.length = 0;
  await send({ type: "openEntry", path: "../escape.txt" });
  assert.deepEqual(posted, []);
  assert.deepEqual(notices, [["error", "../escape.txt is not in the archive."]]);
});

test("Extract of a folder selection writes the selected files", async () => {
  const zip = writeZip("c.zip", {
    "folder\\inner\\a.txt": strToU8("A"),
    "folder\\b.txt": strToU8("B"),
    "other.txt": strToU8("O"),
  });
  const { send, dir } = await openPanel(zip);
  pickedFolder = Uri.file(path.join(dir, "out"));
  notices.length = 0;
  await send({ type: "ready" });
  await send({ type: "extract", paths: ["folder\\inner\\a.txt", "folder\\b.txt"] });
  assert.equal(fs.readFileSync(path.join(dir, "out", "folder", "inner", "a.txt"), "utf8"), "A");
  assert.equal(fs.readFileSync(path.join(dir, "out", "folder", "b.txt"), "utf8"), "B");
  assert.equal(fs.existsSync(path.join(dir, "out", "other.txt")), false);
  assert.deepEqual(notices, [["info", "Extracted 2 files."]]);
});

/** `zip` with the uncompressed size its directory declares for each of `names` set to `size`. */
function declaring(zip, names, size) {
  const b = Buffer.from(zip);
  for (let at = b.indexOf(Buffer.from([0x50, 0x4b, 1, 2])); at >= 0; at = b.indexOf(Buffer.from([0x50, 0x4b, 1, 2]), at + 4)) {
    if (names.includes(b.toString("utf8", at + 46, at + 46 + b.readUInt16LE(at + 28)))) b.writeUInt32LE(size, at + 24);
  }
  return new Uint8Array(b);
}

test("Extract skips files that unpack to more than 512 MB, writes the rest, and names what it skipped", async () => {
  const files = { "a.txt": strToU8("A") };
  const big = [];
  for (let i = 1; i <= 5; i++) {
    files[`big${i}.bin`] = strToU8("b");
    big.push(`big${i}.bin`);
  }
  files["z.txt"] = strToU8("Z");
  const file = path.join(tmpRoot, "big.zip");
  fs.writeFileSync(file, declaring(zipSync(files), big, 600 * 1024 * 1024));
  const { send, dir } = await openPanel(file);
  pickedFolder = Uri.file(path.join(dir, "out-big"));
  notices.length = 0;
  await send({ type: "ready" });
  await send({ type: "extract" });
  assert.equal(fs.readFileSync(path.join(dir, "out-big", "a.txt"), "utf8"), "A");
  assert.equal(fs.readFileSync(path.join(dir, "out-big", "z.txt"), "utf8"), "Z", "the files after the skipped ones are written too");
  assert.equal(fs.existsSync(path.join(dir, "out-big", "big1.bin")), false);
  assert.deepEqual(notices, [
    ["warning", "Extracted 2 files. Skipped 5 files that each unpack to more than 512 MB, more than one read may hold here: big1.bin, big2.bin, big3.bin and 2 more."],
  ]);
});

const posixOnly = process.platform === "win32" ? { skip: "symbolic links need extra rights on Windows" } : {};

test("Extract skips entries that would be written through a symbolic link already in the folder, and says how many", posixOnly, async () => {
  const zip = writeZip("links.zip", {
    "docs/authorized_keys": strToU8("key"),
    "docs/sub/x.txt": strToU8("x"),
    "linked.txt": strToU8("new"),
    "gone/x.txt": strToU8("g"),
    "plain/ok.txt": strToU8("ok"),
  });
  const { send, dir } = await openPanel(zip);
  const out = path.join(dir, "out");
  const elsewhere = path.join(dir, "elsewhere");
  fs.mkdirSync(out);
  fs.mkdirSync(elsewhere);
  fs.writeFileSync(path.join(elsewhere, "target.txt"), "keep");
  // A link to a folder outside, a link to a file outside, and a link to nothing.
  fs.symlinkSync(elsewhere, path.join(out, "docs"));
  fs.symlinkSync(path.join(elsewhere, "target.txt"), path.join(out, "linked.txt"));
  fs.symlinkSync(path.join(dir, "nowhere"), path.join(out, "gone"));
  pickedFolder = Uri.file(out);
  notices.length = 0;
  warningAnswer = "Overwrite";
  try {
    await send({ type: "ready" });
    await send({ type: "extract" });
  } finally {
    warningAnswer = undefined;
  }
  assert.deepEqual(fs.readdirSync(elsewhere), ["target.txt"], "nothing was written into the linked folder");
  assert.equal(fs.readFileSync(path.join(elsewhere, "target.txt"), "utf8"), "keep", "the linked file is unchanged");
  assert.equal(fs.existsSync(path.join(dir, "nowhere")), false);
  assert.equal(fs.readFileSync(path.join(out, "plain", "ok.txt"), "utf8"), "ok");
  assert.deepEqual(notices, [["info", "Extracted 1 file. Skipped 4 entries that would have been written through a symbolic link."]]);
});

test("the HEIC page fetches libheif.wasm itself: CSP allows it, and loads no longer carry it", async () => {
  const heic = path.join(tmpRoot, "x.heic");
  fs.writeFileSync(heic, new Uint8Array([0, 0, 0, 24]));
  const { panel, posted, send } = await openPanel(heic);
  const html = panel.webview.html;
  assert.match(html, /connect-src vscode-resource:/);
  assert.match(html, /<script nonce="[^"]+" src="vscode-resource:[^"]*libheif\.js" data-wasm="vscode-resource:[^"]*libheif\.wasm"><\/script>/);
  await send({ type: "ready" });
  assert.equal(posted[0].type, "load");
  assert.equal(posted[0].wasm, undefined);
  // Other kinds get no connect-src.
  const font = path.join(tmpRoot, "x.ttf");
  fs.writeFileSync(font, new Uint8Array(4));
  assert.doesNotMatch((await openPanel(font)).panel.webview.html, /connect-src/);
});
