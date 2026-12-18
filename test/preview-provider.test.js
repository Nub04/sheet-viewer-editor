// The read-only preview provider (src/preview/provider.ts) with a stubbed `vscode`:
// archive entry replies echo the request number, entry failures stay in the
// preview pane, Extract writes every file from one batched read, and the HEIC
// page fetches its decoder instead of receiving it in every load message.
const { test, before, after, afterEach } = require("node:test");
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
      // VS Code's readFile gives a Node Buffer in the extension host.
      readFile: async (u) => fs.readFileSync(u.fsPath),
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
    withProgress: async (_opts, task) => task({ report: (r) => progressed.push(r.increment ?? 0) }, { isCancellationRequested: false }),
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

/** The increments the progress bars were given. */
const progressed = [];

/** The typed arrays VS Code sends as binary: it knows a view by its constructor's name; a Buffer goes through its toJSON. */
const SENT_AS_BYTES = new Set(["Int8Array", "Uint8Array", "Uint8ClampedArray", "Int16Array", "Uint16Array", "Int32Array", "Uint32Array", "Float32Array", "Float64Array", "BigInt64Array", "BigUint64Array"]);

/** Views posted that VS Code would not send as their own bytes: a Buffer, or a view of part of a larger buffer. */
const badViews = [];
function checkViews(v, where) {
  if (ArrayBuffer.isView(v)) {
    if (!SENT_AS_BYTES.has(v.constructor.name)) badViews.push(`${where}: a ${v.constructor.name}`);
    else if (v.byteOffset !== 0 || v.buffer.byteLength !== v.byteLength) badViews.push(`${where}: ${v.byteLength} bytes of a buffer of ${v.buffer.byteLength}`);
    return;
  }
  if (typeof v !== "object" || v === null) return;
  for (const [k, x] of Object.entries(v)) checkViews(x, `${where}.${k}`);
}
afterEach(() => {
  const bad = badViews.splice(0);
  assert.deepEqual(bad, [], "every byte view posted is a standard typed array holding only its own bytes");
});

/** How many posts to the next panels throw (failPosts) or reject (rejectPosts, as VS Code's postMessage does). */
let failPosts = 0;
let rejectPosts = 0;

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
      // VS Code's postMessage is async: a message it cannot turn into JSON rejects. A
      // synchronous throw is tested too.
      postMessage: (m) => {
        if (failPosts > 0) {
          failPosts--;
          throw new RangeError("Invalid string length");
        }
        if (rejectPosts > 0) {
          rejectPosts--;
          return Promise.reject(new RangeError("Invalid string length"));
        }
        checkViews(m, m?.type ?? "message");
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

test("a post that fails, by a rejection as VS Code's does or by a throw, is replaced by the reason, once", async () => {
  const zip = writeZip("fails.zip", { "a.txt": strToU8("hello") });
  const said = "This file could not be shown here: sending it to the preview failed (Invalid string length).";
  for (const how of ["reject", "throw"]) {
    const { posted, send } = await openPanel(zip);
    if (how === "reject") rejectPosts = 1;
    else failPosts = 1;
    try {
      await send({ type: "ready" });
    } finally {
      failPosts = rejectPosts = 0;
    }
    assert.deepEqual(posted, [{ type: "error", message: said }], how);
    // An entry's reply that fails says so for that entry.
    posted.length = 0;
    if (how === "reject") rejectPosts = 1;
    else failPosts = 1;
    try {
      await send({ type: "entry", path: "a.txt", seq: 3 });
    } finally {
      failPosts = rejectPosts = 0;
    }
    assert.deepEqual(posted, [{ type: "entry", path: "a.txt", view: "error", message: said, seq: 3 }], how);
  }
});

test("an entry's bytes are sent as their own buffer, not the archive's they were cut from", async () => {
  // A tar holds its entries' bytes in place: an entry read is a view of the whole archive.
  const tar = path.join(tmpRoot, "views.tar");
  const header = (name, size) => {
    const h = Buffer.alloc(512);
    h.write(name, 0);
    h.write("0000644\0", 100);
    h.write("0000000\0", 108);
    h.write("0000000\0", 116);
    h.write(size.toString(8).padStart(11, "0") + "\0", 124);
    h.write("00000000000\0", 136);
    h.write("        ", 148);
    h.write("0", 156);
    h.write("ustar\0" + "00", 257);
    let sum = 0;
    for (const b of h) sum += b;
    h.write(sum.toString(8).padStart(6, "0") + "\0 ", 148);
    return h;
  };
  const png = Buffer.alloc(1000, 7);
  const filler = Buffer.alloc(200 * 1024, 1);
  const pad = (b) => Buffer.concat([b, Buffer.alloc((512 - (b.length % 512)) % 512)]);
  fs.writeFileSync(tar, Buffer.concat([header("big.bin", filler.length), pad(filler), header("small.png", png.length), pad(png), Buffer.alloc(1024)]));
  const { posted, send } = await openPanel(tar);
  await send({ type: "ready" });
  posted.length = 0;
  await send({ type: "entry", path: "small.png", seq: 1 });
  const sent = posted[0].bytes;
  assert.equal(posted[0].view, "image");
  assert.equal(sent.length, 1000);
  // The archive was read as a Buffer (as VS Code's readFile gives it): the entry is a Buffer cut from it.
  assert.equal(sent.constructor, Uint8Array, "sent as a plain Uint8Array, which VS Code sends as bytes");
  assert.equal(sent.buffer.byteLength, 1000, "the buffer VS Code sends holds the entry only");
});

test("a file's bytes, which VS Code's readFile gives as a Node Buffer, are posted as a plain Uint8Array", async () => {
  const file = path.join(tmpRoot, "picture.tif");
  fs.writeFileSync(file, Buffer.alloc(5000, 3));
  const { posted, send } = await openPanel(file);
  await send({ type: "ready" });
  const load = posted.find((m) => m.type === "load");
  assert.ok(load, JSON.stringify(posted.map((m) => m.type)));
  assert.equal(load.bytes.constructor, Uint8Array);
  assert.equal(load.bytes.byteLength, 5000);
  assert.equal(load.bytes.buffer.byteLength, 5000);
});

test("an entry 7-Zip writes to its output, a Node Buffer, is posted as a plain Uint8Array of its own bytes", { skip: process.platform === "win32" && "the stand-in 7-Zip is a shell script" }, async () => {
  const dir = fs.mkdtempSync(path.join(tmpRoot, "7z-"));
  const bin = path.join(dir, "bin");
  fs.mkdirSync(bin);
  const listing = ["Path = t.7z", "Type = 7z", "", "----------", "Path = a.png", "Size = 3", "Packed Size = 3", ""].join("\n");
  fs.writeFileSync(path.join(dir, "listing.txt"), listing);
  fs.writeFileSync(path.join(bin, "7z"), `#!/bin/sh\ncase "$1" in\n  i) exit 0 ;;\n  l) cat '${path.join(dir, "listing.txt")}' ;;\n  e) printf abc ;;\nesac\n`, { mode: 0o755 });
  const archive = path.join(dir, "t.7z");
  fs.writeFileSync(archive, "7z stand-in");
  const oldPath = process.env.PATH;
  process.env.PATH = `${bin}${path.delimiter}${oldPath}`;
  try {
    const { posted, send } = await openPanel(archive);
    await send({ type: "ready" });
    posted.length = 0;
    await send({ type: "entry", path: "a.png", seq: 1 });
    assert.equal(posted[0].view, "image", JSON.stringify(posted[0]));
    assert.equal(posted[0].bytes.constructor, Uint8Array);
    assert.equal(Buffer.from(posted[0].bytes).toString(), "abc");
    assert.equal(posted[0].bytes.buffer.byteLength, 3);
  } finally {
    process.env.PATH = oldPath;
  }
});

test("the preview reads a .7z entry with the preview's 32 MB limit, not the 512 MB one Open has", { skip: process.platform === "win32" && "the stand-in 7-Zip is a shell script" }, async () => {
  // Listed at 3 bytes, the entry gives 40 MB (a wrong listing).
  const dir = fs.mkdtempSync(path.join(tmpRoot, "7z-cap-"));
  const bin = path.join(dir, "bin");
  fs.mkdirSync(bin);
  const listing = ["Path = t.7z", "Type = 7z", "", "----------", "Path = a.bin", "Size = 3", "Packed Size = 3", ""].join("\n");
  fs.writeFileSync(path.join(dir, "listing.txt"), listing);
  fs.writeFileSync(path.join(bin, "7z"), `#!/bin/sh\ncase "$1" in\n  i) exit 0 ;;\n  l) cat '${path.join(dir, "listing.txt")}' ;;\n  e) head -c 41943040 /dev/zero ;;\nesac\n`, { mode: 0o755 });
  const archive = path.join(dir, "t.7z");
  fs.writeFileSync(archive, "7z stand-in");
  const oldPath = process.env.PATH;
  const cp = require("child_process");
  const execFile = cp.execFile;
  const caps = [];
  cp.execFile = (cmd, args, opts, cb) => {
    if (args[0] === "e") caps.push(opts.maxBuffer);
    return execFile(cmd, args, opts, cb);
  };
  process.env.PATH = `${bin}${path.delimiter}${oldPath}`;
  try {
    const { posted, send } = await openPanel(archive);
    await send({ type: "ready" });
    posted.length = 0;
    await send({ type: "entry", path: "a.bin", seq: 1 });
    assert.equal(posted[0].view, "binary", JSON.stringify(posted[0]));
    assert.equal(posted[0].note, "too large to preview");
    assert.deepEqual(caps, [32 * 1024 * 1024]);
  } finally {
    cp.execFile = execFile;
    process.env.PATH = oldPath;
  }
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

/** Checks that `message` shows outside text cleaned: no control, format or lone surrogate character, nothing that forms a link. */
function assertClean(message) {
  assert.doesNotMatch(message, /[\p{Cc}\p{Cf}\p{Cs}\u2028\u2029]/u, "no control, direction or broken characters");
  assert.doesNotMatch(message, /\[|\]/, "nothing that forms a link");
}

test("a failed Open shows the archive's error cleaned: a member's name with line breaks, direction marks or a link, shortened by characters in its middle", async () => {
  const zip = writeZip("hostile-open.zip", { "a.txt": strToU8("x") });
  const { send } = await openPanel(zip);
  await send({ type: "ready" });
  notices.length = 0;
  const hostile = "bidi\u202Etxt.exe\nsecond line [click](command:workbench.action.quit) " + "z".repeat(400) + "\ud83d";
  await send({ type: "openEntry", path: hostile });
  const [[kind, message]] = notices;
  assert.equal(kind, "error");
  assertClean(message);
  // The member path is shortened in its middle; the reason after it stays (fix round 4, P3).
  assert.match(message, /^bidi\?txt\.exe\?second line \(click\).*\.\.\.z+\? is not in the archive\.$/);
  assert.ok([...message].length <= 300, `${[...message].length} characters`);
});

test("Open refuses an entry over 512 MB before 7-Zip is run for it", { skip: process.platform === "win32" && "the stand-in 7-Zip is a shell script" }, async () => {
  const dir = fs.mkdtempSync(path.join(tmpRoot, "7z-big-"));
  const bin = path.join(dir, "bin");
  fs.mkdirSync(bin);
  const log = path.join(dir, "calls.log");
  const listing = ["Path = t.7z", "Type = 7z", "", "----------", "Path = big.bin", "Size = 629145600", "Packed Size = 10", ""].join("\n");
  fs.writeFileSync(path.join(dir, "listing.txt"), listing);
  fs.writeFileSync(path.join(bin, "7z"), `#!/bin/sh\necho "$*" >> '${log}'\ncase "$1" in\n  i) exit 0 ;;\n  l) cat '${path.join(dir, "listing.txt")}' ;;\n  e) printf abc ;;\nesac\n`, { mode: 0o755 });
  const archive = path.join(dir, "t.7z");
  fs.writeFileSync(archive, "7z stand-in");
  const oldPath = process.env.PATH;
  process.env.PATH = `${bin}${path.delimiter}${oldPath}`;
  try {
    const { send } = await openPanel(archive);
    await send({ type: "ready" });
    notices.length = 0;
    await send({ type: "openEntry", path: "big.bin" });
    assert.deepEqual(notices, [["error", "big.bin cannot be opened: it unpacks to more than 512 MB."]]);
    assert.ok(!fs.readFileSync(log, "utf8").split("\n").some((l) => l.startsWith("e ")), "7-Zip is not run to read it");
  } finally {
    process.env.PATH = oldPath;
  }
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
    ["warning", "Extracted 2 files. Skipped 5 files that each need more than 512 MB to read, more than one read may hold here: big1.bin, big2.bin, big3.bin and 2 more."],
  ]);
});

test("Extract names a skipped file by the name after its folders, a backslash ending a folder too, as its other messages do", async () => {
  const files = { "a.txt": strToU8("A"), "deep\\er\\big.bin": strToU8("b") };
  const file = path.join(tmpRoot, "big-deep.zip");
  fs.writeFileSync(file, declaring(zipSync(files), ["deep\\er\\big.bin"], 600 * 1024 * 1024));
  const { send, dir } = await openPanel(file);
  pickedFolder = Uri.file(path.join(dir, "out-big-deep"));
  notices.length = 0;
  await send({ type: "ready" });
  await send({ type: "extract" });
  assert.deepEqual(notices, [["warning", "Extracted 1 file. Skipped 1 file that needs more than 512 MB to read, more than one read may hold here: big.bin."]]);
});

test("Extract's progress counts the files it skips, so the bar reaches its end", async () => {
  const files = { "a.txt": strToU8("A"), "big.bin": strToU8("b"), "z.txt": strToU8("Z") };
  const file = path.join(tmpRoot, "progress.zip");
  fs.writeFileSync(file, declaring(zipSync(files), ["big.bin"], 600 * 1024 * 1024));
  const { send, dir } = await openPanel(file);
  pickedFolder = Uri.file(path.join(dir, "out-progress"));
  await send({ type: "ready" });
  progressed.length = 0;
  await send({ type: "extract" });
  assert.ok(Math.abs(progressed.reduce((a, b) => a + b, 0) - 100) < 1e-9, `${progressed.reduce((a, b) => a + b, 0)}%`);
});

// It runs on Windows too: each name is declared larger than 512 MB, so it is skipped before
// anything is written, and Extract's checks of the folder only look the names up.
test("Extract's message shows the names it skipped cleaned: no control or direction characters, no link, at most 80 characters each", async () => {
  const hostile = ["bidi\u202Eexe.txt.bin", "line\nbreak.bin", "[click](command:workbench.action.quit).bin", "c".repeat(5000) + ".bin"];
  const files = Object.fromEntries(hostile.map((n) => [n, strToU8("b")]));
  const file = path.join(tmpRoot, "hostile-names.zip");
  fs.writeFileSync(file, declaring(zipSync(files), hostile, 600 * 1024 * 1024));
  const { send, dir } = await openPanel(file);
  pickedFolder = Uri.file(path.join(dir, "out-hostile"));
  notices.length = 0;
  await send({ type: "ready" });
  await send({ type: "extract" });
  const [[kind, message]] = notices;
  assert.equal(kind, "warning");
  assert.doesNotMatch(message, /[\u0000-\u001f\u007f-\u009f\u200e\u200f\u202a-\u202e\u2066-\u2069]/, "no control or direction characters");
  assert.doesNotMatch(message, /\[|\]/, "nothing that forms a link");
  assert.ok(message.length < 500, `${message.length} characters`);
  assert.match(message, /bidi\?exe\.txt\.bin, line\?break\.bin, \(click\)\(command:workbench\.action\.quit\)\.bin and 1 more\.$/);
});

test("Extract's message cuts a long name by characters: a cut never leaves half of a character", async () => {
  const long = "a".repeat(76) + "\u{1F600}" + "b".repeat(20) + ".bin";
  const file = path.join(tmpRoot, "emoji-name.zip");
  fs.writeFileSync(file, declaring(zipSync({ [long]: strToU8("b") }), [long], 600 * 1024 * 1024));
  const { send, dir } = await openPanel(file);
  pickedFolder = Uri.file(path.join(dir, "out-emoji"));
  notices.length = 0;
  await send({ type: "ready" });
  await send({ type: "extract" });
  const [[, message]] = notices;
  assert.doesNotMatch(message, /\p{Cs}/u, "no half of a character");
  assert.ok(message.endsWith(`: ${"a".repeat(76)}\u{1F600}....`), message);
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
