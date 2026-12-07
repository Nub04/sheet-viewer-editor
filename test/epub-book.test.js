// EPUB package reading (src/webview/epub.ts Book) on a fake DOM: which zip
// entries the book takes as chapters and resources.
const test = require("node:test");
const assert = require("node:assert/strict");
const fs = require("fs");
const os = require("os");
const path = require("path");
const { zipSync, strToU8 } = require("fflate");
const { loadTs } = require("./helpers/bundle");
const { installDom } = require("./webview-logic-dom");

/**
 * Enough of DOMParser for the package documents below: elements found by local
 * name, their attributes and text. The test writes these documents itself, so a
 * pattern match stands in for an XML parser.
 */
class FakeXmlDocument {
  constructor(text) {
    this.text = text;
  }
  getElementsByTagNameNS(_ns, local) {
    const out = [];
    const open = new RegExp(`<(?:[\\w.-]+:)?${local}\\b([^>]*?)(/?)>`, "g");
    for (let m; (m = open.exec(this.text)); ) {
      const attrs = new Map();
      for (const a of m[1].matchAll(/([\w:.-]+)="([^"]*)"/g)) attrs.set(a[1], a[2]);
      let textContent = "";
      if (!m[2]) {
        const close = this.text.indexOf("</", open.lastIndex);
        textContent = close < 0 ? "" : this.text.slice(open.lastIndex, close);
      }
      out.push({ localName: local, textContent, children: [], getAttribute: (n) => attrs.get(n) ?? null, getAttributeNS: () => null });
    }
    return out;
  }
  getElementsByTagName() {
    return [];
  }
}

installDom();
globalThis.DOMParser = class {
  parseFromString(text) {
    return new FakeXmlDocument(text);
  }
};

function loadBook() {
  const dir = fs.mkdtempSync(path.join(os.tmpdir(), "sve-entry-"));
  const entry = path.join(dir, "entry.ts");
  fs.writeFileSync(entry, `export { Book } from ${JSON.stringify(path.join(__dirname, "..", "src", "webview", "epub.ts"))};`);
  try {
    return loadTs(entry).Book;
  } finally {
    fs.rmSync(dir, { recursive: true, force: true });
  }
}
const Book = loadBook();

function epub(items, spine) {
  const files = {
    mimetype: "application/epub+zip",
    "META-INF/container.xml":
      '<?xml version="1.0"?><container xmlns="urn:oasis:names:tc:opendocument:xmlns:container"><rootfiles>' +
      '<rootfile full-path="OEBPS/content.opf" media-type="application/oebps-package+xml"/></rootfiles></container>',
    "OEBPS/content.opf":
      '<?xml version="1.0"?><package xmlns="http://www.idpf.org/2007/opf" version="3.0"><metadata xmlns:dc="http://purl.org/dc/elements/1.1/">' +
      "<dc:title>Book</dc:title></metadata><manifest>" +
      items.map(([id, href]) => `<item id="${id}" href="${href}" media-type="application/xhtml+xml"/>`).join("") +
      "</manifest><spine>" +
      spine.map((id) => `<itemref idref="${id}"/>`).join("") +
      "</spine></package>",
    "OEBPS/ch1.xhtml": '<html xmlns="http://www.w3.org/1999/xhtml"><body><p>One</p></body></html>',
  };
  return zipSync(Object.fromEntries(Object.entries(files).map(([n, t]) => [n, strToU8(t)])));
}

test("a manifest item whose file is named like an Object.prototype member, and missing, is not a chapter", () => {
  const bytes = epub(
    [
      ["c", "/constructor"],
      ["t", "../toString"],
      ["ch1", "ch1.xhtml"],
    ],
    ["c", "t", "ch1"],
  );
  const book = new Book(bytes, "fallback");
  assert.equal(book.title, "Book");
  assert.deepEqual(
    book.spine.map((i) => i.path),
    ["OEBPS/ch1.xhtml"],
  );
  assert.equal(book.resourceUrl("toString"), undefined);
  assert.equal(book.resourceUrl("hasOwnProperty"), undefined);
});

/** `zip` with the uncompressed size its directory declares for `name` set to `size`. */
function declaring(zip, name, size) {
  const b = Buffer.from(zip);
  const sig = Buffer.from([0x50, 0x4b, 1, 2]);
  for (let at = b.indexOf(sig); at >= 0; at = b.indexOf(sig, at + 4)) {
    if (b.toString("utf8", at + 46, at + 46 + b.readUInt16LE(at + 28)) === name) b.writeUInt32LE(size, at + 24);
  }
  return new Uint8Array(b);
}

test("a book whose zip declares a part of more than 512 MB is refused before room is made for it, and an ordinary one opens as before", () => {
  const bytes = epub([["ch1", "ch1.xhtml"]], ["ch1"]);
  assert.equal(new Book(bytes, "fallback").spine.length, 1);
  // fflate would make room for 600 MB for a chapter of 70 bytes.
  assert.throws(() => new Book(declaring(bytes, "OEBPS/ch1.xhtml", 600 * 1024 * 1024), "fallback"), {
    message: "This file cannot be read here: one of its parts unpacks to more than 512 MB.",
  });
});
