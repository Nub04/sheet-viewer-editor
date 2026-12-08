"use strict";
// The Word preview's links (src/webview/docx.ts), with docx-preview replaced by a stand-in that adds
// the links a document can hold. VS Code's webview listens for clicks on links further up (its
// handleInnerClick, on the window) and opens any link it sees, whatever its scheme, even when the
// page has called preventDefault: a listener on the document stands in for it here.
const test = require("node:test");
const assert = require("node:assert/strict");
const esbuild = require("esbuild");
const fs = require("fs");
const os = require("os");
const path = require("path");
const { installDom, flush } = require("./webview-logic-dom.js");

const ROOT = path.join(__dirname, "..");

/** docx.ts bundled with docx-preview replaced by `stub` (a module's source). */
function loadDocx(stub) {
  const dir = fs.mkdtempSync(path.join(os.tmpdir(), "sve-docx-"));
  try {
    const stubFile = path.join(dir, "docx-preview-stub.js");
    fs.writeFileSync(stubFile, stub);
    const outfile = path.join(dir, "docx.js");
    esbuild.buildSync({ absWorkingDir: ROOT, entryPoints: ["src/webview/docx.ts"], outfile, bundle: true, format: "cjs", platform: "node", target: "node18", logLevel: "silent", alias: { "docx-preview": stubFile } });
    delete require.cache[outfile];
    return require(outfile);
  } finally {
    fs.rmSync(dir, { recursive: true, force: true });
  }
}

const STUB = `
exports.renderAsync = async (blob, pages, styles, options) => {
  globalThis.docxOptions = options;
  for (const href of ["https://example.com/a", "http://example.com/b", "command:workbench.action.terminal.new", "file:///etc/passwd", "vscode:extension/x", "#part2", "mailto:a@example.com"]) {
    const a = document.createElement("a");
    a.setAttribute("href", href);
    const span = document.createElement("span");
    a.append(span);
    pages.append(a);
  }
};`;

async function page() {
  const dom = installDom({});
  loadDocx(STUB);
  await dom.message({ type: "load", name: "a.docx", bytes: new Uint8Array([1, 2, 3]) });
  await flush();
  // What reaches the listener above the page (VS Code's).
  const above = [];
  dom.document.addEventListener("click", (ev) => above.push(ev.target.closest("a").getAttribute("href")));
  const click = (href) => {
    const a = dom.document.querySelectorAll("a").find((x) => x.getAttribute("href") === href);
    // The click lands on the text inside the link.
    return dom.fire(a.childNodes[0], "click", { button: 0 });
  };
  return { dom, above, click, opened: () => dom.posted.filter((m) => m.type === "openExternal").map((m) => m.url) };
}

test("Word preview: a link opens in the browser only when it is http or https, and VS Code never sees it", async () => {
  const p = await page();
  for (const href of ["https://example.com/a", "http://example.com/b", "command:workbench.action.terminal.new", "file:///etc/passwd", "vscode:extension/x", "mailto:a@example.com"]) {
    const ev = p.click(href);
    assert.equal(ev.defaultPrevented, true, href);
  }
  assert.deepEqual(p.opened(), ["https://example.com/a", "http://example.com/b"]);
  assert.deepEqual(p.above, [], "no link reached the listener above the page");
});

test("Word preview: a link to a place in the document is left to the webview, which scrolls to it", async () => {
  const p = await page();
  const ev = p.click("#part2");
  assert.equal(ev.defaultPrevented, false);
  assert.deepEqual(p.above, ["#part2"]);
  assert.deepEqual(p.opened(), []);
});

test("Word preview: altChunk parts (HTML the document embeds) are not rendered", async () => {
  await page();
  assert.equal(globalThis.docxOptions.renderAltChunks, false);
});
