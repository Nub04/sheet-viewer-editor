"use strict";
// The sheet editor's Content Security Policy (src/sheet/provider.ts).
const test = require("node:test");
const assert = require("node:assert/strict");
const h = require("./helpers/sheet-provider.js");

test.after(h.cleanup);

test("the sheet editor's policy allows its own script and styles only, sends no form and keeps no <base>", async () => {
  const s = await h.open(Buffer.from("a,b\n1,2\n"), "p.csv");
  const csp = /http-equiv="Content-Security-Policy" content="([^"]*)"/.exec(s.panel.webview.html)[1];
  const directives = Object.fromEntries(
    csp
      .split(";")
      .map((d) => d.trim())
      .filter(Boolean)
      .map((d) => [d.split(/\s+/)[0], d.split(/\s+/).slice(1)]),
  );
  assert.deepEqual(directives["default-src"], ["'none'"]);
  assert.deepEqual(directives["form-action"], ["'none'"]);
  assert.deepEqual(directives["base-uri"], ["'none'"]);
  assert.ok(directives["script-src"].every((x) => /^'nonce-/.test(x)), "scripts only by nonce");
  s.close();
  s.doc.dispose();
});
