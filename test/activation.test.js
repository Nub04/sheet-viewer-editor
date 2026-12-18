// What activation loads: dist/extension.js must not carry the code that is loaded on first use
// (SheetJS, the Word editor, the PowerPoint controller and exporter).
const { test } = require("node:test");
const assert = require("node:assert/strict");
const path = require("path");

test("the extension bundle leaves the lazily loaded modules out", async () => {
  const result = await require("esbuild").build({
    absWorkingDir: path.join(__dirname, ".."),
    entryPoints: ["src/extension.ts"],
    bundle: true,
    platform: "node",
    format: "cjs",
    target: "node18",
    external: ["vscode"],
    write: false,
    metafile: true,
    outdir: "out",
    logLevel: "silent",
  });
  const inputs = Object.keys(result.metafile.inputs).map((p) => p.replace(/\\/g, "/"));
  const lazyModules = [
    "src/preview/pptx.ts",
    "src/preview/powerpoint.ts",
    "src/preview/slideMedia.ts",
    "src/sheet/workbook.ts",
    "src/docx/edit.ts",
  ];
  for (const lazy of lazyModules) {
    assert.ok(!inputs.includes(lazy), `${lazy} is loaded on first use, not at activation`);
  }
  assert.ok(!inputs.some((p) => p.includes("node_modules/xlsx/")), "SheetJS is not in extension.js");
});
