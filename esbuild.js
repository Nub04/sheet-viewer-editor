// Build script. `node esbuild.js` for a dev build, `--production` to minify,
// `--watch` to rebuild on change.
const esbuild = require("esbuild");
const fs = require("fs");
const path = require("path");

const production = process.argv.includes("--production");
const watch = process.argv.includes("--watch");
const root = __dirname;
const dist = path.join(root, "dist");
const webviewOut = path.join(dist, "webview");

// One script per webview. Each preview loads only its own file.
const WEBVIEWS = [
  "grid",
  "docx",
  "pptx",
  "epub",
  "xmind",
  "font",
  "archive",
  "heic",
  "icns",
  "tiff",
  "psd",
];

// Stylesheet for each webview: the shared base plus its own rules.
const STYLES = {
  grid: ["css/grid.css"],
  docx: ["common.css", "css/docx.css"],
  pptx: ["common.css", "css/pptx.css"],
  epub: ["common.css", "css/epub.css"],
  xmind: ["common.css", "css/xmind.css"],
  font: ["common.css", "css/font.css"],
  archive: ["common.css", "css/archive.css"],
  heic: ["common.css", "css/image.css"],
  icns: ["common.css", "css/image.css"],
  tiff: ["common.css", "css/image.css"],
  psd: ["common.css", "css/image.css"],
};

const shared = {
  bundle: true,
  minify: production,
  sourcemap: !production,
  sourcesContent: false,
  legalComments: production ? "none" : "inline",
  logLevel: "info",
};

const builds = [
  ...(production
    ? []
    : [
        {
          // Host-side PowerPoint helpers as a plain CommonJS file, so the tests can
          // load them without VS Code. Not shipped in the production build.
          ...shared,
          entryPoints: { powerpoint: "src/preview/powerpoint.ts" },
          outdir: dist,
          format: "cjs",
          platform: "node",
          target: "node18",
          external: [],
        },
      ]),
  {
    // Extension host. SheetJS, the Word editor and the PowerPoint preview are
    // separate files loaded on first use, so activation stays small.
    ...shared,
    entryPoints: { extension: "src/extension.ts" },
    outdir: dist,
    format: "cjs",
    platform: "node",
    target: "node18",
    external: ["vscode"],
  },
  {
    ...shared,
    // workbookReader reads workbooks with SheetJS in a child process (see src/sheet/readProcess.ts),
    // and workbookWriter writes .ods, .xls and .xlsb files in one (see src/sheet/writeProcess.ts).
    entryPoints: { workbook: "src/sheet/workbook.ts", workbookReader: "src/sheet/workbookReader.ts", workbookReadThread: "src/sheet/workbookReadThread.ts", workbookWriter: "src/sheet/workbookWriter.ts", docxedit: "src/docx/edit.ts", pptx: "src/preview/pptx.ts" },
    outdir: dist,
    format: "cjs",
    platform: "node",
    target: "node18",
    external: ["vscode", "./formula.js"],
  },
  {
    ...shared,
    entryPoints: Object.fromEntries(WEBVIEWS.map((n) => [n, `src/webview/${n}.ts`])),
    outdir: webviewOut,
    format: "iife",
    platform: "browser",
    target: "chrome108",
    // ag-psd and docx-preview reference these Node modules behind feature checks.
    external: ["fs", "path", "crypto", "stream", "buffer", "util", "canvas"],
  },
];

function copyStatic() {
  fs.mkdirSync(webviewOut, { recursive: true });
  const media = path.join(root, "media");
  // The formula engine is plain JS used by both the host and the grid.
  fs.copyFileSync(path.join(media, "formula.js"), path.join(dist, "formula.js"));
  fs.copyFileSync(path.join(media, "formula.js"), path.join(webviewOut, "formula.js"));
  const heif = path.join(root, "node_modules", "libheif-js", "libheif-wasm");
  fs.copyFileSync(path.join(heif, "libheif.js"), path.join(webviewOut, "libheif.js"));
  fs.copyFileSync(path.join(heif, "libheif.wasm"), path.join(webviewOut, "libheif.wasm"));
  // Slide exporter: shipped next to the extension bundle, run by the host through PowerShell.
  fs.copyFileSync(path.join(root, "scripts", "export-slides.ps1"), path.join(dist, "export-slides.ps1"));
  for (const [name, parts] of Object.entries(STYLES)) {
    let css = parts.map((p) => fs.readFileSync(path.join(media, p), "utf8")).join("\n");
    if (production) css = css.replace(/\/\*[\s\S]*?\*\//g, "").replace(/\s*\n\s*/g, "\n");
    fs.writeFileSync(path.join(webviewOut, `${name}.css`), css);
  }
}

async function main() {
  fs.rmSync(dist, { recursive: true, force: true });
  const contexts = await Promise.all(builds.map((b) => esbuild.context(b)));
  copyStatic();
  if (watch) {
    await Promise.all(contexts.map((c) => c.watch()));
    return;
  }
  await Promise.all(contexts.map((c) => c.rebuild()));
  await Promise.all(contexts.map((c) => c.dispose()));
}

main().catch((e) => {
  console.error(e);
  process.exit(1);
});
