// Bundle a TypeScript source file to CommonJS in a temporary folder and load it,
// so tests can exercise modules that the build does not emit on their own.
const esbuild = require("esbuild");
const fs = require("fs");
const os = require("os");
const path = require("path");

const ROOT = path.join(__dirname, "..", "..");

function loadTs(relPath, { platform = "node" } = {}) {
  const dir = fs.mkdtempSync(path.join(os.tmpdir(), "sve-test-"));
  const outfile = path.join(dir, path.basename(relPath).replace(/\.ts$/, ".js"));
  esbuild.buildSync({
    absWorkingDir: ROOT,
    entryPoints: [relPath],
    outfile,
    bundle: true,
    format: "cjs",
    platform,
    target: "node18",
    logLevel: "silent",
  });
  try {
    return require(outfile);
  } finally {
    fs.rmSync(dir, { recursive: true, force: true });
  }
}

module.exports = { loadTs };
