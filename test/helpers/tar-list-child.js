// Lists a tar given on stdin (base64) with archive.ts, in its own process, so that a reader that
// never returns can be stopped from outside: a loop in the reader is synchronous, and node:test's
// timeout cannot interrupt it. Prints { entries, ms }.
const { loadTs } = require("./bundle");
const { openArchive } = loadTs("src/preview/archive.ts");

const chunks = [];
process.stdin.on("data", (c) => chunks.push(c));
process.stdin.on("end", async () => {
  const bytes = new Uint8Array(Buffer.from(Buffer.concat(chunks).toString(), "base64"));
  const t0 = Date.now();
  const archive = await openArchive("tar", undefined, async () => bytes);
  const entries = (await archive.list()).map((e) => ({ path: e.path, size: e.size }));
  process.stdout.write(JSON.stringify({ entries, ms: Date.now() - t0 }));
});
