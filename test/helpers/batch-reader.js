"use strict";
// One process that reads every workbook a test file recorded (see read-model.js): each with the
// code the reader's thread runs (dist/workbookReadThread.js's replyFor), each answer sent back
// over the kind of channel the extension uses, with advanced serialization. What it leaves
// out is the reader's own process and thread around that code, the same for every file, which
// test/hostile-read.test.js covers.
const path = require("path");
const thread = require(path.join(__dirname, "..", "..", "dist", "workbookReadThread.js"));
// The answer goes as the reader sends it: its size, then parts of 256 KB (see readProcess.ts).
process.on("message", (job) => {
  const reply = thread.replyFor(job.bytes, job.fileType, job.replyMb);
  process.send({ replyBytes: reply.byteLength });
  for (let at = 0; at < reply.byteLength; at += 256 * 1024) process.send({ part: reply.subarray(at, at + 256 * 1024) });
});
process.on("disconnect", () => process.exit(0));
