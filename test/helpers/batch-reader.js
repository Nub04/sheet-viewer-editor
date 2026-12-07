"use strict";
// One process that reads every workbook a test file recorded (see read-model.js): each with the
// code the reader's thread runs (dist/workbookReadThread.js's replyFor), each answer sent back
// over the kind of channel the extension uses, with advanced serialization. What it leaves
// out is the reader's own process and thread around that code, the same for every file, which
// test/hostile-read.test.js covers.
const path = require("path");
const thread = require(path.join(__dirname, "..", "..", "dist", "workbookReadThread.js"));
process.on("message", (job) => process.send({ reply: thread.replyFor(job.bytes, job.fileType, job.replyMb) }));
process.on("disconnect", () => process.exit(0));
