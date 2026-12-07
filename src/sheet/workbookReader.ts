// The child process that reads a workbook with SheetJS (see readProcess.ts). Built into its own
// file, dist/workbookReader.js, and started by the extension host with fork and READER_ARG.
//
// Its main thread only waits: for the one job the host sends, for the read, and for its channel
// to the host, and it exits when that channel closes, also while the read runs. The read runs
// in a thread of its own (workbookReadThread.ts) with the heap limit the host chose, so SheetJS
// never holds up the main thread, which never loads it. When the read reaches that limit, the
// thread is ended, or this whole process if V8 ends it, and the host says the file is too large
// either way. The thread is ended before its answer is sent on.
import * as path from "path";
import { isMainThread, Worker } from "worker_threads";
import { serialize } from "v8";
import { READER_ARG } from "./readProcess";

if (isMainThread && process.argv.includes(READER_ARG) && process.send) {
  const send = process.send.bind(process);
  const done = () => process.exit(0);
  // The host went away, or closed the channel: nothing is left to read for.
  process.on("disconnect", done);
  process.once("message", (job: { bytes: Uint8Array; fileType: string; heapMb: number; replyMb: number }) => {
    const reader = new Worker(path.join(__dirname, "workbookReadThread.js"), {
      workerData: { readerJob: { bytes: job.bytes, fileType: job.fileType, replyMb: job.replyMb } },
      resourceLimits: { maxOldGenerationSizeMb: job.heapMb },
    });
    // The thread's first word is the answer: its message, its error, or its exit.
    let answered = false;
    const answer = (message: object) => {
      if (answered) return;
      answered = true;
      send(message, done);
    };
    reader.once("message", (reply: Uint8Array) => {
      if (answered) return;
      answered = true;
      // The answer is all this process holds now: end the thread and its heap first.
      void reader.terminate().then(() => send({ reply }, done));
    });
    reader.once("error", (err: Error & { code?: string }) => {
      if (err.code === "ERR_WORKER_OUT_OF_MEMORY") answer({ limit: "heap" });
      else answer({ reply: serialize({ error: `Sheet Editor could not read this file: ${err.message}` }) });
    });
    reader.once("exit", (code) => answer({ reply: serialize({ error: `Sheet Editor could not read this file: its reader stopped (exit code ${code}).` }) }));
  });
}
