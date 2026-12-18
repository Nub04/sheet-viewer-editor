// The child process that reads a workbook with SheetJS (see readProcess.ts). Built into its own
// file, dist/workbookReader.js, and started by the extension host with fork and READER_ARG.
//
// Its main thread only waits: for the one job the host sends, for the read, and for its channel
// to the host. The read runs in a thread of its own (workbookReadThread.ts) with the heap limit
// the host chose, so SheetJS never holds up the main thread, which never loads it. When the
// read reaches that limit, the thread is ended, or this whole process if V8 ends it, and the
// host says the file is too large either way. The thread is ended before its answer is sent on.
//
// The answer goes in parts of REPLY_PART_BYTES, each sent once the one before is written, after
// its size (see replyParts in readProcess.ts).
//
// After its answer the process waits for the host to close the channel, so the host has the
// answer before it sees the exit. When the channel closes, before, during or after the read,
// the process ends at once: with SIGKILL to itself, not process.exit, which first waits for
// the thread, and a thread inside one long call of V8's own (a replace on a long string) does
// not stop until that call returns. It also ends itself when the job's deadline passes, a
// little after the host's time limit, in case the channel's end never reaches it.
import * as path from "path";
import { isMainThread, Worker } from "worker_threads";
import { serialize } from "v8";
import { READER_ARG, REPLY_PART_BYTES } from "./readProcess";

/** Ends this process now, its threads too. */
function end(): void {
  try {
    process.kill(process.pid, "SIGKILL");
  } catch {
    process.exit(0);
  }
}

if (isMainThread && process.argv.includes(READER_ARG) && process.send) {
  const send = process.send.bind(process);
  const sendReply = (reply: Uint8Array) => {
    let at = 0;
    const next = (err: Error | null) => {
      if (err || at >= reply.byteLength) return;
      const part = reply.subarray(at, (at += REPLY_PART_BYTES));
      send({ part }, undefined, undefined, next);
    };
    send({ replyBytes: reply.byteLength }, undefined, undefined, next);
  };
  // The host went away, or closed the channel: nothing is left to read or answer for.
  process.on("disconnect", end);
  process.once("message", (job: { bytes: Uint8Array; fileType: string; heapMb: number; replyMb: number; deadlineMs?: number }) => {
    if (typeof job.deadlineMs === "number" && job.deadlineMs > 0) setTimeout(end, job.deadlineMs);
    const reader = new Worker(path.join(__dirname, "workbookReadThread.js"), {
      workerData: { readerJob: { bytes: job.bytes, fileType: job.fileType, replyMb: job.replyMb } },
      resourceLimits: { maxOldGenerationSizeMb: job.heapMb },
    });
    // The thread's first word is the answer: its message, its error, or its exit.
    let answered = false;
    const first = () => !answered && (answered = true);
    reader.once("message", (reply: Uint8Array) => {
      if (!first()) return;
      // The answer is all this process holds now: end the thread and its heap first.
      void reader.terminate().then(() => sendReply(reply));
    });
    reader.once("error", (err: Error & { code?: string }) => {
      if (!first()) return;
      if (err.code === "ERR_WORKER_OUT_OF_MEMORY") send({ limit: "heap" });
      else sendReply(serialize({ error: `Sheet Editor could not read this file: ${err.message}` }));
    });
    reader.once("exit", (code) => {
      if (first()) sendReply(serialize({ error: `Sheet Editor could not read this file: its reader stopped (exit code ${code}).` }));
    });
  });
}
