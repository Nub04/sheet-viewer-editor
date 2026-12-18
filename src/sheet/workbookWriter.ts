// The child process that writes an .ods, .xls or .xlsb file with SheetJS (see writeProcess.ts).
// Built into its own file, dist/workbookWriter.js, and started by the extension host with fork
// and WRITER_ARG.
//
// Its main thread checks each part the host sends (writeMessageError) and passes it on to a
// thread of its own, in this same file, which builds SheetJS's workbook from them as the host
// built it, and writes it. The main thread never loads SheetJS. A part it refuses ends the
// write with { error }.
//
// A heap limit does not bound this process: SheetJS's .xls and .xlsb writers keep most of what
// they build in buffers outside the heap (about 8 KB for each cell, measured). So the main
// thread, idle while the thread writes, reads the memory of the whole process every
// WRITE_WATCH_MS, and when it passes the job's limit ends the process, after a word on its
// error output that the host reads (WRITE_MEMORY_WORD). The thread's own heap limit
// (resourceLimits) ends it the same way.
//
// The bytes go back in parts of REPLY_PART_BYTES after their size, once the thread is ended.
// Then the process waits for the host to close the channel, so the host has the answer before
// it sees the exit, and ends itself then, or when the job's deadline passes (a little after the
// host's time limit, in case the channel's end never reaches it). It ends with SIGKILL to
// itself, which does not wait for the thread.
import * as fs from "fs";
import { isMainThread, parentPort, Worker, workerData } from "worker_threads";
import type * as XLSXType from "xlsx";
import { REPLY_PART_BYTES } from "./readProcess";
import {
  WRITER_ARG,
  WRITE_MEMORY_WORD,
  WriteCell,
  WriteState,
  writeMessageError,
} from "./writeProcess";

/** How often the main thread reads the process's memory, in milliseconds. */
const WRITE_WATCH_MS = 20;

/** Ends this process now, its thread too. */
function end(): void {
  try {
    process.kill(process.pid, "SIGKILL");
  } catch {
    process.exit(0);
  }
}

/** Says on the error output that the write needed more memory (of the process, or the thread's heap) than it may use, and ends the process. */
function outOfMemory(what: "memory" | "heap"): void {
  try {
    fs.writeSync(2, `${WRITE_MEMORY_WORD} (${what})\n`);
  } catch {
    /* the host judges by the exit alone */
  }
  end();
}

if (isMainThread && process.argv.includes(WRITER_ARG) && process.send) {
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
  process.on("disconnect", end);
  const state: WriteState = {
    sheets: 0,
    rows: 0,
    sheetRows: 0,
    cells: 0,
    ended: false,
  };
  let thread: Worker | undefined;
  let failed = false;
  const fail = (why: string) => {
    if (failed) return;
    failed = true;
    void thread?.terminate();
    send({ error: why });
  };
  process.on("message", (message: unknown) => {
    if (failed || state.ended) return;
    const why = writeMessageError(message, state);
    if (why !== undefined) {
      fail(why);
      return;
    }
    if (!thread) {
      const job = state.job!;
      setTimeout(end, job.deadlineMs);
      const most = job.memoryMb * 1024 * 1024;
      setInterval(() => {
        if (process.memoryUsage.rss() > most) outOfMemory("memory");
      }, WRITE_WATCH_MS);
      const t = new Worker(__filename, {
        workerData: { writerThread: true },
        resourceLimits: { maxOldGenerationSizeMb: job.heapMb },
      });
      thread = t;
      t.once("message", (reply: Uint8Array | { error: string }) => {
        if (failed) return;
        if (!(reply instanceof Uint8Array)) {
          fail(reply.error);
          return;
        }
        // The answer is all this process holds now: end the thread and its memory first.
        void t.terminate().then(() => sendReply(reply));
      });
      t.once("error", (err: Error & { code?: string }) => {
        if (err.code === "ERR_WORKER_OUT_OF_MEMORY") outOfMemory("heap");
        else fail(`the writer failed: ${err.message}`);
      });
    }
    thread.postMessage(message);
  });
} else if (
  !isMainThread &&
  (workerData as { writerThread?: boolean } | null)?.writerThread &&
  parentPort
) {
  const port = parentPort;
  // Loaded here, in the thread: the main thread never holds SheetJS.
  // eslint-disable-next-line @typescript-eslint/no-require-imports
  const XLSX = require("xlsx") as typeof XLSXType;
  const wb = XLSX.utils.book_new();
  let bookType: XLSXType.BookType = "xls";
  let date1904 = false;
  let data: (WriteCell | undefined)[][] = [];
  port.on("message", (m: Record<string, unknown>) => {
    if ("job" in m) {
      const j = m.job as { bookType: XLSXType.BookType; date1904: boolean };
      bookType = j.bookType;
      date1904 = j.date1904;
    } else if ("sheet" in m) {
      const s = m.sheet as { name: string; ref: string | null };
      data = [];
      const ws: XLSXType.WorkSheet = {
        "!data": data as XLSXType.CellObject[][],
      };
      if (s.ref !== null) ws["!ref"] = s.ref;
      XLSX.utils.book_append_sheet(wb, ws, s.name);
    } else if ("rows" in m) {
      const r = m.rows as { at: number; data: (WriteCell | undefined)[][] };
      // As the host held them: a row it had none for stays a hole.
      for (let i = 0; i < r.data.length; i++) {
        const row = r.data[i];
        if (row !== undefined && row !== null) data[r.at + i] = row;
      }
      if (data.length < r.at + r.data.length)
        data.length = r.at + r.data.length;
    } else if ("end" in m) {
      if (date1904) wb.Workbook = { WBProps: { date1904: true } };
      let out: Uint8Array;
      try {
        out = new Uint8Array(XLSX.write(wb, { type: "array", bookType }));
      } catch (err) {
        port.postMessage({
          error: `the writer failed: ${err instanceof Error ? err.message : String(err)}`,
        });
        return;
      }
      port.postMessage(out, [out.buffer as ArrayBuffer]);
    }
  });
}
