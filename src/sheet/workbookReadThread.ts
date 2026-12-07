// The thread, inside the reader's child process (workbookReader.ts), that reads one workbook
// with SheetJS and sends back the model serialized once (see sentModel), or the message of the
// error the read threw. Built into its own file, dist/workbookReadThread.js, so the child's
// main thread never loads SheetJS.
import { isMainThread, parentPort, workerData } from "worker_threads";
import { serialize } from "v8";
import type { LibraryFileType } from "./workbook";
import { sentModel } from "./workbook";
import { readWorkbook } from "./workbookRead";

// Tests load this file as a module to read a workbook in their own process and compare.
export { readWorkbook };

const job = (workerData as { readerJob?: { bytes: Uint8Array; fileType: LibraryFileType } } | undefined)?.readerJob;
if (!isMainThread && parentPort && job) {
  let reply: Buffer;
  try {
    reply = serialize({ model: sentModel(readWorkbook(job.bytes, job.fileType)) });
  } catch (err) {
    reply = serialize({ error: err instanceof Error ? err.message : String(err) });
  }
  const answer = new Uint8Array(reply.buffer, reply.byteOffset, reply.byteLength);
  try {
    parentPort.postMessage(answer, [answer.buffer as ArrayBuffer]);
  } catch {
    // A buffer that cannot move is copied.
    parentPort.postMessage(answer);
  }
}
