// The thread, inside the reader's child process (workbookReader.ts), that reads one workbook
// with SheetJS and sends back the model serialized once (see sentModel), the message of the
// error the read threw, or that the model is larger than the host may be sent (READ_REPLY_MB).
// Built into its own file, dist/workbookReadThread.js, so the child's main thread never loads
// SheetJS.
import { isMainThread, parentPort, workerData } from "worker_threads";
import { serialize } from "v8";
import type { LibraryFileType } from "./workbook";
import { sentModel } from "./workbook";
import { readWorkbook } from "./workbookRead";

// Tests load this file as a module to read a workbook in their own process and compare.
export { readWorkbook };

/**
 * The reader's answer for `bytes`, serialized: the model as sentModel packs it, the message of
 * the error the read threw, or that the model is larger than `replyMb` MB.
 */
export function replyFor(bytes: Uint8Array, fileType: LibraryFileType, replyMb: number): Uint8Array {
  const most = replyMb * 1024 * 1024;
  let reply: Buffer;
  try {
    // Counted as it is packed, so a model far over the limit is never serialized.
    const sent = sentModel(readWorkbook(bytes, fileType), most);
    reply = sent ? serialize(sent) : serialize({ replyOver: true });
    if (reply.length > most) reply = serialize({ replyOver: true });
  } catch (err) {
    reply = serialize({ error: err instanceof Error ? err.message : String(err) });
  }
  return new Uint8Array(reply.buffer, reply.byteOffset, reply.byteLength);
}

const job = (workerData as { readerJob?: { bytes: Uint8Array; fileType: LibraryFileType; replyMb: number } } | undefined)?.readerJob;
if (!isMainThread && parentPort && job) {
  const answer = replyFor(job.bytes, job.fileType, job.replyMb);
  try {
    parentPort.postMessage(answer, [answer.buffer as ArrayBuffer]);
  } catch {
    // A buffer that cannot move is copied.
    parentPort.postMessage(answer);
  }
}
