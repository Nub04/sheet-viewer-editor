// The thread, inside the reader's child process (workbookReader.ts), that reads one workbook
// with SheetJS and sends back the model serialized once (see sentModel), the message of the
// error the read threw, that the model is larger than the host may be sent (READ_REPLY_MB), or
// that the grid's message would be larger than the editor may post (MAX_POST_CHARS).
// Built into its own file, dist/workbookReadThread.js, so the child's main thread never loads
// SheetJS.
import { isMainThread, parentPort, workerData } from "worker_threads";
import { serialize } from "v8";
import type { LibraryFileType, Model } from "./workbook";
import { sentModel } from "./workbook";
import { READ_BOUNDS, ReadBounds, readWorkbook } from "./workbookRead";
import { jsonChars } from "../postSize";

// Tests load this file as a module to read a workbook in their own process and compare.
export { readWorkbook };

/**
 * The reader's answer for `bytes`, serialized: the model as sentModel packs it, the message of
 * the error the read threw, that the model is larger than `replyMb` MB, or that the grid's
 * message would take more than MAX_POST_CHARS characters (`bounds`, for tests, sets the read's
 * bounds lower; see ReadBounds).
 */
export function replyFor(bytes: Uint8Array, fileType: LibraryFileType, replyMb: number, bounds: Partial<ReadBounds> = {}): Uint8Array {
  const most = replyMb * 1024 * 1024;
  let reply: Buffer;
  try {
    const model = readWorkbook(bytes, fileType, bounds);
    if (gridChars(model, bounds.postChars ?? READ_BOUNDS.postChars) > (bounds.postChars ?? READ_BOUNDS.postChars)) {
      reply = serialize({ gridOver: true });
    } else {
      // Counted as it is packed, so a model far over the limit is never serialized.
      const sent = sentModel(model, most);
      reply = sent ? serialize(sent) : serialize({ replyOver: true });
      if (reply.length > most) reply = serialize({ replyOver: true });
    }
  } catch (err) {
    reply = serialize({ error: err instanceof Error ? err.message : String(err) });
  }
  return new Uint8Array(reply.buffer, reply.byteOffset, reply.byteLength);
}

/**
 * The characters of JSON of the part of the grid's message the model gives as it is: each
 * sheet's name, cells, notice and formula cache. The editor's message (see provider.ts's
 * gridMessage) holds these and more, so a model over `limit` here could not be shown, and is
 * not sent. Stops counting past `limit`.
 */
function gridChars(model: Model, limit: number): number {
  return jsonChars({ sheets: model.sheets.map((s) => ({ name: s.name, cells: s.cells, editable: s.editable, truncated: s.truncated, fc: s.fc })) }, limit);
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
