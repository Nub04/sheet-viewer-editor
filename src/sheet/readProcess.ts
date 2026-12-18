// The extension host's side of reading a workbook with SheetJS (fix round 2 of the security
// review of 2026-12-06). SheetJS can build far more than a file holds, and take minutes doing
// it, so it reads in a child process (workbookReader.ts) with a heap limit and a time limit.
// A process of its own, not a worker thread: a worker that reaches its heap limit can end the
// whole process it runs in, and that would be the extension host (measured: 2 of about 40
// runs at the limit). A child that does so ends alone.
//
// The child is the extension's own bundled reader, started by its absolute path with Node's
// fork (in VS Code, Electron run as Node), no shell, no inherited stdio but its error output,
// and an environment reduced to what Node needs. It answers and then waits: the host closes
// the channel once it holds the answer, and the child ends itself when the channel closes,
// also while it reads. So its exit never comes before its answer (on Windows the exit can be
// delivered before the last read of the channel). The host kills it when the read is aborted
// (the document closed), when it reaches the time limit, when the extension stops, and when
// it has not exited soon after the channel closed. The child also ends itself a little after
// the host's time limit, in case the channel's end never reaches it.
//
// One read runs at a time, and the others wait their turn: each child may use up to its heap
// limit, so two at once could use twice that.
import { ChildProcess, fork } from "child_process";
import * as fs from "fs";
import * as os from "os";
import * as path from "path";
import { deserialize } from "v8";
import type { LibraryFileType, SentModel } from "./workbook";
import { MAX_POST_CHARS, READ_HEAP_MAX_MB, READ_HEAP_MIN_MB, READ_REPLY_MB, READ_TIME_MS, countText } from "./limits";

export interface ReadOptions {
  /** Ends the read (the child, or its place in the queue) when it aborts. */
  signal?: AbortSignal;
  /** The file's name, for the messages. */
  name?: string;
  /** The child's heap limit in MB; by default it follows the machine's memory (see readHeapMb). */
  heapMb?: number;
  /** The child's time limit in milliseconds; READ_TIME_MS unless a test sets another. */
  timeoutMs?: number;
  /** The child's script; workbookReader.js next to this bundle unless a test names another. */
  readerFile?: string;
  /**
   * Told when the read starts ("reading"), and while it waits for another read to end, which
   * one: its file's name, or undefined when that read gave none.
   */
  onState?: (state: "reading" | { behind: string | undefined }) => void;
  /**
   * The document the read is for, the same object for each of its reads: a read that waits for
   * it takes the place in the queue of its read that waited before (one replaced by a newer
   * version of the file), not a place at the back.
   */
  slot?: { place?: number };
}

/** The argument that tells the reader's bundle it was started as the reader (see workbookReader.ts). */
export const READER_ARG = "--sheet-editor-reader";
/** How long a child may take to exit after it answered before it is killed. */
export const EXIT_GRACE_MS = 2000;
/** How long past the host's time limit the child ends itself (see workbookReader.ts). */
export const CHILD_DEADLINE_EXTRA_MS = 5000;
/** How long after a kill the next read may start even if the killed child has not exited. */
export const RELEASE_AFTER_KILL_MS = 5000;
const MB = 1024 * 1024;

/** Room above the reply limit for the few bytes around the model in a serialized answer. */
const REPLY_HEADROOM = 1024 * 1024;

/**
 * The most bytes of its answer the reader sends in one message. Node 26.14 reads a channel into
 * a buffer it keeps until a later read does not fit in it, and on Windows makes that buffer as
 * large as the message being read: an answer sent as one message stayed in the host's memory,
 * as large as the answer, for as long as the host ran.
 */
export const REPLY_PART_BYTES = 256 * 1024;

const unreadable = (why: string) => ({ error: `Sheet Editor could not read this file: its reader's answer could not be read (${why}).` });

/**
 * What the reader's answer says: the model it sent, that its read reached the heap limit or the
 * model the reply limit, or the error it gives. The answer is `{ limit: "heap" }`, or, put
 * together by replyParts, `{ reply }` with a v8-serialized `{ model, strings }`, `{ error }`,
 * `{ replyOver: true }` or `{ gridOver: true }` (the grid's message would pass MAX_POST_CHARS).
 * The form is checked here and the model's in receivedModel (workbook.ts): the answer must have
 * the shape the reader sends, so a file cannot make the host take in something else. The reader
 * runs the extension's own code with VS Code's rights, not in a sandbox: this is no bound on
 * what a reader that was taken over could make the host do.
 */
export function readerAnswer(message: unknown, replyMb: number): ReaderAnswer {
  if (typeof message !== "object" || message === null) return unreadable("it is not an object");
  if ((message as { limit?: unknown }).limit === "heap") return { limit: "heap" };
  const bytes = (message as { reply?: unknown }).reply;
  if (!(bytes instanceof Uint8Array)) return unreadable("it holds no answer");
  if (bytes.byteLength > replyMb * MB + REPLY_HEADROOM) return unreadable(`it is ${countText(bytes.byteLength)} bytes, more than the reply limit`);
  let reply: unknown;
  try {
    reply = deserialize(bytes);
  } catch (err) {
    return unreadable(err instanceof Error ? err.message : String(err));
  }
  // Inside a try too: nothing the answer holds may end the read with another message.
  let why: string | undefined;
  try {
    why = answerShapeError(reply, bytes.byteLength);
  } catch (err) {
    why = err instanceof Error ? err.message : String(err);
  }
  if (why !== undefined) return unreadable(why);
  const r = reply as Record<string, unknown>;
  if ("model" in r) return { sent: r as unknown as SentModel };
  if ("replyOver" in r) return { limit: "reply" };
  if ("gridOver" in r) return { limit: "grid" };
  if (typeof r.error === "string") return { error: r.error };
  return unreadable("it holds no model and no error");
}

/**
 * Why the deserialized answer `value` is not one the reader sends, or undefined when it is.
 * The reader sends one known shape (see sentModel in workbook.ts): `{ model, strings }`,
 * `{ replyOver: true }`, `{ gridOver: true }` or `{ error }`. Each value of it is checked for its type here: plain
 * objects with only the reader's keys, lists, Maps and the typed arrays each field holds.
 * Anything else that v8 can carry (a boxed string, whose Object.keys gives one key per
 * character; a Date; a Set; an object of another prototype) is refused before it is looked
 * into. Field values the reader computes (lengths against each other, indices in range) are
 * checked after this, by checkSent and receivedModel.
 *
 * Its cost has a bound. Deserializing keeps identity, so one list, object or typed array can be
 * reached from many places for the bytes of one (4,194,304 rows that were one list took 8 MB
 * and raised the host's peak by 249 MB, and an edit to one row would have changed them all).
 * The reader never sends a container twice, so one reached twice is refused. Every place of
 * every list, Map, object and typed array (by its bytes) is counted against `budget`, the
 * answer's size: each place of an honest answer costs at least one byte of it. A length is
 * counted before its list is walked, and the walk follows the shape with loops as deep as it
 * is; it holds one entry per container it has seen.
 */
export function answerShapeError(value: unknown, budget: number): string | undefined {
  let left = budget;
  /** Counts `n` places; false once past the budget. */
  const spend = (n: number) => (left -= n + 1) >= 0;
  const seen = new Set<object>();
  /** False when `v` was reached before: the reader sends no container twice. */
  const once = (v: object) => seen.size === seen.add(v).size - 1;
  const twice = "it holds one list or object in more than one place";
  const over = "it holds more than its size in places";
  let shared = false;
  /** Each container is checked once: reached again, `shared` is set and it is not of its kind. */
  const first = (v: object) => once(v) || ((shared = true), false);
  const plain = (v: unknown): v is Record<string, unknown> =>
    typeof v === "object" && v !== null && Object.getPrototypeOf(v) === Object.prototype && first(v);
  const list = (v: unknown): v is unknown[] => Array.isArray(v) && Object.getPrototypeOf(v) === Array.prototype && first(v);
  const typed = (v: unknown, ...kinds: { prototype: object }[]): boolean => kinds.some((k) => typeof v === "object" && v !== null && Object.getPrototypeOf(v) === k.prototype);
  const index = (v: unknown) => typeof v === "number" && Number.isInteger(v) && v >= 0;
  /** Whether the plain object `v` has only the keys in `known` (counted); `why` when not. */
  const keysOf = (v: Record<string, unknown>, known: readonly string[], why: string): string | undefined => {
    const keys = Object.keys(v);
    if (!spend(keys.length)) return over;
    for (const k of keys) if (!known.includes(k)) return why;
    return undefined;
  };
  /** A list of texts (counted), or why not. */
  const texts = (v: unknown, why: string): string | undefined => {
    if (!list(v)) return why;
    if (!spend(v.length)) return over;
    for (let i = 0; i < v.length; i++) if (typeof v[i] !== "string") return why;
    return undefined;
  };
  /** A typed array of one of `kinds` (its bytes counted), or why not. */
  const array = (v: unknown, why: string, ...kinds: { prototype: object }[]): string | undefined => {
    if (!typed(v, ...kinds) || !first(v as object)) return why;
    return spend((v as ArrayBufferView).byteLength) ? undefined : over;
  };
  /** A packed text: a text, the index of a shared one, or null for "as the cell". */
  const packedText = (v: unknown) => v === null || typeof v === "string" || index(v);

  const check = (): string | undefined => {
    if (!plain(value)) return "it is not an object";
    let why = keysOf(value, ["model", "strings", "replyOver", "gridOver", "error"], "it holds a field the reader does not send");
    if (why) return why;
    if ("error" in value) return typeof value.error === "string" && !("model" in value) ? undefined : "its error is not text";
    if ("replyOver" in value) return value.replyOver === true && !("model" in value) ? undefined : "it says its reply is over the limit in another way";
    if ("gridOver" in value) return value.gridOver === true && !("model" in value) ? undefined : "it says its grid is over the bound in another way";
    if ((why = texts(value.strings, "its shared texts are not texts"))) return why;
    const model = value.model;
    if (!plain(model)) return "it holds no model";
    if ((why = keysOf(model, ["fileType", "sheets", "names", "namesCut", "xlsx", "date1904", "lineBreaksLost"], "its model holds a field the reader does not send"))) return why;
    if (typeof model.fileType !== "string") return "its file type is not text";
    if (model.date1904 !== undefined && typeof model.date1904 !== "boolean") return "its date system is not true or false";
    if (model.lineBreaksLost !== undefined && typeof model.lineBreaksLost !== "boolean") return "its line breaks are not true or false";
    if (model.namesCut !== undefined && !index(model.namesCut)) return "its count of defined names is not a count";
    const sheets = model.sheets;
    if (!list(sheets)) return "its sheets are not a list";
    if (!spend(sheets.length)) return over;
    for (let n = 0; n < sheets.length; n++) {
      const sheet = sheets[n];
      if (!plain(sheet)) return "a sheet is not one";
      if ((why = keysOf(sheet, ["name", "cells", "editable", "fc", "kept", "truncated"], "a sheet holds a field the reader does not send"))) return why;
      if (typeof sheet.name !== "string" || typeof sheet.editable !== "boolean") return "a sheet has no name";
      if (sheet.truncated !== undefined && typeof sheet.truncated !== "string") return "a sheet's notice is not text";
      const cells = sheet.cells;
      if (!list(cells)) return "a sheet has no cells";
      if (!spend(cells.length)) return over;
      for (let r = 0; r < cells.length; r++) {
        const row = cells[r];
        if (!list(row)) return "a row is not a row";
        if (!spend(row.length)) return over;
        for (let c = 0; c < row.length; c++) {
          const cell = row[c];
          if (typeof cell !== "string" && !index(cell) && !(cell === undefined && !(c in row))) return "a cell is not text";
        }
      }
      const fc = sheet.fc;
      if (fc !== undefined) {
        if (!plain(fc)) return "a formula cache is not one";
        const keys = Object.keys(fc);
        if (!spend(keys.length)) return over;
        for (const key of keys) {
          const cached = fc[key];
          if (!list(cached) || cached.length !== 2 || !spend(2)) return "a formula cache entry is not one";
          const stored = cached[1];
          if (!packedText(cached[0]) || !(stored === undefined || stored === null || ["string", "number", "boolean"].includes(typeof stored))) return "a formula cache entry is not one";
        }
      }
      const kept = sheet.kept;
      if (kept !== undefined) {
        const bad = "its kept cells do not match";
        if (!plain(kept)) return bad;
        if ((why = keysOf(kept, ["width", "textAt", "text", "valueAt", "valueText", "value", "format", "formats", "formulaAt", "formulaFormat"], bad))) return why;
        if (!index(kept.width)) return bad;
        for (const at of [kept.textAt, kept.valueAt, kept.formulaAt]) if ((why = array(at, bad, Uint32Array, Float64Array))) return why;
        if ((why = array(kept.value, bad, Float64Array))) return why;
        for (const f of [kept.format, kept.formulaFormat]) if ((why = array(f, bad, Uint16Array, Uint32Array))) return why;
        for (const t of [kept.text, kept.valueText, kept.formats]) if ((why = texts(t, bad))) return why;
      }
    }
    if (model.names !== undefined) {
      const names = model.names;
      const bad = "its defined names are not names";
      if (!list(names)) return bad;
      if (!spend(names.length)) return over;
      for (let i = 0; i < names.length; i++) {
        const n = names[i];
        if (!plain(n) || (why = keysOf(n, ["Name", "Ref", "Sheet", "Comment"], bad))) return why ?? bad;
        if (typeof n.Name !== "string" || typeof n.Ref !== "string" || (n.Sheet !== undefined && !index(n.Sheet)) || (n.Comment !== undefined && typeof n.Comment !== "string")) return bad;
      }
    }
    if (model.xlsx !== undefined) {
      const x = model.xlsx;
      const bad = "its package layout is not one";
      if (!plain(x)) return bad;
      if ((why = keysOf(x, ["fileType", "bytes", "sheetNames", "sheetParts", "workbookPart", "layoutError", "snapshot", "formulas"], bad))) return why;
      if (typeof x.fileType !== "string" || typeof x.workbookPart !== "string" || (x.layoutError !== undefined && typeof x.layoutError !== "string")) return bad;
      if ((why = array(x.bytes, bad, Uint8Array))) return why;
      if ((why = texts(x.sheetNames, bad))) return why;
      const parts = x.sheetParts;
      if (!list(parts) || !spend(parts.length)) return bad;
      for (let i = 0; i < parts.length; i++) if (parts[i] !== null && typeof parts[i] !== "string") return bad;
      if (!list(x.snapshot) || x.snapshot.length !== 0) return bad;
      const formulas = x.formulas;
      if (!list(formulas) || !spend(formulas.length)) return "its formula texts are not a list of at most one for each sheet";
      for (let i = 0; i < formulas.length; i++) {
        const texts = formulas[i];
        if (!(texts instanceof Map) || Object.getPrototypeOf(texts) !== Map.prototype || !first(texts)) return "its formula texts are not a list of at most one for each sheet";
        if (!spend(texts.size)) return over;
        for (const [key, text] of texts) if (typeof key !== "string" || !packedText(text)) return "a formula text is not text";
      }
    }
    return undefined;
  };
  const why = check();
  return why !== undefined && shared ? twice : why;
}

type ReaderAnswer = { sent: SentModel } | { limit: "heap" | "reply" | "grid" } | { error: string };

/**
 * Puts the reader's answer together. The reader sends `{ limit: "heap" }` alone, or
 * `{ replyBytes }`, the size of its serialized answer, then the answer in order in `{ part }`s
 * of at most REPLY_PART_BYTES. The function this gives takes each message and gives what
 * readerAnswer makes of the whole answer once its last part is in, undefined before. A size
 * over the reply limit is refused when it is given, before room is made for it. Once it has
 * given an answer (the whole one, or a refusal), every later message is refused at once:
 * messages already read from the channel still arrive after the host closes it, and a new size
 * then would make room for another answer.
 */
export function replyParts(replyMb: number): (message: unknown) => ReaderAnswer | undefined {
  let answered = false;
  const take = replyTaker(replyMb);
  return (message) => {
    if (answered) return unreadable("it sent more after its answer");
    const answer = take(message);
    if (answer !== undefined) answered = true;
    return answer;
  };
}

function replyTaker(replyMb: number): (message: unknown) => ReaderAnswer | undefined {
  const take = partsTaker<ReaderAnswer>(replyMb * MB + REPLY_HEADROOM, (whole) => readerAnswer({ reply: whole }, replyMb), unreadable);
  return (message) => {
    if (typeof message === "object" && message !== null && (message as { limit?: unknown }).limit === "heap") return { limit: "heap" };
    return take(message);
  };
}

/**
 * Puts together an answer a child sends in parts (see workbookReader.ts and workbookWriter.ts):
 * `{ replyBytes }`, its size, at most `most`, then the answer in order in `{ part }`s. The
 * function this gives takes each message and gives `whole` of the answer once its last part is
 * in, `refuse` of why when a message is not the next one, and undefined in between.
 */
export function partsTaker<T>(most: number, whole: (bytes: Uint8Array) => T, refuse: (why: string) => T): (message: unknown) => T | undefined {
  let reply: Uint8Array | undefined;
  let got = 0;
  return (message) => {
    if (typeof message !== "object" || message === null) return refuse("it is not an object");
    const size = (message as { replyBytes?: unknown }).replyBytes;
    if (size !== undefined) {
      if (reply) return refuse("it gave its size twice");
      if (typeof size !== "number" || !Number.isInteger(size) || size < 1) return refuse("its size is not a count of bytes");
      if (size > most) return refuse(`it is ${countText(size)} bytes, more than the reply limit`);
      // Not filled with zeros: it is read only once each of its bytes is written.
      reply = Buffer.allocUnsafeSlow(size);
      return undefined;
    }
    const part = (message as { part?: unknown }).part;
    if (!(part instanceof Uint8Array)) return refuse("it holds no part of an answer");
    if (!reply) return refuse("a part came before its size");
    if (part.byteLength === 0 || got + part.byteLength > reply.byteLength) return refuse("its parts do not come to its size");
    reply.set(part, got);
    got += part.byteLength;
    if (got < reply.byteLength) return undefined;
    const done = reply;
    reply = undefined;
    return whole(done);
  };
}

interface Read {
  /** Its place in the queue: reads start in this order. */
  place: number;
  bytes: Uint8Array;
  fileType: LibraryFileType;
  options: ReadOptions;
  resolve(model: SentModel): void;
  reject(err: Error): void;
  settled: boolean;
  child?: ChildProcess;
  timer?: ReturnType<typeof setTimeout>;
  /** Started by a kill: lets the next read start if this child does not exit. */
  releaseTimer?: ReturnType<typeof setTimeout>;
  onAbort?: () => void;
}

const queue: Read[] = [];
/** The place the next read that has none takes. */
let nextPlace = 0;
/** The place of the read that started last: a slot's place before it has been passed. */
let startedPlace = -1;
let running: Read | undefined;

/** The error a read ends with when its document closes or the extension stops first. */
export class ReadCancelled extends Error {
  constructor() {
    super("The file was closed before it was read.");
    this.name = "AbortError";
  }
}

/**
 * The error a read ends with when the file reached one of its limits: the heap limit, the time
 * limit, the reply limit, or (set by the editor) the size of the grid it would send. Reading
 * the same bytes again would end the same way.
 */
export class ReadRefused extends Error {
  /**
   * `temporary` when the heap limit was lowered because little memory was free: the same file
   * may read once more memory is free.
   */
  constructor(
    message: string,
    readonly limit: "heap" | "time" | "reply" | "grid",
    readonly temporary = false,
  ) {
    super(message);
    this.name = "ReadRefused";
  }
}

/** The machine's memory in MB: its total, and what is available now, where there is a real reading of that. */
export interface MemoryReading {
  totalMb: number;
  availableMb?: number;
}

/** The most heap a read may have on a machine with `totalMb` MB: a quarter of it, at least READ_HEAP_MIN_MB and at most READ_HEAP_MAX_MB. */
export function readHeapCeilingMb(totalMb: number): number {
  return Math.min(READ_HEAP_MAX_MB, Math.max(READ_HEAP_MIN_MB, Math.floor(totalMb / 4)));
}

/**
 * The heap limit of a read in MB (see limits.ts): the ceiling, and where available memory can
 * be read, no more than half of it, but never less than READ_HEAP_MIN_MB.
 */
export function readHeapMb({ totalMb, availableMb }: MemoryReading): number {
  const ceiling = readHeapCeilingMb(totalMb);
  return availableMb === undefined ? ceiling : Math.min(ceiling, Math.max(READ_HEAP_MIN_MB, Math.floor(availableMb / 2)));
}

/**
 * The memory available now in MB, where there is a real reading of it: on Windows
 * os.freemem(), which is the available physical memory; on Linux the MemAvailable line of
 * /proc/meminfo (os.freemem() gives MemFree with an older libuv). Elsewhere, macOS included,
 * none: os.freemem() there counts only free pages, few on a machine in good health.
 */
export function availableMb(
  platform: string = process.platform,
  meminfo: () => string = () => fs.readFileSync("/proc/meminfo", "utf8"),
  freemem: () => number = os.freemem,
): number | undefined {
  if (platform === "win32") return Math.floor(freemem() / MB);
  if (platform !== "linux") return undefined;
  try {
    const line = /^MemAvailable:\s+(\d+) kB$/m.exec(meminfo());
    return line ? Math.floor(Number(line[1]) / 1024) : undefined;
  } catch {
    return undefined;
  }
}

/**
 * The machine's memory in MB, or the limit of the container this runs in where that is lower:
 * process.constrainedMemory(), where Node has it (not in the Node of older VS Code) and it
 * gives a real limit, not 0 (none known) and not more than the machine has (some systems give
 * the largest number there is for "no limit").
 */
export function totalMb(
  totalmem: number = os.totalmem(),
  constrained: number | undefined = (process as { constrainedMemory?: () => number }).constrainedMemory?.(),
): number {
  const limit = typeof constrained === "number" && constrained > 0 && constrained < totalmem ? constrained : totalmem;
  return Math.floor(limit / MB);
}

let settings: { heapMb?: number; timeoutMs: number; replyMb: number; memory: () => MemoryReading } = {
  timeoutMs: READ_TIME_MS,
  replyMb: READ_REPLY_MB,
  memory: () => ({ totalMb: totalMb(), availableMb: availableMb() }),
};

/** Sets the limits of the reads whose options give none, and how memory is read: tests use their own. */
export function setReadLimits(next: { heapMb?: number; timeoutMs?: number; replyMb?: number; memory?: () => MemoryReading }): void {
  settings = { ...settings, ...next };
}

/** How a child is killed, how long after a kill the next read may start anyway, and where that is logged: tests use their own. */
let hooks: { kill: (child: ChildProcess) => void; releaseAfterKillMs: number; log: (line: string) => void } = {
  kill: (child) => child.kill("SIGKILL"),
  releaseAfterKillMs: RELEASE_AFTER_KILL_MS,
  log: (line) => console.warn(line),
};
export function setReadHooks(next: Partial<typeof hooks>): typeof hooks {
  const before = hooks;
  hooks = { ...hooks, ...next };
  return before;
}

/**
 * The limits a read starting now uses, the memory reading they follow, and whether available
 * memory set the heap limit below its ceiling.
 */
export function readLimits(options: ReadOptions = {}): { heapMb: number; timeoutMs: number; replyMb: number; memory: MemoryReading; short: boolean } {
  const memory = settings.memory();
  const fixed = options.heapMb ?? settings.heapMb;
  const heapMb = fixed ?? readHeapMb(memory);
  return {
    heapMb,
    timeoutMs: options.timeoutMs ?? settings.timeoutMs,
    replyMb: settings.replyMb,
    memory,
    short: fixed === undefined && heapMb < readHeapCeilingMb(memory.totalMb),
  };
}

/** Whether a read's child is running (until it has exited), its process id, and how many reads wait. */
export function readState(): { running: boolean; pid?: number; waiting: number } {
  return { running: running !== undefined, pid: running?.child?.pid, waiting: queue.length };
}

/** Reads `bytes` with SheetJS in a child process, after the reads before it. See workbook.ts's parseModel. */
export function readInChild(bytes: Uint8Array, fileType: LibraryFileType, options: ReadOptions = {}): Promise<SentModel> {
  if (options.signal?.aborted) return Promise.reject(new ReadCancelled());
  // No closure here refers to `bytes`, only the read, which lets them go when it ends. The stack
  // of a read's error refers to these closures, and a closure that referred to `bytes` kept the
  // whole file for as long as anything kept that error.
  // A document's read that waited and was replaced left its place in the slot.
  const kept = options.slot?.place;
  const place = kept !== undefined && kept > startedPlace ? kept : nextPlace++;
  if (options.slot) options.slot.place = place;
  const read: Read = { place, bytes, fileType, options, resolve: () => {}, reject: () => {}, settled: false };
  const done = new Promise<SentModel>((resolve, reject) => {
    read.resolve = resolve;
    read.reject = reject;
  });
  if (options.signal) {
    read.onAbort = () => settle(read, new ReadCancelled());
    options.signal.addEventListener("abort", read.onAbort, { once: true });
  }
  let at = queue.length;
  while (at > 0 && queue[at - 1].place > place) at--;
  queue.splice(at, 0, read);
  if (running) options.onState?.({ behind: running.options.name });
  next();
  return done;
}

/** Ends every read, running or waiting, as cancelled, and kills the running child: the extension is stopping. */
export function stopAllReads(): void {
  for (const read of [...queue, ...(running ? [running] : [])]) settle(read, new ReadCancelled());
}

function next(): void {
  if (running) return;
  const read = queue.shift();
  if (!read) return;
  running = read;
  // Started: the document's next read takes a new place.
  if (read.options.slot) read.options.slot.place = undefined;
  startedPlace = Math.max(startedPlace, read.place);
  read.options.onState?.("reading");
  for (const waiting of queue) waiting.options.onState?.({ behind: read.options.name });
  // A callback may have ended it (an abort): then settle let the next read start instead.
  if (read.settled) return;
  start(read);
}

/** Lets the next read start: once the child has exited, so two never overlap. */
function release(read: Read): void {
  if (running !== read) return;
  running = undefined;
  next();
}

/**
 * Ends the child now: SIGKILL, or TerminateProcess on Windows (fork runs no shell, so it is
 * the reader itself). A child that has still not exited RELEASE_AFTER_KILL_MS later (a process
 * the system cannot end at once) no longer holds up the reads after it: they start, and that
 * is logged.
 */
function kill(read: Read, child: ChildProcess): void {
  if (child.exitCode !== null || child.signalCode !== null) return;
  hooks.kill(child);
  if (read.releaseTimer) return;
  read.releaseTimer = setTimeout(() => {
    if (running !== read || child.exitCode !== null || child.signalCode !== null) return;
    hooks.log(`Sheet Editor: the workbook reader (process ${child.pid}) has not exited ${hooks.releaseAfterKillMs} ms after it was killed; the next read starts anyway.`);
    release(read);
  }, hooks.releaseAfterKillMs);
}

/** Ends `read` once, with its model or an error. A child that answered is left to exit, and killed if it does not; any other is killed. */
function settle(read: Read, result: SentModel | Error, answered = false): void {
  if (read.settled) return;
  read.settled = true;
  if (read.timer) clearTimeout(read.timer);
  if (read.onAbort) read.options.signal?.removeEventListener("abort", read.onAbort);
  const waiting = queue.indexOf(read);
  if (waiting >= 0) queue.splice(waiting, 1);
  const child = read.child;
  if (!child) release(read);
  else if (!answered) kill(read, child);
  else {
    // It ends itself when the channel closes; one that does not is killed.
    const late = setTimeout(() => kill(read, child), EXIT_GRACE_MS);
    child.once("exit", () => clearTimeout(late));
    if (child.connected) child.disconnect();
  }
  if (result instanceof Error) read.reject(result);
  else read.resolve(result);
  // The read stays known until its child exits. It keeps neither the file nor, through its
  // promise, the answer as it came in, which the open document must not hold.
  read.resolve = read.reject = () => {};
  read.bytes = new Uint8Array(0);
}

function start(read: Read): void {
  if (read.settled) return;
  const { heapMb, timeoutMs, replyMb, memory, short } = readLimits(read.options);
  const name = read.options.name ? `"${read.options.name}"` : "this file";
  const tooLarge = (why: string, limit: ReadRefused["limit"]) =>
    new ReadRefused(`Sheet Editor cannot open ${name}: it is too large or too complex to read here (${why}). The file is unchanged.`, limit);
  const gridTooLarge = () =>
    new ReadRefused(
      `Sheet Editor cannot open ${name}: it is too large to show here (its grid would take more than ${countText(Math.round(MAX_POST_CHARS / MB))} MB of text to send to the editor). The file is unchanged.`,
      "grid",
    );
  const heapReached = () =>
    short
      ? new ReadRefused(
          `Sheet Editor cannot open ${name}: reading it needs more memory than is free right now. It used more than ${countText(heapMb)} MB, ` +
            `the most a read may use while ${countText(memory.availableMb ?? 0)} MB are free. Close other programs and open it again. The file is unchanged.`,
          "heap",
          true,
        )
      : tooLarge(`reading it needed more than ${countText(heapMb)} MB of memory`, "heap");
  const file = read.options.readerFile ?? path.join(__dirname, "workbookReader.js");
  if (!path.isAbsolute(file) || !fs.existsSync(file)) {
    settle(read, cannotStart(`its file ${file} is missing`));
    return;
  }
  let child: ChildProcess;
  try {
    child = fork(file, [READER_ARG], {
      execArgv: [`--max-old-space-size=${heapMb}`],
      serialization: "advanced",
      stdio: ["ignore", "ignore", "pipe", "ipc"],
      cwd: path.dirname(file),
      env: childEnv(),
      windowsHide: true,
    });
  } catch (err) {
    settle(read, cannotStart(err instanceof Error ? err.message : String(err)));
    return;
  }
  read.child = child;
  // The end of its error output, to tell a heap limit from another failure.
  let stderr = "";
  child.stderr?.on("data", (chunk: Buffer) => (stderr = (stderr + chunk.toString("utf8")).slice(-8192)));
  const take = replyParts(replyMb);
  child.on("message", (message: unknown) => {
    // Settled (answered, refused, aborted or timed out): nothing it sends now is taken in.
    if (read.settled) return;
    const answer = take(message);
    if (answer === undefined) return;
    if ("sent" in answer) settle(read, answer.sent, true);
    // The reader does not know the file's name: its refusals say "this workbook", which the
    // host names, as its own refusals do.
    // A function, so a "$&" or "$'" in the file's name is not read as a pattern.
    else if ("error" in answer) settle(read, new Error(read.options.name ? answer.error.replace(/^Sheet Editor cannot open this workbook:/, () => `Sheet Editor cannot open ${name}:`) : answer.error), true);
    else if (answer.limit === "reply") settle(read, tooLarge(`its cells and formulas come to more than ${countText(replyMb)} MB`, "reply"), true);
    // As the editor says it when it counts the message itself (see provider.ts's checkShowable).
    else if (answer.limit === "grid") settle(read, gridTooLarge(), true);
    else settle(read, heapReached());
  });
  child.on("error", (err) => {
    settle(read, cannotStart(err.message));
    // A child that never started has no exit to wait for.
    if (child.pid === undefined) release(read);
  });
  // Its error output is read to the end before the exit is judged: V8 writes why it stopped
  // there. Not on "close", which does not come once the host has closed the channel.
  let stderrOpen = child.stderr !== null;
  child.stderr?.once("close", () => (stderrOpen = false));
  child.on("exit", (code, signal) => {
    if (read.releaseTimer) clearTimeout(read.releaseTimer);
    // Answered, aborted or timed out already: nothing to judge, and the next read may start.
    if (read.settled) {
      release(read);
      return;
    }
    const judge = () => {
      if (/heap out of memory|Reached heap limit|Allocation failed/i.test(stderr)) settle(read, heapReached());
      else settle(read, new Error(`Sheet Editor could not read this file: its reader stopped (${signal ?? `exit code ${code}`}) before it answered.`));
      release(read);
    };
    if (!stderrOpen || !child.stderr) {
      judge();
      return;
    }
    const late = setTimeout(judge, 1000);
    child.stderr.once("close", () => {
      clearTimeout(late);
      judge();
    });
  });
  const seconds = Math.round(timeoutMs / 1000);
  read.timer = setTimeout(() => settle(read, tooLarge(`reading it took longer than ${countText(seconds)} second${seconds === 1 ? "" : "s"}`, "time")), timeoutMs);
  child.send({ bytes: read.bytes, fileType: read.fileType, heapMb, replyMb, deadlineMs: timeoutMs + CHILD_DEADLINE_EXTRA_MS }, (err) => {
    if (err) settle(read, cannotStart(err.message));
  });
}

/**
 * The environment of a child (the reader's, and the writer's in writeProcess.ts): what Node needs, and nothing from the host's (no NODE_OPTIONS).
 * ELECTRON_RUN_AS_NODE makes VS Code's Electron run as Node; Windows needs SystemRoot; TZ
 * keeps the host's time zone if it set one.
 */
export function childEnv(): NodeJS.ProcessEnv {
  const env: NodeJS.ProcessEnv = { ELECTRON_RUN_AS_NODE: "1" };
  if (process.env.TZ !== undefined) env.TZ = process.env.TZ;
  if (process.platform === "win32" && process.env.SystemRoot) env.SystemRoot = process.env.SystemRoot;
  return env;
}

function cannotStart(why: string): Error {
  return new Error(`Sheet Editor could not start the reader for this file: ${why}. The file is unchanged.`);
}
