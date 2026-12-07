// The extension host's side of reading a workbook with SheetJS (fix round 2 of the security
// review of 2026-12-06). SheetJS can build far more than a file holds, and take minutes doing
// it, so it reads in a child process (workbookReader.ts) with a heap limit and a time limit.
// A process of its own, not a worker thread: a worker that reaches its heap limit can end the
// whole process it runs in, and that would be the extension host (measured: 2 of about 40
// runs at the limit). A child that does so ends alone.
//
// The child is the extension's own bundled reader, started by its absolute path with Node's
// fork (in VS Code, Electron run as Node), no shell, no inherited stdio but its error output,
// and an environment reduced to what Node needs. It ends when it has answered, and the host
// kills it when the read is aborted (the document closed), when it reaches the time limit,
// when the extension stops, and when it has not exited soon after it answered. The child
// itself exits when its channel to the host closes, also while it reads.
//
// One read runs at a time, and the others wait their turn: each child may use up to its heap
// limit, so two at once could use twice that.
import { ChildProcess, fork } from "child_process";
import * as fs from "fs";
import * as os from "os";
import * as path from "path";
import { deserialize } from "v8";
import type { LibraryFileType, SentModel } from "./workbook";
import { READ_HEAP_MAX_MB, READ_HEAP_MIN_MB, READ_REPLY_MB, READ_TIME_MS, countText } from "./limits";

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
}

/** The argument that tells the reader's bundle it was started as the reader (see workbookReader.ts). */
export const READER_ARG = "--sheet-editor-reader";
/** How long a child may take to exit after it answered before it is killed. */
const EXIT_GRACE_MS = 2000;
const MB = 1024 * 1024;

/** What the child sends: its answer (a v8-serialized { model } or { error }), or that its read reached the heap limit. */
type Message = { reply: Uint8Array } | { limit: "heap" };

interface Read {
  bytes: Uint8Array;
  fileType: LibraryFileType;
  options: ReadOptions;
  resolve(model: SentModel): void;
  reject(err: Error): void;
  settled: boolean;
  child?: ChildProcess;
  timer?: ReturnType<typeof setTimeout>;
  onAbort?: () => void;
}

const queue: Read[] = [];
let running: Read | undefined;

/** The error a read ends with when its document closes or the extension stops first. */
export class ReadCancelled extends Error {
  constructor() {
    super("The file was closed before it was read.");
    this.name = "AbortError";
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

let settings: { heapMb?: number; timeoutMs: number; replyMb: number; memory: () => MemoryReading } = {
  timeoutMs: READ_TIME_MS,
  replyMb: READ_REPLY_MB,
  memory: () => ({ totalMb: Math.floor(os.totalmem() / MB), availableMb: availableMb() }),
};

/** Sets the limits of the reads whose options give none, and how memory is read: tests use their own. */
export function setReadLimits(next: { heapMb?: number; timeoutMs?: number; replyMb?: number; memory?: () => MemoryReading }): void {
  settings = { ...settings, ...next };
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
  return new Promise<SentModel>((resolve, reject) => {
    if (options.signal?.aborted) {
      reject(new ReadCancelled());
      return;
    }
    const read: Read = { bytes, fileType, options, resolve, reject, settled: false };
    if (options.signal) {
      read.onAbort = () => settle(read, new ReadCancelled());
      options.signal.addEventListener("abort", read.onAbort, { once: true });
    }
    queue.push(read);
    next();
  });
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
  start(read);
}

/** Lets the next read start: once the child has exited, so two never overlap. */
function release(read: Read): void {
  if (running !== read) return;
  running = undefined;
  next();
}

/** Ends the child now: SIGKILL, or TerminateProcess on Windows (fork runs no shell, so it is the reader itself). */
function kill(child: ChildProcess): void {
  if (child.exitCode === null && child.signalCode === null) child.kill("SIGKILL");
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
  else if (!answered) kill(child);
  else {
    // It exits once its answer is sent; one that does not is killed.
    const late = setTimeout(() => kill(child), EXIT_GRACE_MS);
    child.once("exit", () => clearTimeout(late));
    if (child.connected) child.disconnect();
  }
  if (result instanceof Error) read.reject(result);
  else read.resolve(result);
}

function start(read: Read): void {
  const { heapMb, timeoutMs, replyMb, memory, short } = readLimits(read.options);
  const name = read.options.name ? `"${read.options.name}"` : "this file";
  const tooLarge = (why: string) => new Error(`Sheet Editor cannot open ${name}: it is too large or too complex to read here (${why}). The file is unchanged.`);
  const heapReached = () =>
    short
      ? new Error(
          `Sheet Editor cannot open ${name}: reading it needs more memory than is free right now. It used more than ${countText(heapMb)} MB, ` +
            `the most a read may use while ${countText(memory.availableMb ?? 0)} MB are free. Close other programs and open it again. The file is unchanged.`,
        )
      : tooLarge(`reading it needed more than ${countText(heapMb)} MB of memory`);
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
      env: readerEnv(),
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
  child.on("message", (message: Message) => {
    if ("limit" in message) {
      settle(read, heapReached());
      return;
    }
    let reply: SentModel | { error: string } | { replyOver: true };
    try {
      reply = deserialize(message.reply) as typeof reply;
    } catch (err) {
      settle(read, new Error(`Sheet Editor could not read this file: its reader's answer could not be read (${err instanceof Error ? err.message : String(err)}).`));
      return;
    }
    if ("model" in reply) settle(read, reply, true);
    else if ("replyOver" in reply) settle(read, tooLarge(`its cells and formulas come to more than ${countText(replyMb)} MB`), true);
    else settle(read, new Error(reply.error), true);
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
  read.timer = setTimeout(() => settle(read, tooLarge(`reading it took longer than ${countText(seconds)} second${seconds === 1 ? "" : "s"}`)), timeoutMs);
  child.send({ bytes: read.bytes, fileType: read.fileType, heapMb, replyMb }, (err) => {
    if (err) settle(read, cannotStart(err.message));
  });
}

/**
 * The child's environment: what Node needs, and nothing from the host's (no NODE_OPTIONS).
 * ELECTRON_RUN_AS_NODE makes VS Code's Electron run as Node; Windows needs SystemRoot; TZ
 * keeps the host's time zone if it set one.
 */
function readerEnv(): NodeJS.ProcessEnv {
  const env: NodeJS.ProcessEnv = { ELECTRON_RUN_AS_NODE: "1" };
  if (process.env.TZ !== undefined) env.TZ = process.env.TZ;
  if (process.platform === "win32" && process.env.SystemRoot) env.SystemRoot = process.env.SystemRoot;
  return env;
}

function cannotStart(why: string): Error {
  return new Error(`Sheet Editor could not start the reader for this file: ${why}. The file is unchanged.`);
}
