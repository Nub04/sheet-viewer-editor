// The extension host's side of writing an .ods, .xls or .xlsb file with SheetJS in a child
// process (workbookWriter.ts). SheetJS's writers for those formats hold many times the
// workbook in memory while they write: in the extension host, a save as .xls of 10,000 rows of
// four columns raised its peak from 205 to 812 MB, and in 0.5.5 one as .xlsb reached 994 MB. In a child of
// its own, with a limit on its memory (WRITE_MEMORY_MB), a write that does not fit ends that
// child alone, and the save fails with a note; the extension host goes on.
//
// The workbook the save built (rewriteWorkbook in workbook.ts) is sent to the child in parts
// of rows, each once the one before is written, so the host never holds a second copy of it
// in one piece. The child sends the file's bytes back in parts (see partsTaker), which the
// host checks (their size and their first bytes) before the save writes them where it writes
// every other file. The child gets no environment but what Node needs (see childEnv), a
// private empty working folder, removed once it has exited (or later, see sweepStaleDirs), and no stdio but its error
// output; it checks every part it is sent (see writeMessageError). Closing the editor, a second
// save of the same document and the extension stopping kill it. One write runs at a time.
import { ChildProcess, fork } from "child_process";
import * as fs from "fs";
import * as os from "os";
import * as path from "path";
import {
  EXIT_GRACE_MS,
  RELEASE_AFTER_KILL_MS,
  childEnv,
  partsTaker,
} from "./readProcess";
import {
  MAX_WORKBOOK_CELLS,
  MAX_WORKBOOK_SHEETS,
  WRITE_BASE_MB,
  WRITE_HEAP_MB,
  WRITE_MB_PER_CELL,
  WRITE_MB_PER_EMPTY_CELL,
  WRITE_MEMORY_MB,
  WRITE_REPLY_MB,
  WRITE_TIME_BASE_MS,
  WRITE_TIME_PER_CELL_MS,
  countText,
} from "./limits";

/** The argument that tells the writer's bundle it was started as the writer (see workbookWriter.ts). */
export const WRITER_ARG = "--sheet-editor-writer";
/** What the writer says on its error output when it ends for want of memory (see workbookWriter.ts). */
export const WRITE_MEMORY_WORD =
  "Sheet Editor writer: reached its memory limit";
/** The formats written in the child; .xlsx, .xlsm, .csv and .tsv are written in the host. */
export type ChildBookType = "ods" | "xls" | "xlsb";
export const CHILD_WRITE_TYPES: ReadonlySet<string> = new Set<ChildBookType>([
  "ods",
  "xls",
  "xlsb",
]);
/** The most cells sent in one part. */
export const WRITE_PART_CELLS = 16_384;
/** The most characters of one text or formula of a cell sent to the writer. */
const MAX_CELL_CHARS = 1_000_000;
/** The keys a cell the save builds may have (see rewriteWorkbook and applyFormulas). */
const CELL_KEYS = new Set(["t", "v", "f", "z", "w"]);
const CELL_TYPES = new Set(["n", "s", "b", "e", "d", "z"]);
const MB = 1024 * 1024;

/** A cell as SheetJS holds it. */
export interface WriteCell {
  t: string;
  v?: unknown;
  f?: string;
  z?: string | number;
  w?: string;
}
/** A sheet as SheetJS holds it in dense mode: its range and its rows. */
export interface WriteSheet {
  "!ref"?: string;
  "!data"?: (WriteCell | undefined)[][];
}
/** What the save built for SheetJS's writer (see rewriteWorkbook): the sheets in order and the 1904 date flag. */
export interface WriteJob {
  bookType: ChildBookType;
  sheets: { name: string; sheet: WriteSheet }[];
  date1904: boolean;
}

/** The parts the host sends, in this order: one `job`, then for each sheet one `sheet` and its `rows`, then `end`. */
export type WriteMessage =
  | { job: WriteJobHead }
  | { sheet: { name: string; ref: string | null; rows: number } }
  | { rows: { at: number; data: (WriteCell | undefined)[][] } }
  | { end: true };

/** The first part: the job's type, counts, and limits (the heap of the thread that writes, the memory of the whole process, the time). */
export interface WriteJobHead {
  bookType: ChildBookType;
  sheets: number;
  cells: number;
  date1904: boolean;
  heapMb: number;
  memoryMb: number;
  deadlineMs: number;
}

/** What the writer has taken in so far (see writeMessageError). */
export interface WriteState {
  job?: WriteJobHead;
  sheets: number;
  rows: number;
  sheetRows: number;
  cells: number;
  ended: boolean;
}

/** The cells of a sheet as its range counts them: rows times columns. */
export function sheetCells(sheet: WriteSheet): number {
  const ref = sheet["!ref"];
  const m = ref ? /^([A-Z]+)(\d+)(?::([A-Z]+)(\d+))?$/.exec(ref) : null;
  if (!m) return 0;
  const col = (s: string) =>
    [...s].reduce((n, ch) => n * 26 + ch.charCodeAt(0) - 64, 0);
  const rows = (m[4] ? Number(m[4]) : Number(m[2])) - Number(m[2]) + 1;
  const cols = (m[3] ? col(m[3]) : col(m[1])) - col(m[1]) + 1;
  return Math.max(0, rows) * Math.max(0, cols);
}

/** The cells of a job: `range`, rows times columns of each sheet's range; `filled`, those with a value (or a formula). */
export function jobCells(job: WriteJob): { range: number; filled: number } {
  let range = 0;
  let cells = 0;
  for (const { sheet } of job.sheets) {
    range += sheetCells(sheet);
    for (const row of sheet["!data"] ?? []) cells += filled(row);
  }
  return { range, filled: cells };
}

/**
 * The memory in MB the writer is expected to need for `filled` cells with a value of `bookType`
 * in ranges of `range` cells: WRITE_BASE_MB, WRITE_MB_PER_CELL for each with a value, and
 * WRITE_MB_PER_EMPTY_CELL for each other cell of the ranges (see limits.ts).
 */
export function writeEstimateMb(
  bookType: ChildBookType,
  filled: number,
  range: number,
): number {
  return (
    WRITE_BASE_MB +
    filled * WRITE_MB_PER_CELL[bookType] +
    Math.max(0, range - filled) * WRITE_MB_PER_EMPTY_CELL[bookType]
  );
}

/** The time limit of a write of `cells` cells in milliseconds: WRITE_TIME_BASE_MS, and WRITE_TIME_PER_CELL_MS for each. */
export function writeTimeMs(cells: number): number {
  return Math.round(WRITE_TIME_BASE_MS + cells * WRITE_TIME_PER_CELL_MS);
}

/** The note of a write that could not be done, for any reason: it says what to do instead. */
export function writeRefusedText(bookType: ChildBookType, why: string): string {
  return (
    `Sheet Editor could not write this file: .${bookType} needs more memory than this save may use at this size (${why}). ` +
    "The file was not changed. Save as .xlsx or .csv instead."
  );
}

/** The error a write ends with when it would not fit, did not fit, failed, or its answer was refused. */
export class WriteRefused extends Error {
  constructor(
    bookType: ChildBookType,
    why: string,
    readonly reason:
      "estimate" | "heap" | "time" | "stopped" | "answer" | "start",
  ) {
    super(writeRefusedText(bookType, why));
    this.name = "WriteRefused";
  }
}

/** The error a write ends with when its document closed, another save of it started, or the extension stopped. */
export class WriteCancelled extends Error {
  constructor() {
    super("Save cancelled: the file was left unchanged.");
    this.name = "AbortError";
  }
}

/**
 * Why `message` is not the next part the writer may take, or undefined when it is. `state`
 * holds what came before, and is updated for a part taken. Each part is bounded: the counts of
 * sheets, rows and cells (no more than the job said), the length of each text, and the form
 * of each cell.
 */
export function writeMessageError(
  message: unknown,
  state: WriteState,
): string | undefined {
  const plain = (v: unknown): v is Record<string, unknown> =>
    typeof v === "object" &&
    v !== null &&
    Object.getPrototypeOf(v) === Object.prototype;
  const count = (v: unknown, most: number) =>
    typeof v === "number" && Number.isInteger(v) && v >= 0 && v <= most;
  if (!plain(message)) return "a part is not an object";
  const keys = Object.keys(message);
  if (keys.length !== 1) return "a part holds more than one thing";
  if (state.ended) return "a part came after the end";
  if ("job" in message) {
    const j = message.job;
    if (state.job) return "the job came twice";
    if (!plain(j) || !CHILD_WRITE_TYPES.has(j.bookType as string))
      return "the job is not one";
    if (
      !count(j.sheets, MAX_WORKBOOK_SHEETS) ||
      (j.sheets as number) < 1 ||
      !count(j.cells, MAX_WORKBOOK_CELLS)
    )
      return "the job's counts are out of bounds";
    if (
      typeof j.date1904 !== "boolean" ||
      !count(j.deadlineMs, 24 * 3600 * 1000)
    )
      return "the job is not one";
    if (
      !count(j.heapMb, 16_384) ||
      (j.heapMb as number) < 8 ||
      !count(j.memoryMb, 16_384) ||
      (j.memoryMb as number) < 64
    )
      return "the job's limits are out of bounds";
    state.job = {
      bookType: j.bookType as ChildBookType,
      sheets: j.sheets as number,
      cells: j.cells as number,
      date1904: j.date1904,
      heapMb: j.heapMb as number,
      memoryMb: j.memoryMb as number,
      deadlineMs: j.deadlineMs as number,
    };
    return undefined;
  }
  if (!state.job) return "a part came before the job";
  if ("sheet" in message) {
    const s = message.sheet;
    if (!plain(s) || typeof s.name !== "string" || s.name.length > 31)
      return "a sheet is not one";
    if (
      s.ref !== null &&
      (typeof s.ref !== "string" ||
        !/^[A-Z]{1,3}\d{1,7}(:[A-Z]{1,3}\d{1,7})?$/.test(s.ref))
    )
      return "a sheet's range is not one";
    if (!count(s.rows, 1_048_576)) return "a sheet has too many rows";
    if (state.sheets >= state.job.sheets)
      return "more sheets came than the job said";
    if (state.sheets > 0 && state.rows !== state.sheetRows)
      return "a sheet came before the rows of the one before";
    state.sheets++;
    state.sheetRows = s.rows as number;
    state.rows = 0;
    return undefined;
  }
  if ("rows" in message) {
    const r = message.rows;
    if (state.sheets === 0) return "rows came before their sheet";
    if (
      !plain(r) ||
      r.at !== state.rows ||
      !Array.isArray(r.data) ||
      r.data.length === 0
    )
      return "rows came out of order";
    const data = r.data as unknown[];
    if (state.rows + data.length > state.sheetRows)
      return "more rows came than the sheet said";
    let cells = 0;
    for (let i = 0; i < data.length; i++) {
      const row = data[i];
      if (row === undefined || row === null) continue;
      if (!Array.isArray(row) || row.length > 16_384) return "a row is not one";
      for (let c = 0; c < row.length; c++) {
        const cell = row[c];
        if (cell === undefined || cell === null) continue;
        if (!plain(cell)) return "a cell is not one";
        for (const k of Object.keys(cell))
          if (!CELL_KEYS.has(k))
            return "a cell holds a field the save does not set";
        if (typeof cell.t !== "string" || !CELL_TYPES.has(cell.t))
          return "a cell's type is not one";
        const v = cell.v;
        if (!(
          v === undefined ||
          typeof v === "number" ||
          typeof v === "boolean" ||
          (typeof v === "string" && v.length <= MAX_CELL_CHARS)
        ))
          return "a cell's value is not one";
        if (
          cell.f !== undefined &&
          (typeof cell.f !== "string" || cell.f.length > MAX_CELL_CHARS)
        )
          return "a cell's formula is not one";
        if (
          cell.z !== undefined &&
          typeof cell.z !== "string" &&
          typeof cell.z !== "number"
        )
          return "a cell's format is not one";
        if (cell.w !== undefined && typeof cell.w !== "string")
          return "a cell's text is not one";
        cells++;
      }
    }
    if (cells > WRITE_PART_CELLS || state.cells + cells > state.job.cells)
      return "more cells came than the job said";
    state.cells += cells;
    state.rows += data.length;
    return undefined;
  }
  if ("end" in message) {
    if (
      message.end !== true ||
      state.sheets !== state.job.sheets ||
      state.rows !== state.sheetRows
    )
      return "the end came before every row";
    state.ended = true;
    return undefined;
  }
  return "a part is not one the host sends";
}

/** The cells of a row that hold something. */
function filled(row: (WriteCell | undefined)[] | undefined): number {
  let k = 0;
  if (row) for (let c = 0; c < row.length; c++) if (row[c]) k++;
  return k;
}

/** The parts the host sends for `job`, in order, built one at a time: rows of at most WRITE_PART_CELLS cells (a row is never split; one holds at most 16,384). */
export function* writeMessages(
  job: WriteJob,
  limits: { heapMb: number; memoryMb: number; deadlineMs: number },
): Generator<WriteMessage> {
  let cells = 0;
  for (const { sheet } of job.sheets)
    for (const row of sheet["!data"] ?? []) cells += filled(row);
  yield {
    job: {
      bookType: job.bookType,
      sheets: job.sheets.length,
      cells,
      date1904: job.date1904,
      ...limits,
    },
  };
  for (const { name, sheet } of job.sheets) {
    const data = sheet["!data"] ?? [];
    yield { sheet: { name, ref: sheet["!ref"] ?? null, rows: data.length } };
    let at = 0;
    while (at < data.length) {
      const from = at;
      let n = 0;
      while (at < data.length) {
        const k = filled(data[at]);
        if (at > from && n + k > WRITE_PART_CELLS) break;
        n += k;
        at++;
      }
      yield { rows: { at: from, data: data.slice(from, at) } };
    }
  }
  yield { end: true };
}

export interface WriteOptions {
  /** Ends the write (the child, or its place in the queue) when it aborts. */
  signal?: AbortSignal;
  /** The heap limit of the child's thread that writes, in MB; WRITE_HEAP_MB unless a test sets another. */
  heapMb?: number;
  /** The most memory the whole child may use, in MB; WRITE_MEMORY_MB unless a test sets another. */
  memoryMb?: number;
  /** The child's time limit in milliseconds; writeTimeMs of the job's cells unless a test sets another. */
  timeoutMs?: number;
  /** The child's script; workbookWriter.js next to this bundle unless a test names another. */
  writerFile?: string;
  /** Skips the estimate (tests that need the child itself to fail). */
  noEstimate?: boolean;
}

/** The limits and the script of the writes whose options give none: tests use their own. */
type WriteDefaults = Pick<
  WriteOptions,
  "heapMb" | "memoryMb" | "timeoutMs" | "writerFile" | "noEstimate"
>;
let defaults: WriteDefaults = {};
export function setWriteDefaults(next: WriteDefaults): void {
  defaults = { ...next };
}

/** How a child is killed, and the folder its private working folder is made in: tests use their own. */
let hooks: { kill: (child: ChildProcess) => void; tmpdir: () => string } = {
  kill: (child) => child.kill("SIGKILL"),
  tmpdir: () => os.tmpdir(),
};
export function setWriteHooks(next: Partial<typeof hooks>): typeof hooks {
  const before = hooks;
  hooks = { ...hooks, ...next };
  return before;
}

/** How old an empty writer folder of an extension host that has ended must be before a write removes it. */
const STALE_DIR_MS = 3600 * 1000;
/** The folders swept already (see sweepStaleDirs). */
const swept = new Set<string>();

/**
 * Removes, once for each folder writes are made in, the writer folders that an extension host
 * left when it was ended in the middle of a write (its writer then ends itself, but no one
 * removes its folder). Each folder names the host that made it; one is removed only when that
 * host has ended, it is over an hour old, and it is empty. A folder of a live write, in this
 * window or another, is never one of them.
 */
function sweepStaleDirs(root: string): void {
  if (swept.has(root)) return;
  swept.add(root);
  let names: string[];
  try {
    names = fs.readdirSync(root);
  } catch {
    return;
  }
  for (const name of names) {
    const m = /^sheet-editor-writer-(\d+)-[A-Za-z0-9]{6}$/.exec(name);
    if (!m) continue;
    const pid = Number(m[1]);
    if (pid === process.pid || alive(pid)) continue;
    const dir = path.join(root, name);
    try {
      const st = fs.lstatSync(dir);
      if (!st.isDirectory() || Date.now() - st.mtimeMs < STALE_DIR_MS) continue;
      // Not recursive: a folder with anything in it stays.
      fs.rmdirSync(dir);
    } catch {
      /* another window removed it, or it is not empty */
    }
  }
}

/** Whether process `pid` runs (one this user may not signal runs too). */
function alive(pid: number): boolean {
  try {
    process.kill(pid, 0);
    return true;
  } catch (err) {
    return (err as NodeJS.ErrnoException).code === "EPERM";
  }
}

interface Running {
  child?: ChildProcess;
  dir?: string;
  stop: () => void;
}
/** The running write, for writeState and stopAllWrites. */
let running: Running | undefined;
/** The write that started last: the next waits for it to end, its child exited. */
let tail: Promise<unknown> = Promise.resolve();

/** Whether a write's child is running (until it has exited and its folder is removed), its process id and folder. */
export function writeState(): { running: boolean; pid?: number; dir?: string } {
  return {
    running: running !== undefined,
    pid: running?.child?.pid,
    dir: running?.dir,
  };
}

/** Ends the running write as cancelled and kills its child: the extension is stopping. */
export function stopAllWrites(): void {
  running?.stop();
}

/**
 * Writes `job` with SheetJS in a child process and gives the file's bytes, after the writes
 * before it. A job whose estimate (writeEstimateMb) passes the child's memory limit is refused
 * before a child starts. Every failure ends with WriteRefused, an abort with WriteCancelled.
 */
export function writeInChild(
  job: WriteJob,
  given: WriteOptions = {},
): Promise<Uint8Array> {
  const options = { ...defaults, ...given };
  if (options.signal?.aborted) return Promise.reject(new WriteCancelled());
  const memoryMb = options.memoryMb ?? WRITE_MEMORY_MB;
  const { range, filled: withValue } = jobCells(job);
  const cells = Math.max(range, withValue);
  const estimate = writeEstimateMb(job.bookType, withValue, range);
  if (!options.noEstimate && estimate > memoryMb) {
    return Promise.reject(
      new WriteRefused(
        job.bookType,
        `its ${countText(withValue)} cells with a value (of ${countText(range)} in its ranges) would need about ${countText(Math.round(estimate))} MB, more than the ${countText(memoryMb)} MB a save may use`,
        "estimate",
      ),
    );
  }
  let release: () => void = () => {};
  const ended = new Promise<void>((r) => (release = r));
  const limits = {
    heapMb: Math.min(options.heapMb ?? WRITE_HEAP_MB, memoryMb),
    memoryMb,
  };
  const run = tail.then(() => writeNow(job, options, limits, cells, release));
  tail = run.then(
    () => ended,
    () => ended,
  );
  return run;
}

/** Writes `job` in a child; `release` is called once the child has exited (or never started) and its folder is removed. */
function writeNow(
  job: WriteJob,
  options: WriteOptions,
  limits: { heapMb: number; memoryMb: number },
  cells: number,
  release: () => void,
): Promise<Uint8Array> {
  return new Promise<Uint8Array>((resolve, reject) => {
    let settled = false;
    let child: ChildProcess | undefined;
    let timer: ReturnType<typeof setTimeout> | undefined;
    let late: ReturnType<typeof setTimeout> | undefined;
    const entry: Running = { stop: () => finish(new WriteCancelled()) };
    const done = () => {
      if (late) clearTimeout(late);
      if (entry.dir !== undefined) {
        try {
          fs.rmSync(entry.dir, { recursive: true, force: true });
        } catch {
          /* an empty folder in the system's temporary folder */
        }
        entry.dir = undefined;
      }
      if (running === entry) running = undefined;
      release();
    };
    const exited = () =>
      !child || child.exitCode !== null || child.signalCode !== null;
    const killChild = () => {
      if (exited()) return;
      hooks.kill(child!);
      // A child the system cannot end at once does not hold up the writes after it.
      setTimeout(() => {
        if (!exited()) done();
      }, RELEASE_AFTER_KILL_MS);
    };
    const onAbort = () => finish(new WriteCancelled());
    function finish(result: Uint8Array | Error, answered = false): void {
      if (settled) return;
      settled = true;
      if (timer) clearTimeout(timer);
      options.signal?.removeEventListener("abort", onAbort);
      if (!child || child.pid === undefined) done();
      else if (exited()) done();
      else if (!answered) killChild();
      else {
        // It ends itself when the channel closes; one that does not is killed.
        late = setTimeout(killChild, EXIT_GRACE_MS);
        if (child.connected) child.disconnect();
      }
      if (result instanceof Error) reject(result);
      else resolve(result);
    }
    const refused = (why: string, reason: WriteRefused["reason"]) =>
      finish(new WriteRefused(job.bookType, why, reason));
    if (options.signal?.aborted) {
      finish(new WriteCancelled());
      return;
    }
    running = entry;
    options.signal?.addEventListener("abort", onAbort, { once: true });
    const file =
      options.writerFile ?? path.join(__dirname, "workbookWriter.js");
    if (!path.isAbsolute(file) || !fs.existsSync(file)) {
      refused(`its writer ${file} is missing`, "start");
      return;
    }
    const timeoutMs = options.timeoutMs ?? writeTimeMs(cells);
    try {
      sweepStaleDirs(hooks.tmpdir());
      entry.dir = fs.mkdtempSync(
        path.join(hooks.tmpdir(), `sheet-editor-writer-${process.pid}-`),
      );
      child = fork(file, [WRITER_ARG], {
        // The thread that writes has the same limit (resourceLimits): V8 holds a thread to the process's too.
        execArgv: [`--max-old-space-size=${limits.heapMb}`],
        serialization: "advanced",
        stdio: ["ignore", "ignore", "pipe", "ipc"],
        cwd: entry.dir,
        env: childEnv(),
        windowsHide: true,
      });
    } catch (err) {
      refused(
        `its writer could not start: ${err instanceof Error ? err.message : String(err)}`,
        "start",
      );
      return;
    }
    entry.child = child;
    const c = child;
    let stderr = "";
    c.stderr?.on(
      "data",
      (chunk: Buffer) =>
        (stderr = (stderr + chunk.toString("utf8")).slice(-8192)),
    );
    const take = partsTaker<Uint8Array | string>(
      WRITE_REPLY_MB * MB,
      (bytes) => bytes,
      (why) => why,
    );
    c.on("message", (message: unknown) => {
      if (settled) return;
      const error =
        typeof message === "object" && message !== null
          ? (message as { error?: unknown }).error
          : undefined;
      if (typeof error === "string") {
        refused(
          `its writer refused the workbook: ${error.slice(0, 200)}`,
          "answer",
        );
        return;
      }
      const got = take(message);
      if (got === undefined) return;
      if (typeof got === "string")
        refused(`its writer's answer could not be read: ${got}`, "answer");
      else if (!looksLike(job.bookType, got))
        refused("its writer's answer is not such a file", "answer");
      else finish(got, true);
    });
    c.on("error", (err) => {
      refused(`its writer could not start: ${err.message}`, "start");
      if (c.pid === undefined) done();
    });
    // Its error output is read to the end before the exit is judged: V8 writes why it stopped there.
    let stderrOpen = c.stderr !== null;
    c.stderr?.once("close", () => (stderrOpen = false));
    c.on("exit", (code, signal) => {
      const judge = () => {
        if (stderr.includes(`${WRITE_MEMORY_WORD} (memory)`))
          refused(
            `it needed more than ${countText(limits.memoryMb)} MB`,
            "heap",
          );
        else if (
          stderr.includes(WRITE_MEMORY_WORD) ||
          /heap out of memory|Reached heap limit|Allocation failed/i.test(
            stderr,
          )
        )
          refused(
            `it needed more than its ${countText(limits.heapMb)} MB heap`,
            "heap",
          );
        else
          refused(
            `its writer stopped (${signal ?? `exit code ${code}`}) before it answered`,
            "stopped",
          );
        done();
      };
      if (settled) {
        done();
        return;
      }
      if (!stderrOpen || !c.stderr) {
        judge();
        return;
      }
      const wait = setTimeout(judge, 1000);
      c.stderr.once("close", () => {
        clearTimeout(wait);
        judge();
      });
    });
    const seconds = Math.round(timeoutMs / 1000);
    timer = setTimeout(
      () =>
        refused(
          `it took longer than ${countText(seconds)} second${seconds === 1 ? "" : "s"}`,
          "time",
        ),
      timeoutMs,
    );
    // The parts, each sent once the one before is written: the host holds one at a time.
    const parts = writeMessages(job, {
      ...limits,
      deadlineMs: timeoutMs + 5000,
    });
    const sendNext = () => {
      if (settled) return;
      const next = parts.next();
      if (next.done) return;
      try {
        // A part that cannot be sent: the child has ended (its exit tells why) or will be ended by the time limit.
        c.send(next.value, (err) => {
          if (!err) sendNext();
        });
      } catch (err) {
        refused(
          `its writer could not be sent the workbook: ${err instanceof Error ? err.message : String(err)}`,
          "start",
        );
      }
    };
    sendNext();
  });
}

/** Whether `bytes` start as a file of `bookType` does: an .ods and an .xlsb are zips, an .xls a compound file. */
function looksLike(bookType: ChildBookType, bytes: Uint8Array): boolean {
  if (bookType === "xls")
    return (
      bytes.length > 8 &&
      bytes[0] === 0xd0 &&
      bytes[1] === 0xcf &&
      bytes[2] === 0x11 &&
      bytes[3] === 0xe0
    );
  return (
    bytes.length > 4 &&
    bytes[0] === 0x50 &&
    bytes[1] === 0x4b &&
    bytes[2] === 3 &&
    bytes[3] === 4
  );
}
