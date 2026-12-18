// Gives back code loaded on first use (SheetJS, the Word editor, the PowerPoint controller) once
// nothing has used it for a while: its file is dropped from Node's module cache and every
// reference to it is cleared, so the collector can take it. The next file that needs it loads it
// again. The same scheme as the Math Formula Viewer's renderer release.
import * as path from "path";

/**
 * How long a module may go unused before it is released: between this and twice this after the
 * last use, and never while something still needs it (see IdleRelease's `busy`).
 */
export const IDLE_RELEASE_MS = 5 * 60 * 1000;

interface Timers {
  setTimeout(f: () => void, ms: number): unknown;
  clearTimeout(t: unknown): void;
}

const realTimers: Timers = {
  setTimeout: (f, ms) => {
    const t = setTimeout(f, ms);
    // A pending release must never keep the host process alive.
    t.unref?.();
    return t;
  },
  clearTimeout: (t) => clearTimeout(t as ReturnType<typeof setTimeout>),
};
let timers: Timers = realTimers;

/** Tests: run the release checks on these timers (undefined: the real ones). */
export function idleTimersForTesting(next: Timers | undefined): void {
  timers = next ?? realTimers;
}

export class IdleRelease {
  private timer: unknown;
  private usedSinceArmed = false;
  private stopped = false;
  /** How many times the module was released (for tests and the soak). */
  releases = 0;

  constructor(
    private readonly opts: {
      /** True while anything still needs the module: then the check waits another delay. */
      busy: () => boolean;
      /** Clears every reference to the module and unloads its files. */
      release: () => void;
      /** False while the module is not loaded: a check then ends with no release counted. */
      loaded?: () => boolean;
      delayMs?: number;
    },
  ) {}

  /**
   * Note a use, and make sure a release check is pending. Called on every use, so it only sets a
   * flag; the timer is armed once and re-armed by its own check while uses keep coming.
   */
  touch(): void {
    if (this.stopped) return;
    if (this.timer !== undefined) {
      this.usedSinceArmed = true;
      return;
    }
    this.arm();
  }

  /** True while a release check is pending. */
  get pending(): boolean {
    return this.timer !== undefined;
  }

  /** The extension is stopping: clear the timer; no new one is armed. */
  stop(): void {
    this.stopped = true;
    if (this.timer !== undefined) timers.clearTimeout(this.timer);
    this.timer = undefined;
  }

  /** Tests: arm again after stop(). */
  resume(): void {
    this.stopped = false;
  }

  private arm(): void {
    this.usedSinceArmed = false;
    this.timer = timers.setTimeout(() => this.check(), this.opts.delayMs ?? IDLE_RELEASE_MS);
  }

  private check(): void {
    this.timer = undefined;
    if (this.stopped || this.opts.loaded?.() === false) return;
    if (this.usedSinceArmed || this.opts.busy()) {
      this.arm();
      return;
    }
    this.opts.release();
    this.releases++;
  }
}

/**
 * Remove a file loaded with require from Node's module cache and from the children of every module
 * that loaded it, the places that keep it alive besides the caller's own reference. Files it
 * loaded itself from its own folder go too when `withChildren` (formula.js for workbook.js); shared
 * modules (vscode, Node's own) are left alone.
 */
export function unloadFile(file: string, withChildren = false): void {
  const loaded = require.cache[file];
  if (!loaded) return;
  delete require.cache[file];
  for (const m of Object.values(require.cache)) {
    // Entries put in the cache by hand (a stand-in module) may have no children list.
    const children = m?.children;
    const i = Array.isArray(children) ? children.indexOf(loaded) : -1;
    if (i >= 0) children!.splice(i, 1);
  }
  const own = typeof module !== "undefined" ? module.children.indexOf(loaded) : -1;
  if (own >= 0) module.children.splice(own, 1);
  if (withChildren) for (const child of [...loaded.children]) if (path.dirname(child.id) === path.dirname(file)) unloadFile(child.id, true);
}
