// Session-scoped cache folders. Several VS Code windows can share one globalStorage
// folder, so every extension host writes under its own `s-<pid>` subfolder. A host
// deletes only its own folder when it shuts down, and at startup it removes the
// folders of hosts that are no longer running (VS Code was killed, so deactivate
// never ran). Deliberately free of any `vscode` import so the tests can load it.
import * as fs from "fs";
import * as path from "path";

const SESSION_NAME = /^s-(\d+)$/;

/** This host's cache folder under `root`. */
export function sessionDir(root: string, pid: number): string {
  return path.join(root, `s-${pid}`);
}

/** True when a process with this id exists. EPERM means it exists but belongs to someone else. */
export function isProcessAlive(pid: number): boolean {
  if (!Number.isSafeInteger(pid) || pid <= 0) return false;
  try {
    process.kill(pid, 0);
    return true;
  } catch (err) {
    return (err as NodeJS.ErrnoException)?.code === "EPERM";
  }
}

export interface SweepOptions {
  /** Names written by older versions that had no session folders. Removed only once they are old. */
  legacy?: RegExp;
  /** Minimum age of a legacy entry before it is removed. Default one day. */
  legacyAgeMs?: number;
  now?: number;
}

const DAY_MS = 24 * 60 * 60 * 1000;

/**
 * Delete the `s-<pid>` folders under `root` whose process is gone, and return their paths.
 * Folders of live hosts (this one included) and anything not named like a session are kept.
 */
export async function sweepSessions(
  root: string,
  isAlive: (pid: number) => boolean,
  opts: SweepOptions = {},
): Promise<string[]> {
  let names: string[];
  try {
    names = await fs.promises.readdir(root);
  } catch {
    return [];
  }
  const now = opts.now ?? Date.now();
  const removed: string[] = [];
  for (const name of names) {
    const full = path.join(root, name);
    const m = SESSION_NAME.exec(name);
    let doomed = false;
    if (m) {
      doomed = !isAlive(Number(m[1]));
    } else if (opts.legacy?.test(name)) {
      const st = await fs.promises.stat(full).catch(() => undefined);
      doomed = !!st && now - st.mtimeMs > (opts.legacyAgeMs ?? DAY_MS);
    }
    if (!doomed) continue;
    try {
      await fs.promises.rm(full, { recursive: true, force: true });
      removed.push(full);
    } catch {
      /* in use or already gone: the next start tries again */
    }
  }
  return removed;
}
