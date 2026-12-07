import * as vscode from "vscode";
import { createHash } from "crypto";

/**
 * Fingerprint of a file's bytes. Compared instead of modification time and size, which miss a
 * same-size rewrite on file systems with coarse clocks (FAT, SMB, remote providers).
 */
export function hashOf(bytes: Uint8Array): string {
  return createHash("sha1").update(bytes).digest("hex");
}

/** Same file, the way the platform compares paths: only Linux paths are case-sensitive. */
export function sameFile(a: vscode.Uri, b: vscode.Uri, platform: string = process.platform): boolean {
  if (a.scheme !== b.scheme) return false;
  return platform === "linux" ? a.fsPath === b.fsPath : a.fsPath.toLowerCase() === b.fsPath.toLowerCase();
}

/**
 * Calls `onChange` once a burst of writes to `uri` has settled. The folder is watched without
 * recursion, so the file's name needs no glob escaping. A program that saves by writing a new file
 * and renaming it over the old one (Excel does) shows up as a create, so creates count too.
 */
export function watchFile(uri: vscode.Uri, onChange: () => void, settleMs = 300): vscode.Disposable {
  const folder = vscode.Uri.joinPath(uri, "..");
  const watcher = vscode.workspace.createFileSystemWatcher(new vscode.RelativePattern(folder, "*"));
  let timer: ReturnType<typeof setTimeout> | undefined;
  const changed = (e: vscode.Uri) => {
    if (!sameFile(e, uri)) return;
    if (timer) clearTimeout(timer);
    timer = setTimeout(() => {
      timer = undefined;
      onChange();
    }, settleMs);
  };
  const subs = [watcher.onDidChange(changed), watcher.onDidCreate(changed)];
  return {
    dispose() {
      if (timer) clearTimeout(timer);
      for (const s of subs) s.dispose();
      watcher.dispose();
    },
  };
}
