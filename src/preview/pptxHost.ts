// The part of the PowerPoint preview that activation needs: cache folder names, the
// startup sweep and the shutdown delete. The controller and the exporter (pptx.ts,
// powerpoint.ts, slideMedia.ts) are a separate file, dist/pptx.js, loaded the first
// time a deck is opened, or at startup only when a killed host left exports behind.
import * as vscode from "vscode";
import * as fs from "fs";
import * as os from "os";
import * as path from "path";
import { isProcessAlive, sessionDir, sweepSessions } from "./sessionCache";
import type * as PptxModule from "./pptx";
import { IdleRelease, unloadFile } from "../idleRelease";

const CACHE_DIR = "pptx-cache";
/** Cache folders written before caches were per session. */
const LEGACY_ENTRY = /^[0-9a-f]{40}$/;
/** Where the Windows-side work folder is; written by the first export (see pptx.ts). */
export const WORK_HINT = "work.json";

export interface RememberedWorkDir {
  local: string;
  win: string;
}

export function pptxCacheParent(context: vscode.ExtensionContext): string {
  return path.join(context.globalStorageUri.fsPath, CACHE_DIR);
}

/** This extension host's slide cache folder. Deleted on shutdown; swept at the next start if the host died. */
export function pptxSessionDir(context: vscode.ExtensionContext): string {
  return sessionDir(pptxCacheParent(context), process.pid);
}

/** Webview resource roots for the cached slide images. Added to localResourceRoots by the provider. */
export function pptxResourceRoots(context: vscode.ExtensionContext): vscode.Uri[] {
  return [vscode.Uri.file(pptxSessionDir(context))];
}

export async function rememberedWorkDir(context: vscode.ExtensionContext): Promise<RememberedWorkDir | undefined> {
  try {
    const w = JSON.parse(await fs.promises.readFile(path.join(pptxCacheParent(context), WORK_HINT), "utf8"));
    if (typeof w?.local === "string" && typeof w?.win === "string" && path.basename(w.local) === "sve-pptx") return w;
  } catch {
    /* no export has run from this storage folder yet */
  }
  return undefined;
}

type Loader = () => typeof PptxModule;
let loaded: typeof PptxModule | undefined;
/** Open deck previews and startup sweeps that use the controller. */
let pptxHolds = 0;

/**
 * The controller and exporter are given back when idle (see idleRelease.ts): only while no deck
 * preview is open, no sweep runs, and no slide cache exists. A cache exists once PowerPoint has
 * exported a deck in this session (Windows and WSL); its slide images are reused when a deck is
 * opened again, so the module then stays loaded until VS Code closes.
 */
export const pptxRelease = new IdleRelease({
  loaded: () => loaded !== undefined,
  busy: () => pptxHolds > 0 || (loaded !== undefined && loaded.slideCachesAlive() > 0),
  release: () => {
    loaded = undefined;
    unloadFile(path.join(__dirname, "pptx.js"));
  },
});

/** The controller and exporter, loaded on first use. */
export function pptxModule(): typeof PptxModule {
  pptxRelease.touch();
  return (loaded ??= require(path.join(__dirname, "pptx.js")));
}

/**
 * Tests: forget the controller and its holds, as if none had been loaded (a test that put a stand-in in its place).
 * Call it only with no deck open: an open deck's later unhold would take the count of holds below zero.
 */
export function resetPptxForTesting(): void {
  loaded = undefined;
  pptxHolds = 0;
}

/** Whether the controller is loaded now. */
export function pptxLoaded(): boolean {
  return loaded !== undefined;
}

/** Keeps the controller loaded until the returned function is called (a deck preview, while open). */
export function holdPptx(): () => void {
  pptxHolds++;
  let held = true;
  return () => {
    if (!held) return;
    held = false;
    pptxHolds--;
    pptxRelease.touch();
  };
}

/** True when the Windows work folder holds an export's out folder, which only the full sweep can judge. */
async function exportLeftoversPossible(context: vscode.ExtensionContext): Promise<boolean> {
  const local =
    process.platform === "win32" ? path.join(os.tmpdir(), "sve-pptx") : (await rememberedWorkDir(context))?.local;
  if (!local) return false;
  try {
    return (await fs.promises.readdir(local)).some((name) => name.startsWith("out-"));
  } catch {
    return false;
  }
}

/**
 * Startup: remove the session folders of extension hosts that are gone. The exporter is
 * loaded only when the Windows work folder has out folders, so a normal start never loads it.
 */
export async function sweepPptxAtStartup(context: vscode.ExtensionContext, load: Loader = pptxModule): Promise<void> {
  const unhold = holdPptx();
  try {
    await sweepAll(context, load);
  } finally {
    unhold();
  }
}

async function sweepAll(context: vscode.ExtensionContext, load: Loader): Promise<void> {
  await Promise.all([
    sweepSessions(pptxCacheParent(context), isProcessAlive, { legacy: LEGACY_ENTRY }).catch(() => undefined),
    exportLeftoversPossible(context)
      .then((found) => (found ? load().sweepWindowsLeftovers(context) : undefined))
      .catch(() => undefined),
  ]);
}

/** Deactivate: stop exports cooperatively (if a deck was ever opened), then delete this session's slides. */
export async function shutdownPptxSession(context: vscode.ExtensionContext): Promise<void> {
  if (loaded) return loaded.shutdownPptx(context);
  await fs.promises.rm(pptxSessionDir(context), { recursive: true, force: true }).catch(() => undefined);
}
