// Integration with the official MATLAB extension: push the open .mat file into
// a live MATLAB Command Window with load(...).
import * as vscode from "vscode";
import { shownName, shownText, statusText } from "./shown";

const MATLAB_EXTENSION = "MathWorks.language-matlab";

let activeMat: vscode.Uri | undefined;

/** Remember which .mat file is in the active grid editor (for the command palette). */
export function setActiveMat(uri: vscode.Uri | undefined): void {
  activeMat = uri;
}

function baseName(uri: vscode.Uri): string {
  return uri.path.split("/").pop() || uri.path;
}

function findMatlabTerminal(): vscode.Terminal | undefined {
  return vscode.window.terminals.find((t) => /matlab/i.test(t.name));
}

async function waitForMatlabTerminal(timeoutMs = 6000): Promise<vscode.Terminal | undefined> {
  const start = Date.now();
  let term = findMatlabTerminal();
  while (!term && Date.now() - start < timeoutMs) {
    await new Promise((r) => setTimeout(r, 250));
    term = findMatlabTerminal();
  }
  return term;
}

export async function loadInMatlab(target?: vscode.Uri): Promise<void> {
  const uri = target || activeMat;
  if (!uri) {
    vscode.window.showWarningMessage("Open a .mat file in the Sheet Editor first.");
    return;
  }
  const ext = vscode.extensions.getExtension(MATLAB_EXTENSION);
  if (!ext) {
    const choice = await vscode.window.showInformationMessage(
      "The official MATLAB extension is not installed. Install it to load .mat files into a live MATLAB workspace.",
      "Install MATLAB extension",
    );
    if (choice) await vscode.commands.executeCommand("workbench.extensions.installExtension", MATLAB_EXTENSION);
    return;
  }
  if (!ext.isActive) {
    try {
      await ext.activate();
    } catch {
      /* the command below reports problems itself */
    }
  }
  // A line break in the path would let the file name run extra commands.
  if (/[\r\n\u2028\u2029\u0000]/.test(uri.fsPath)) {
    vscode.window.showErrorMessage("Sheet Editor cannot load this file into MATLAB: its path contains a line break.");
    return;
  }
  const command = `load('${uri.fsPath.replace(/'/g, "''")}')`;
  try {
    await vscode.commands.executeCommand("matlab.openCommandWindow");
  } catch {
    /* older MATLAB extension; look for an existing terminal */
  }
  const term = await waitForMatlabTerminal();
  if (term) {
    term.show(true);
    term.sendText(command);
    vscode.window.setStatusBarMessage(statusText(`Sent load(…) for ${shownName(baseName(uri))} to MATLAB`), 4000);
  } else {
    await vscode.env.clipboard.writeText(command);
    vscode.window.showWarningMessage(
      // The command holds the file's path: shown cleaned (see shown.ts); the clipboard has it as it is.
      `Couldn't find the MATLAB terminal. Copied \`${shownText(command, 500)}\` to your clipboard; paste it into the MATLAB Command Window.`,
    );
  }
}
