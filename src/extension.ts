import * as vscode from "vscode";
import { DATA_WRANGLER, SheetEditorProvider, stopSheetIdleRelease, stopWorkbookReads } from "./sheet/provider";
import { PreviewProvider, stopPreviewIdleRelease } from "./preview/provider";
import { loadInMatlab } from "./matlab";

let preview: PreviewProvider | undefined;

/** Clears the timers that give back idle code (see idleRelease.ts). */
function stopIdleReleases(): void {
  stopSheetIdleRelease();
  stopPreviewIdleRelease();
}

export function activate(context: vscode.ExtensionContext): void {
  preview = new PreviewProvider(context);
  const sheets = new SheetEditorProvider(context);
  // The "Open in Data Wrangler" button shows only while Data Wrangler is installed.
  const noteDataWrangler = () =>
    vscode.commands.executeCommand("setContext", "sheetEditor.dataWranglerInstalled", !!vscode.extensions.getExtension(DATA_WRANGLER));
  void noteDataWrangler();
  context.subscriptions.push(
    { dispose: stopIdleReleases },
    vscode.extensions.onDidChange(() => void noteDataWrangler()),
    vscode.window.registerCustomEditorProvider(SheetEditorProvider.viewType, sheets, {
      webviewOptions: { retainContextWhenHidden: false },
      supportsMultipleEditorsPerDocument: false,
    }),
    vscode.window.registerCustomEditorProvider(PreviewProvider.viewType, preview, {
      webviewOptions: { retainContextWhenHidden: false },
      supportsMultipleEditorsPerDocument: true,
    }),
    vscode.commands.registerCommand("sheetEditor.loadInMatlab", (uri?: vscode.Uri) => loadInMatlab(uri)),
    vscode.commands.registerCommand("sheetEditor.openInDataWrangler", (uri?: vscode.Uri) => sheets.openInDataWrangler(uri)),
    vscode.commands.registerCommand("sheetEditor.openWith", (uri?: vscode.Uri) => {
      const target = uri || vscode.window.activeTextEditor?.document.uri;
      if (target) vscode.commands.executeCommand("vscode.openWith", target, SheetEditorProvider.viewType);
    }),
  );
  // Leftovers of extension hosts that were killed. In the background: activation never waits for it.
  void PreviewProvider.sweep(context);
}

/** Deletes this session's slide and archive caches. VS Code waits for the returned promise. */
export function deactivate(): Promise<void> | undefined {
  stopIdleReleases();
  stopWorkbookReads();
  const p = preview;
  preview = undefined;
  return p?.shutdown();
}
