import * as vscode from "vscode";
import { SheetEditorProvider } from "./sheet/provider";
import { PreviewProvider } from "./preview/provider";
import { loadInMatlab } from "./matlab";

let preview: PreviewProvider | undefined;

export function activate(context: vscode.ExtensionContext): void {
  preview = new PreviewProvider(context);
  context.subscriptions.push(
    vscode.window.registerCustomEditorProvider(SheetEditorProvider.viewType, new SheetEditorProvider(context), {
      webviewOptions: { retainContextWhenHidden: false },
      supportsMultipleEditorsPerDocument: false,
    }),
    vscode.window.registerCustomEditorProvider(PreviewProvider.viewType, preview, {
      webviewOptions: { retainContextWhenHidden: false },
      supportsMultipleEditorsPerDocument: true,
    }),
    vscode.commands.registerCommand("sheetEditor.loadInMatlab", (uri?: vscode.Uri) => loadInMatlab(uri)),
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
  const p = preview;
  preview = undefined;
  return p?.shutdown();
}
