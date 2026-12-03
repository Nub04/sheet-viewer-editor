import * as vscode from "vscode";
import { SheetEditorProvider } from "./sheet/provider";
import { PreviewProvider } from "./preview/provider";
import { loadInMatlab } from "./matlab";

export function activate(context: vscode.ExtensionContext): void {
  context.subscriptions.push(
    vscode.window.registerCustomEditorProvider(SheetEditorProvider.viewType, new SheetEditorProvider(context), {
      webviewOptions: { retainContextWhenHidden: false },
      supportsMultipleEditorsPerDocument: false,
    }),
    vscode.window.registerCustomEditorProvider(PreviewProvider.viewType, new PreviewProvider(context), {
      webviewOptions: { retainContextWhenHidden: false },
      supportsMultipleEditorsPerDocument: true,
    }),
    vscode.commands.registerCommand("sheetEditor.loadInMatlab", (uri?: vscode.Uri) => loadInMatlab(uri)),
    vscode.commands.registerCommand("sheetEditor.openWith", (uri?: vscode.Uri) => {
      const target = uri || vscode.window.activeTextEditor?.document.uri;
      if (target) vscode.commands.executeCommand("vscode.openWith", target, SheetEditorProvider.viewType);
    }),
  );
  PreviewProvider.clearCache(context);
}

export function deactivate(): void {}
