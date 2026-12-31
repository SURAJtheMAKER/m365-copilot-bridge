import * as vscode from "vscode";
import * as path from "path";

/**
 * Resolves the most relevant workspace root path for a given file/URI, falling back
 * to the active text editor's workspace folder or the first open workspace folder.
 */
export function resolveActiveWorkspaceRoot(
  targetPathOrUri?: string | vscode.Uri,
): string | undefined {
  const folders = vscode.workspace?.workspaceFolders;
  if (!Array.isArray(folders) || folders.length === 0) {
    return undefined;
  }

  if (targetPathOrUri) {
    try {
      const uri =
        typeof targetPathOrUri === "string"
          ? path.isAbsolute(targetPathOrUri)
            ? vscode.Uri.file(targetPathOrUri)
            : undefined
          : targetPathOrUri;
      if (uri && typeof vscode.workspace?.getWorkspaceFolder === "function") {
        const matched = vscode.workspace.getWorkspaceFolder(uri);
        if (matched?.uri?.fsPath) {
          return matched.uri.fsPath;
        }
      }
    } catch {
      // ignore URI conversion errors
    }

    if (
      typeof targetPathOrUri === "string" &&
      !path.isAbsolute(targetPathOrUri)
    ) {
      const cleaned = targetPathOrUri.replace(/^[\\/]+/, "");
      const firstSeg = cleaned.split(/[\\/]/)[0];
      if (firstSeg && folders.length > 1) {
        const byName = folders.find(
          (f) =>
            f.name.toLowerCase() === firstSeg.toLowerCase() ||
            path.basename(f.uri.fsPath).toLowerCase() ===
              firstSeg.toLowerCase(),
        );
        if (byName) {
          return byName.uri.fsPath;
        }
      }
    }
  }

  const activeDocUri = vscode.window?.activeTextEditor?.document?.uri;
  if (
    activeDocUri &&
    typeof vscode.workspace?.getWorkspaceFolder === "function"
  ) {
    const activeWs = vscode.workspace.getWorkspaceFolder(activeDocUri);
    if (activeWs?.uri?.fsPath) {
      return activeWs.uri.fsPath;
    }
  }

  return folders[0]?.uri?.fsPath;
}

