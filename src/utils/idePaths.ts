import * as vscode from "vscode";
import * as fs from "fs";
import * as os from "os";
import * as path from "path";

/**
 * Returns the isolated local state directory (`~/.m365-copilot-bridge`) used strictly
 * for the isolated Chromium login profile (`browser-profile`).
 * Overrideable via `M365_COPILOT_BRIDGE_HOME_DIR` for hermetic unit tests.
 */
export function getExtensionHomeDir(): string {
  const override = process.env.M365_COPILOT_BRIDGE_HOME_DIR;
  if (override && override.trim()) {
    return path.resolve(override.trim());
  }
  return path.join(os.homedir(), ".m365-copilot-bridge");
}

/**
 * Discovers active VS Code / Code - Insiders / Cursor / Antigravity `User` configuration
 * directories across Windows, macOS, and Linux for `chatLanguageModels.json` synchronization.
 * Overrideable via `M365_COPILOT_TEST_USER_DIR` for hermetic unit tests.
 */
export function getIdeUserDirectories(
  context?: vscode.ExtensionContext,
): string[] {
  const testOverride = process.env.M365_COPILOT_TEST_USER_DIR;
  if (testOverride && testOverride.trim()) {
    return [path.resolve(testOverride.trim())];
  }

  const dirs = new Set<string>();

  const globalStoragePath = (context as any)?.globalStorageUri?.fsPath;
  if (typeof globalStoragePath === "string" && globalStoragePath) {
    const candidateUserDir = path.dirname(path.dirname(globalStoragePath));
    if (path.basename(candidateUserDir).toLowerCase() === "user") {
      dirs.add(candidateUserDir);
    }
  }

  const ideNames = ["Code", "Code - Insiders", "Antigravity", "Cursor"];
  if (process.platform === "win32") {
    const appData =
      process.env.APPDATA || path.join(os.homedir(), "AppData", "Roaming");
    for (const ide of ideNames) {
      dirs.add(path.join(appData, ide, "User"));
    }
  } else if (process.platform === "darwin") {
    const appSupport = path.join(
      os.homedir(),
      "Library",
      "Application Support",
    );
    for (const ide of ideNames) {
      dirs.add(path.join(appSupport, ide, "User"));
    }
  } else {
    const xdgConfig =
      process.env.XDG_CONFIG_HOME || path.join(os.homedir(), ".config");
    for (const ide of ideNames) {
      dirs.add(path.join(xdgConfig, ide, "User"));
    }
  }

  return Array.from(dirs).filter((d) => {
    try {
      return fs.existsSync(d);
    } catch {
      return false;
    }
  });
}

export { resolveActiveWorkspaceRoot } from "../shared/workspaceRoot";
