import * as vscode from "vscode";
import { M365AuthManager } from "./auth/M365AuthManager";
import * as M365CdpClient from "./auth/M365CdpClient";
import { M365Transport } from "./engine/M365Transport";
import { M365CopilotClient } from "./engine/M365CopilotClient";
import { M365ModelManager } from "./engine/M365ModelManager";
import {
  M365LanguageModelProvider,
  DEFAULT_OPENAI_BRIDGE_PORT,
} from "./providers/M365LanguageModelProvider";

let outputChannel: vscode.OutputChannel | undefined;

export async function activate(context: vscode.ExtensionContext) {
  outputChannel = vscode.window.createOutputChannel(
    "Microsoft 365 Copilot Bridge",
  );
  context.subscriptions.push(outputChannel);
  outputChannel.appendLine(
    "[Extension] Activating Microsoft 365 Copilot Bridge (Native GitHub Copilot Chat Provider)...",
  );

  const config = vscode.workspace.getConfiguration("m365CopilotBridge");
  const bridgePort = config.get<number>(
    "bridgePort",
    DEFAULT_OPENAI_BRIDGE_PORT,
  );

  const authManager = new M365AuthManager(context.secrets);
  authManager.registerProviders(context);

  const copilotClient = new M365CopilotClient(authManager, (msg) =>
    outputChannel?.appendLine(msg),
  );
  const modelManager = new M365ModelManager(
    context,
    copilotClient,
    authManager,
  );
  const lmProvider = new M365LanguageModelProvider(
    copilotClient,
    authManager,
    modelManager,
    context,
    (msg) => outputChannel?.appendLine(msg),
  );

  lmProvider.registerNativeProvider(context);
  lmProvider.startOpenAiBridge(bridgePort);

  context.subscriptions.push(authManager, modelManager, lmProvider);
  outputChannel.appendLine(
    `[Extension] Microsoft 365 Copilot models registered natively in GitHub Copilot Chat (Bridge port: ${bridgePort}).`,
  );

  const manageProvider = async () => {
    const creds = await authManager.getActiveCredentials();
    const statusText = creds
      ? `Connected as ${authManager.getUserDisplayLabel()}`
      : "Not signed in";

    const items: Array<vscode.QuickPickItem & { action: string }> = [
      {
        action: "login",
        label: "$(account) Sign In with Microsoft 365 Account (Isolated Sign-On)",
        description: creds ? "Session Active" : "Recommended",
        detail:
          "Opens an isolated login window (prompt=login) so you can sign in with the separate M365 username & password used in your M365 Copilot app",
      },
      {
        action: "setEmail",
        label: "$(mail) Configure / Switch Microsoft 365 Username (Email / UPN)",
        description: authManager.getUserEmail() || "Not set",
      },
      {
        action: "selectModel",
        label: "$(sparkle) Select Default Microsoft 365 Copilot Model",
        description: modelManager.getCurrentModel().name,
      },
      {
        action: "refreshModels",
        label: "$(sync) Sync Live Models from Microsoft 365 Copilot",
        description: `${modelManager.getModels().length} models available`,
      },
      {
        action: "manualToken",
        label: "$(key) Paste Callback URL, Refresh Token, or WebSocket Credential",
        detail:
          "Fallback for manual PKCE callback URL, Entra refresh_token, or Chathub WebSocket credential",
      },
    ];

    if (creds) {
      items.push({
        action: "logout",
        label: "$(sign-out) Sign Out & Clear Stored M365 Session",
        description: statusText,
      });
    }

    const picked = await vscode.window.showQuickPick(items, {
      title: `Microsoft 365 Copilot Bridge — ${statusText}`,
      placeHolder:
        "Manage your separate Microsoft 365 Copilot account and models",
    });

    if (!picked) return;
    switch (picked.action) {
      case "login":
        await vscode.commands.executeCommand("m365CopilotBridge.login");
        break;
      case "setEmail":
        await vscode.commands.executeCommand("m365CopilotBridge.setUserEmail");
        break;
      case "selectModel":
        await modelManager.selectModel();
        break;
      case "refreshModels":
        await vscode.commands.executeCommand("m365CopilotBridge.refreshModels");
        break;
      case "manualToken":
        await vscode.commands.executeCommand(
          "m365CopilotBridge.enterCallbackOrToken",
        );
        break;
      case "logout":
        await authManager.logout();
        break;
    }
  };

  context.subscriptions.push(
    vscode.commands.registerCommand("m365CopilotBridge.manage", manageProvider),

    vscode.commands.registerCommand("m365CopilotBridge.login", async () => {
      outputChannel?.appendLine(
        `[Auth] Starting isolated Microsoft 365 Copilot sign-in (${authManager.getUserDisplayLabel()})...`,
      );
      const success = await authManager.login();
      if (success) {
        const models = await modelManager.refreshModels();
        vscode.window.showInformationMessage(
          `Connected to Microsoft 365 Copilot as ${authManager.getUserDisplayLabel()} (${models.length} models ready in GitHub Copilot Chat)!`,
        );
      }
    }),

    vscode.commands.registerCommand(
      "m365CopilotBridge.setUserEmail",
      async () => {
        const updated = await authManager.ensureUserEmail(true);
        if (updated) {
          vscode.window.showInformationMessage(
            `Microsoft 365 Copilot username set to ${updated}.`,
          );
        }
      },
    ),

    vscode.commands.registerCommand(
      "m365CopilotBridge.enterCallbackOrToken",
      async () => {
        const success = await authManager.manualCredentialEntry();
        if (success) {
          const models = await modelManager.refreshModels();
          vscode.window.showInformationMessage(
            `Connected! Synced ${models.length} models from Microsoft 365 Copilot.`,
          );
        }
      },
    ),

    vscode.commands.registerCommand(
      "m365CopilotBridge.selectModel",
      async () => {
        await modelManager.selectModel();
      },
    ),

    vscode.commands.registerCommand(
      "m365CopilotBridge.refreshModels",
      async () => {
        await vscode.window.withProgress(
          {
            location: vscode.ProgressLocation.Notification,
            title: "Syncing live models from Microsoft 365 Copilot...",
          },
          async () => {
            const models = await modelManager.refreshModels();
            vscode.window.showInformationMessage(
              `Synced ${models.length} models from Microsoft 365 Copilot!`,
            );
          },
        );
      },
    ),

    vscode.commands.registerCommand("m365CopilotBridge.logout", async () => {
      await authManager.logout();
    }),
  );

  context.subscriptions.push(
    vscode.workspace.onDidChangeConfiguration((e) => {
      if (
        e.affectsConfiguration(
          "m365CopilotBridge.network.allowCorporateProxyCerts",
        )
      ) {
        M365Transport.resetAgents();
      }
    }),
  );

  outputChannel.appendLine(
    "[Extension] Microsoft 365 Copilot Bridge ready! Select any 'M365 Copilot: ...' model in GitHub Copilot Chat.",
  );
}

export {
  M365AuthManager,
  M365CdpClient,
  M365Transport,
  M365CopilotClient,
  M365ModelManager,
  M365LanguageModelProvider,
};

export function deactivate() {
  M365Transport.resetAgents();
  outputChannel?.appendLine(
    "[Extension] Microsoft 365 Copilot Bridge deactivated.",
  );
}
