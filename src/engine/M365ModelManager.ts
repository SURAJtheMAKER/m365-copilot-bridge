import * as vscode from "vscode";
import {
  M365CopilotClient,
  DiscoveredM365Model,
} from "./M365CopilotClient";
import { M365AuthManager } from "../auth/M365AuthManager";

const SAVED_MODEL_KEY = "m365CopilotBridge.currentModelIdV4";
const DISCOVERED_MODELS_KEY = "m365CopilotBridge.liveModelsV4";

export class M365ModelManager implements vscode.Disposable {
  private currentModelId: string = "";
  private models: DiscoveredM365Model[] = [];
  private statusBarItem: vscode.StatusBarItem;
  private readonly onDidChangeModelsEmitter = new vscode.EventEmitter<
    DiscoveredM365Model[]
  >();
  public readonly onDidChangeModels = this.onDidChangeModelsEmitter.event;

  constructor(
    private readonly context: vscode.ExtensionContext,
    private readonly copilotClient: M365CopilotClient,
    private readonly authManager: M365AuthManager,
  ) {
    // Purge legacy V1/V2/V3 caches so updated 640k/400k context budgets take effect immediately on reload
    this.context.globalState.update("m365CopilotBridge.liveModelsV1", undefined);
    this.context.globalState.update("m365CopilotBridge.liveModelsV2", undefined);
    this.context.globalState.update("m365CopilotBridge.liveModelsV3", undefined);

    const cached =
      this.context.globalState.get<DiscoveredM365Model[]>(DISCOVERED_MODELS_KEY);
    if (cached && Array.isArray(cached) && cached.length > 0) {
      this.models = cached;
    } else {
      this.models = this.copilotClient.getSignedOutPlaceholderModels();
    }

    const savedId = this.context.globalState.get<string>(SAVED_MODEL_KEY);
    if (savedId && this.models.some((m) => m.id === savedId)) {
      this.currentModelId = savedId;
    } else if (this.models.length > 0) {
      this.currentModelId = this.models[0].id;
    }

    this.statusBarItem = vscode.window.createStatusBarItem(
      vscode.StatusBarAlignment.Right,
      99,
    );
    this.statusBarItem.command = "m365CopilotBridge.selectModel";
    this.statusBarItem.tooltip =
      "Microsoft 365 Copilot Bridge — Click to switch M365 Copilot model or manage account";
    this.updateStatusBar();
    this.statusBarItem.show();
    context.subscriptions.push(this.statusBarItem);

    const authSub = this.authManager.onDidChangeAuth((isAuth) => {
      if (isAuth) {
        this.refreshModels().catch(() => {});
      } else {
        this.models = this.copilotClient.getSignedOutPlaceholderModels();
        this.currentModelId = this.models[0]?.id || "m365-copilot";
        this.context.globalState.update(DISCOVERED_MODELS_KEY, undefined);
        this.updateStatusBar();
        this.onDidChangeModelsEmitter.fire(this.models);
      }
    });
    if (authSub) {
      context.subscriptions.push(authSub);
    }

    this.authManager.isAuthenticated().then((isAuth) => {
      if (isAuth) {
        this.refreshModels().catch(() => {});
      }
    });
  }

  public async refreshModels(): Promise<DiscoveredM365Model[]> {
    try {
      const discovered = await this.copilotClient.discoverModels();
      if (discovered.length > 0) {
        this.models = discovered;
        await this.context.globalState.update(DISCOVERED_MODELS_KEY, discovered);

        if (!this.models.some((m) => m.id === this.currentModelId)) {
          this.currentModelId = this.models[0].id;
          await this.context.globalState.update(
            SAVED_MODEL_KEY,
            this.currentModelId,
          );
        }

        this.updateStatusBar();
        this.onDidChangeModelsEmitter.fire(this.models);
      }
    } catch (err: any) {
      console.warn("[M365ModelManager] Model discovery warning:", err.message);
    }
    return this.models;
  }

  public getModels(): DiscoveredM365Model[] {
    return [...this.models];
  }

  public getCurrentModel(): DiscoveredM365Model {
    return (
      this.models.find((m) => m.id === this.currentModelId) ||
      this.models[0] || {
        id: "m365-copilot",
        name: "Auto (M365 Copilot)",
        provider: "openai",
        tone: "magic",
        scenarioMode: "included",
        contextWindow: 128000,
        maxOutputTokens: 16384,
        supportsTools: true,
        supportsVision: true,
      }
    );
  }

  public getCurrentModelId(): string {
    return this.currentModelId || this.models[0]?.id || "m365-copilot";
  }

  public async setModel(modelId: string): Promise<void> {
    this.currentModelId = modelId;
    await this.context.globalState.update(SAVED_MODEL_KEY, modelId);
    this.updateStatusBar();
  }

  public async selectModel(): Promise<DiscoveredM365Model | undefined> {
    const isAuth = await this.authManager.isAuthenticated();
    if (!isAuth) {
      const choice = await vscode.window.showInformationMessage(
        "Sign in with your Microsoft 365 Copilot account first to verify live tenant models.",
        "Sign In with M365 Account",
        "Manual Token / URL",
      );
      if (choice === "Sign In with M365 Account") {
        await vscode.commands.executeCommand("m365CopilotBridge.login");
      } else if (choice === "Manual Token / URL") {
        await vscode.commands.executeCommand(
          "m365CopilotBridge.enterCallbackOrToken",
        );
      }
      return undefined;
    }

    const items: Array<vscode.QuickPickItem & { model?: DiscoveredM365Model }> =
      [
        {
          label: "$(sync) Sync Live Models from Microsoft 365 Copilot",
          description: "Queries RefreshNavPane (zero quota cost)",
        },
        ...this.models.map((model) => {
          const isCurrent = model.id === this.currentModelId;
          const badge = model.verifiedFromPicker
            ? "Verified in App Picker"
            : model.scenarioMode === "paid"
              ? "Premium Scenario"
              : "Included Scenario";
          return {
            label: `${isCurrent ? "$(check) " : ""}${model.name}`,
            description: `[${badge}] • ${model.id}`,
            detail: model.description || `Tone: ${model.tone}`,
            model,
          };
        }),
      ];

    const selected = await vscode.window.showQuickPick(items, {
      title: "Microsoft 365 Copilot Bridge — Select Model",
      placeHolder: "Choose a Microsoft 365 Copilot model",
    });

    if (!selected) return undefined;

    if (!selected.model) {
      await vscode.window.withProgress(
        {
          location: vscode.ProgressLocation.Notification,
          title: "Syncing live models from Microsoft 365 Copilot...",
        },
        async () => {
          const fresh = await this.refreshModels();
          vscode.window.showInformationMessage(
            `Synced ${fresh.length} models from Microsoft 365 Copilot!`,
          );
        },
      );
      return this.selectModel();
    }

    await this.setModel(selected.model.id);
    vscode.window.showInformationMessage(
      `Microsoft 365 Copilot default model: ${selected.model.name}`,
    );
    return selected.model;
  }

  private updateStatusBar(): void {
    const current = this.getCurrentModel();
    this.statusBarItem.text = `$(sparkle) M365: ${current.name}`;
  }

  public dispose(): void {
    this.statusBarItem.dispose();
    this.onDidChangeModelsEmitter.dispose();
  }
}
