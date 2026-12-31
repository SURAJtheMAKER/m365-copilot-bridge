import * as vscode from "vscode";
import * as http from "http";
import * as fs from "fs";
import * as path from "path";
import * as crypto from "crypto";
import { getExtensionHomeDir } from "../utils/idePaths";
import {
  bridgeTokenMatches,
  loadOrCreateBridgeSecret,
} from "../shared/bridgeSecret";
import {
  M365CopilotClient,
  ChatMessage,
  DiscoveredM365Model,
  ImageAttachment,
  M365AccountTier,
  M365TransportMode,
  ParsedToolCall,
  ToolDefinition,
} from "../engine/M365CopilotClient";
import { M365AuthManager } from "../auth/M365AuthManager";
import { M365ModelManager } from "../engine/M365ModelManager";
import {
  getIdeUserDirectories,
  resolveActiveWorkspaceRoot,
} from "../utils/idePaths";
import {
  normalizeToolArguments,
  resolveRequestedToolName,
} from "../shared/ToolArgumentNormalizer";

export const LANGUAGE_MODEL_VENDOR = "m365-copilot";
export const DEFAULT_OPENAI_BRIDGE_PORT = 11437;
const MAX_BRIDGE_REQUEST_BYTES = 16 * 1024 * 1024;
const SESSION_IDLE_MS = 25 * 60 * 1000;
const MAX_TURNS_PER_CONVERSATION = 550;

interface M365SessionState {
  conversationId: string;
  sessionId: string;
  modelId: string;
  messageCount: number;
  historyFingerprint: string;
  turnCount: number;
  workspaceRoot?: string;
  lastUsed: number;
}

function loopbackRequest(
  port: number,
  reqPath: string,
  method: "GET" | "POST" = "GET",
  timeoutMs: number = 1500,
  extraHeaders: Record<string, string> = {},
): Promise<boolean> {
  return new Promise<boolean>((resolve) => {
    const req = http.request(
      {
        hostname: "127.0.0.1",
        port,
        path: reqPath,
        method,
        headers: { Connection: "close", ...extraHeaders },
        timeout: timeoutMs,
      },
      (res) => {
        res.resume();
        resolve((res.statusCode || 0) >= 200 && (res.statusCode || 0) < 300);
      },
    );
    req.on("timeout", () => {
      req.destroy();
      resolve(false);
    });
    req.on("error", () => resolve(false));
    req.end();
  });
}

/**
 * Exposes Microsoft 365 Copilot models natively inside GitHub Copilot Chat:
 * 1. Native `vscode.LanguageModelChatProvider` (`vendor: "m365-copilot"`)
 * 2. Local `127.0.0.1:11437` OpenAI `/v1` Bridge + `chatLanguageModels.json` (`customendpoint/Microsoft 365 Copilot/*`),
 *    coexisting cleanly with Harvard AI Sandbox (`127.0.0.1:11436`).
 */
export class M365LanguageModelProvider
  implements vscode.LanguageModelChatProvider, vscode.Disposable
{
  private readonly onDidChangeEmitter = new vscode.EventEmitter<void>();
  public readonly onDidChangeLanguageModelChatInformation =
    this.onDidChangeEmitter.event;

  private openAiServer?: http.Server;
  private bridgeWatchdogTimer?: NodeJS.Timeout;
  private bridgeSecret?: string;
  private activeBridgePort: number = DEFAULT_OPENAI_BRIDGE_PORT;
  private readonly sessionMap = new Map<string, M365SessionState>();
  private lastKnownWorkspaceRoot?: string;
  private readonly disposables: vscode.Disposable[] = [];

  constructor(
    private readonly copilotClient: M365CopilotClient,
    private readonly authManager: M365AuthManager,
    private readonly modelManager: M365ModelManager,
    private readonly context?: vscode.ExtensionContext,
    private readonly log?: (msg: string) => void,
  ) {
    const mSub = this.modelManager.onDidChangeModels(() => {
      this.onDidChangeEmitter.fire();
      this.syncChatLanguageModelsConfig(this.activeBridgePort);
    });
    const aSub = this.authManager.onDidChangeAuth((isAuth) => {
      if (!isAuth) {
        this.sessionMap.clear();
      }
      this.onDidChangeEmitter.fire();
      this.syncChatLanguageModelsConfig(this.activeBridgePort);
    });
    if (mSub) this.disposables.push(mSub);
    if (aSub) this.disposables.push(aSub);
  }

  public registerNativeProvider(context: vscode.ExtensionContext): void {
    const lmAny = vscode.lm as any;
    if (lmAny && typeof lmAny.registerLanguageModelChatProvider === "function") {
      try {
        const disposable = lmAny.registerLanguageModelChatProvider(
          LANGUAGE_MODEL_VENDOR,
          this,
        );
        context.subscriptions.push(disposable);

        // Immediately resolve models so VS Code's AgentHostByokLmHandler wires m365-copilot/*
        // well within the Copilot SDK Agent Host's 10-second resume window.
        this.onDidChangeEmitter.fire();
        if (typeof vscode.lm?.selectChatModels === "function") {
          vscode.lm.selectChatModels({ vendor: LANGUAGE_MODEL_VENDOR }).then(
            () => {},
            () => {},
          );
        }
      } catch (err: any) {
        console.warn(
          "[M365LanguageModelProvider] Could not register native LM provider:",
          err.message,
        );
      }
    }
  }

  public static getCopilotModelFamily(model: DiscoveredM365Model): string {
    const id = model.id.toLowerCase();
    if (id.includes("claude-opus")) return "claude-opus-4.5";
    if (id.includes("claude")) return "claude-sonnet-4.5";
    return model.id;
  }

  public static computeTokenLimits(model: DiscoveredM365Model): {
    contextWindow: number;
    maxInputTokens: number;
    maxOutputTokens: number;
  } {
    const contextWindow = model.contextWindow || 128000;
    const rawOutput = model.maxOutputTokens || 16384;
    const maxOutputTokens = Math.min(rawOutput, Math.floor(contextWindow / 4));
    const maxInputTokens = Math.max(32768, contextWindow - maxOutputTokens);
    return { contextWindow, maxInputTokens, maxOutputTokens };
  }

  public resolveRequestedModel(rawModelId?: string): DiscoveredM365Model {
    const models = this.modelManager.getModels();
    if (!rawModelId || models.length === 0) {
      return this.modelManager.getCurrentModel();
    }

    const cleaned = String(rawModelId)
      .trim()
      .replace(/^agent-host-[^:]+:/i, "")
      .replace(/^customendpoint\/Microsoft 365 Copilot\//i, "")
      .replace(/^m365-copilot\//i, "")
      .replace(/^M365 Copilot:\s*/i, "")
      .trim();

    const stripM365 = (s: string) => s.replace(/^m365-/i, "");
    const norm = (s: string) =>
      stripM365(s)
        .toLowerCase()
        .replace(/\.(\d+)/g, "-$1")
        .replace(/[^a-z0-9-]/g, "");
    const targetNorm = norm(cleaned);

    const matched =
      models.find((m) => m.id === cleaned || m.id === rawModelId) ||
      models.find(
        (m) =>
          m.id.toLowerCase() === cleaned.toLowerCase() ||
          m.name.toLowerCase() === cleaned.toLowerCase() ||
          m.tone.toLowerCase() === cleaned.toLowerCase(),
      ) ||
      models.find(
        (m) =>
          norm(m.id) === targetNorm ||
          norm(m.id).includes(targetNorm) ||
          targetNorm.includes(norm(m.id)),
      );

    if (matched) {
      return matched;
    }

    return this.modelManager.getCurrentModel();
  }

  private getRuntimeSettings(): {
    transportMode: M365TransportMode;
    accountTier: M365AccountTier;
    temporaryChat: boolean;
    workIqGrounded: boolean;
  } {
    const cfg = vscode.workspace?.getConfiguration?.("m365CopilotBridge");
    const rawTransport = String(
      cfg?.get<string>("transport", "auto") || "auto",
    )
      .trim()
      .toLowerCase();
    const transportMode: M365TransportMode =
      rawTransport === "chathub" || rawTransport === "streamhub"
        ? rawTransport
        : "auto";

    const rawTier = String(
      cfg?.get<string>("accountTier", "enterprise") || "enterprise",
    )
      .trim()
      .toLowerCase();
    const accountTier: M365AccountTier =
      rawTier === "edu" || rawTier === "individual" ? rawTier : "enterprise";

    const temporaryChat = Boolean(cfg?.get<boolean>("temporaryChat", true));
    const workIqGrounded = Boolean(cfg?.get<boolean>("workIqGrounded", false));

    return { transportMode, accountTier, temporaryChat, workIqGrounded };
  }

  private static hashMessagesPrefix(messages: ChatMessage[]): string {
    const h = crypto.createHash("sha256");
    for (const m of messages) {
      h.update(m.role);
      h.update("\0");
      h.update(m.content || "");
      h.update("\0");
      if (m.toolCallId) h.update(m.toolCallId);
      if (Array.isArray(m.toolCalls)) {
        for (const tc of m.toolCalls) {
          h.update(tc.name);
          h.update(JSON.stringify(tc.arguments || {}));
        }
      }
      h.update("\n");
    }
    return h.digest("hex");
  }

  private computeSessionKey(
    messages: ChatMessage[],
    modelId: string,
  ): string {
    const rawFirstUser = messages.find((m) => m.role === "user")?.content || "";
    const stripped = rawFirstUser
      .replace(/<system_reminder>[\s\S]*?<\/system_reminder>/gi, "")
      .replace(/<environment_context>[\s\S]*?<\/environment_context>/gi, "")
      .replace(/<current_datetime>[\s\S]*?<\/current_datetime>/gi, "")
      .trim();
    const seed = `${modelId}::${stripped || rawFirstUser}`;
    return crypto.createHash("sha256").update(seed).digest("hex").slice(0, 24);
  }

  private prepareContinuation(
    key: string,
    messages: ChatMessage[],
    modelId: string,
  ): {
    existing?: M365SessionState;
    deltaMessages?: ChatMessage[];
  } {
    const existing = this.sessionMap.get(key);
    if (!existing) return {};

    if (
      existing.modelId !== modelId ||
      Date.now() - existing.lastUsed > SESSION_IDLE_MS ||
      existing.turnCount >= MAX_TURNS_PER_CONVERSATION ||
      messages.length <= existing.messageCount
    ) {
      this.sessionMap.delete(key);
      return {};
    }

    const prefixHash = M365LanguageModelProvider.hashMessagesPrefix(
      messages.slice(0, existing.messageCount),
    );
    if (prefixHash !== existing.historyFingerprint) {
      this.sessionMap.delete(key);
      return {};
    }

    return {
      existing,
      deltaMessages: messages.slice(existing.messageCount),
    };
  }

  private commitSessionAfterTurn(params: {
    key: string;
    conversationId: string;
    sessionId: string;
    modelId: string;
    messagesSent: ChatMessage[];
    assistantReply: string;
    toolCalls: ParsedToolCall[];
    priorTurnCount: number;
    workspaceRoot?: string;
  }): void {
    const fullHistoryAfterTurn: ChatMessage[] = [
      ...params.messagesSent,
      {
        role: "assistant",
        content: M365CopilotClient.stripToolCallsAndArtifacts(
          params.assistantReply,
        ),
        ...(params.toolCalls.length > 0 ? { toolCalls: params.toolCalls } : {}),
      },
    ];

    if (this.sessionMap.size > 100) {
      const oldest = this.sessionMap.keys().next().value;
      if (oldest) this.sessionMap.delete(oldest);
    }

    this.sessionMap.set(params.key, {
      conversationId: params.conversationId,
      sessionId: params.sessionId,
      modelId: params.modelId,
      messageCount: fullHistoryAfterTurn.length,
      historyFingerprint:
        M365LanguageModelProvider.hashMessagesPrefix(fullHistoryAfterTurn),
      turnCount: params.priorTurnCount + 1,
      workspaceRoot: params.workspaceRoot,
      lastUsed: Date.now(),
    });
  }

  private static extractWorkspaceRootFromMessages(
    messages: ChatMessage[],
  ): string | undefined {
    for (const m of messages) {
      if (!m.content) continue;
      const match =
        /(?:Current working directory|Workspace root|workspaceFolder):\s*([^\r\n]+)/i.exec(
          m.content,
        );
      if (match?.[1]) {
        const candidate = match[1].trim().replace(/^["'`]|["'`]$/g, "");
        if (candidate && path.isAbsolute(candidate)) {
          return candidate;
        }
      }
    }
    return undefined;
  }

  private convertToolsList(
    rawTools: readonly any[] | undefined,
    maxTools: number = 64,
  ): ToolDefinition[] | undefined {
    if (!Array.isArray(rawTools) || rawTools.length === 0) {
      return undefined;
    }
    const coreToolNames = new Set([
      "view",
      "edit",
      "create",
      "grep",
      "glob",
      "powershell",
      "bash",
      "read_file",
      "copilot_readfile",
      "replace_string_in_file",
      "copilot_replacestring",
      "multi_replace_string_in_file",
      "insert_edit_into_file",
      "create_file",
      "copilot_createfile",
      "list_dir",
      "copilot_listdirectory",
      "grep_search",
      "copilot_findtextinfiles",
      "file_search",
      "copilot_findfiles",
      "run_in_terminal",
      "copilot_runinterminal",
      "get_errors",
      "problems",
      "ask_user",
      "sql",
      "semantic_search",
    ]);
    const mapped = rawTools.map((t: any) => ({
      name: String(t.function?.name || t.name || ""),
      description: String(t.function?.description || t.description || ""),
      inputSchema: t.function?.parameters || t.inputSchema || {},
    }));
    const prioritized = [
      ...mapped.filter((t) => coreToolNames.has(t.name.toLowerCase())),
      ...mapped.filter((t) => !coreToolNames.has(t.name.toLowerCase())),
    ];
    return prioritized.slice(0, maxTools);
  }

  private convertVsCodeMessages(
    messages: readonly vscode.LanguageModelChatRequestMessage[],
  ): ChatMessage[] {
    const out: ChatMessage[] = [];
    const callNamesById = new Map<string, string>();

    for (const msg of messages) {
      const roleNum = (msg as any).role;
      let role: ChatMessage["role"] = "user";
      if (roleNum === vscode.LanguageModelChatMessageRole.Assistant || roleNum === 2) {
        role = "assistant";
      } else if (roleNum === 3 || String(roleNum).toLowerCase() === "system") {
        role = "system";
      }

      const contentParts: any[] = Array.isArray((msg as any).content)
        ? (msg as any).content
        : typeof (msg as any).content === "string"
          ? [{ value: (msg as any).content }]
          : [];

      const textChunks: string[] = [];
      const toolCalls: ParsedToolCall[] = [];
      const toolResults: Array<{ callId: string; text: string }> = [];
      const images: ImageAttachment[] = [];

      for (const part of contentParts) {
        if (!part) continue;
        if (typeof part === "string") {
          textChunks.push(part);
          continue;
        }
        if (typeof part.value === "string") {
          textChunks.push(part.value);
          continue;
        }
        if (part.callId && part.name && part.input !== undefined) {
          const cid = String(part.callId);
          const nm = String(part.name);
          callNamesById.set(cid, nm);
          toolCalls.push({
            id: cid,
            name: nm,
            arguments:
              part.input && typeof part.input === "object" ? part.input : {},
          });
          continue;
        }
        if (part.callId && part.content !== undefined) {
          const cid = String(part.callId);
          let resStr = "";
          if (typeof part.content === "string") {
            resStr = part.content;
          } else if (Array.isArray(part.content)) {
            resStr = part.content
              .map((c: any) =>
                typeof c === "string"
                  ? c
                  : typeof c?.value === "string"
                    ? c.value
                    : JSON.stringify(c),
              )
              .join("\n");
          } else {
            resStr = JSON.stringify(part.content);
          }
          toolResults.push({ callId: cid, text: resStr });
          continue;
        }
        if (
          typeof part.mimeType === "string" &&
          part.mimeType.startsWith("image/") &&
          part.data instanceof Uint8Array
        ) {
          images.push({
            mimeType: part.mimeType,
            dataBase64: Buffer.from(part.data).toString("base64"),
          });
        }
      }

      if (toolResults.length > 0) {
        if (textChunks.join("").trim()) {
          out.push({
            role,
            content: textChunks.join("\n"),
            ...(images.length > 0 ? { images } : {}),
          });
        }
        for (const tr of toolResults) {
          out.push({
            role: "tool",
            toolCallId: tr.callId,
            name: callNamesById.get(tr.callId) || "tool",
            content: tr.text,
          });
        }
      } else {
        out.push({
          role,
          content: textChunks.join("\n"),
          ...(toolCalls.length > 0 ? { toolCalls } : {}),
          ...(images.length > 0 ? { images } : {}),
        });
      }
    }

    return out;
  }

  private isBackgroundUtilityRequest(
    messages: ChatMessage[],
    tools?: ToolDefinition[],
  ): boolean {
    if (tools && tools.length > 0) return false;
    if (messages.length > 3) return false;
    const combined = messages
      .map((m) => m.content || "")
      .join(" ")
      .toLowerCase();
    return (
      combined.includes("summarize this conversation") ||
      combined.includes("generate a short title") ||
      combined.includes("generate a concise title") ||
      combined.includes("title for this chat") ||
      combined.includes("write a commit message")
    );
  }

  // =========================================================================
  // 1. Local OpenAI `/v1` Bridge (`127.0.0.1:11437`) + `chatLanguageModels.json`
  // =========================================================================

  private getBridgeSecret(): string {
    if (!this.bridgeSecret) {
      this.bridgeSecret = loadOrCreateBridgeSecret(getExtensionHomeDir());
    }
    return this.bridgeSecret;
  }

  public isAuthorizedBridgeRequest(
    req: Pick<http.IncomingMessage, "url" | "headers">,
  ): boolean {
    try {
      return bridgeTokenMatches(req, this.getBridgeSecret());
    } catch {
      return false;
    }
  }

  private bridgeAuthHeaders(): Record<string, string> {
    try {
      return { Authorization: `Bearer ${this.getBridgeSecret()}` };
    } catch {
      return {};
    }
  }

  public isAllowedLocalBridgeRequest(req: http.IncomingMessage): boolean {
    const host = String(req.headers.host || "").trim().toLowerCase();
    if (!/^(?:127\.0\.0\.1|localhost|\[::1\])(?::\d+)?$/.test(host)) {
      return false;
    }
    const origin = String(req.headers.origin || "").trim();
    if (
      origin &&
      !origin.startsWith("vscode-webview://") &&
      !origin.startsWith("vscode-file://")
    ) {
      return false;
    }
    const secFetchSite = String(req.headers["sec-fetch-site"] || "")
      .trim()
      .toLowerCase();
    if (secFetchSite === "cross-site") {
      return false;
    }
    return true;
  }

  public startOpenAiBridge(port: number = DEFAULT_OPENAI_BRIDGE_PORT): void {
    this.activeBridgePort = port;
    this.syncChatLanguageModelsConfig(port);

    if (process.env.M365_COPILOT_DISABLE_BRIDGE_SERVER === "1") {
      return;
    }
    if (this.openAiServer && this.openAiServer.listening) {
      return;
    }

    const createServerInstance = () =>
      http.createServer(async (req, res) => {
        if (!this.isAllowedLocalBridgeRequest(req)) {
          res.writeHead(403, { "Content-Type": "application/json" });
          res.end(
            JSON.stringify({
              error: {
                message:
                  "Cross-origin browser or non-loopback requests are forbidden on the local M365 Copilot bridge.",
                type: "forbidden",
              },
            }),
          );
          return;
        }

        if (req.method === "OPTIONS") {
          res.writeHead(204);
          res.end();
          return;
        }

        const url = req.url || "";

        if (req.method === "GET" && (url === "/" || url === "/health")) {
          res.writeHead(200, { "Content-Type": "application/json" });
          res.end(
            JSON.stringify({
              status: "ok",
              version: "1.0.0",
              service: "Microsoft 365 Copilot Bridge",
            }),
          );
          return;
        }

        if (!this.isAuthorizedBridgeRequest(req)) {
          res.writeHead(401, { "Content-Type": "application/json" });
          res.end(
            JSON.stringify({
              error: {
                message:
                  "Missing or invalid local bridge token. Reload VS Code to resync chatLanguageModels.json.",
                type: "unauthorized",
              },
            }),
          );
          return;
        }

        if (req.method === "POST" && url === "/__m365_shutdown") {
          res.writeHead(200, {
            "Content-Type": "application/json",
            Connection: "close",
          });
          res.end(
            JSON.stringify({ status: "shutting_down", pid: process.pid }),
          );
          if (this.openAiServer) {
            try {
              (this.openAiServer as any).closeAllConnections?.();
              this.openAiServer.close();
            } catch {
              // ignore
            }
            this.openAiServer = undefined;
          }
          return;
        }

        if (req.method === "GET" && /\/models(?:\?|$)/.test(url)) {
          const models = this.modelManager.getModels();
          res.writeHead(200, { "Content-Type": "application/json" });
          res.end(
            JSON.stringify({
              object: "list",
              data: models.map((m) => ({
                id: m.id,
                object: "model",
                created: 1730000000,
                owned_by: `m365-copilot-${m.provider}`,
              })),
            }),
          );
          return;
        }

        if (req.method === "POST" && /\/chat\/completions(?:\?|$)/.test(url)) {
          const chunks: Buffer[] = [];
          let totalBytes = 0;
          let tooLarge = false;

          req.on("data", (c: Buffer) => {
            totalBytes += c.length;
            if (totalBytes > MAX_BRIDGE_REQUEST_BYTES) {
              tooLarge = true;
              res.writeHead(413, { "Content-Type": "application/json" });
              res.end(
                JSON.stringify({
                  error: { message: "Request payload exceeds 16MB limit." },
                }),
              );
              req.destroy();
              return;
            }
            chunks.push(c);
          });

          req.on("end", async () => {
            if (tooLarge) return;
            try {
              const payload = JSON.parse(
                Buffer.concat(chunks).toString("utf8") || "{}",
              );
              await this.handleOpenAiChatCompletion(payload, req, res);
            } catch (err: any) {
              if (!res.writableEnded) {
                res.writeHead(500, { "Content-Type": "application/json" });
                res.end(
                  JSON.stringify({
                    error: {
                      message: err.message || "Internal error",
                      type: "server_error",
                    },
                  }),
                );
              }
            }
          });
          return;
        }

        res.writeHead(404, { "Content-Type": "application/json" });
        res.end(JSON.stringify({ error: "Not found" }));
      });

    this.openAiServer = createServerInstance();

    let triedTakeover = false;
    const tryListenWithRetry = (attempt: number) => {
      const srv = createServerInstance();
      this.openAiServer = srv;
      srv.on("error", (err: any) => {
        if (err?.code === "EADDRINUSE" && attempt < 6) {
          setTimeout(() => tryListenWithRetry(attempt + 1), 200);
        }
      });
      srv.listen(port, "127.0.0.1", () => {
        console.log(
          `[M365LanguageModelProvider] OpenAI Bridge listening on http://127.0.0.1:${port}/v1`,
        );
      });
    };

    this.openAiServer.on("error", (err: any) => {
      if (err?.code === "EADDRINUSE" && !triedTakeover) {
        triedTakeover = true;
        loopbackRequest(
          port,
          "/__m365_shutdown",
          "POST",
          1500,
          this.bridgeAuthHeaders(),
        ).then(() => {
          setTimeout(() => tryListenWithRetry(1), 150);
        });
        return;
      }
      console.warn(
        "[M365LanguageModelProvider] OpenAI Bridge port warning:",
        err.message,
      );
    });

    this.openAiServer.listen(port, "127.0.0.1", () => {
      console.log(
        `[M365LanguageModelProvider] OpenAI Bridge listening on http://127.0.0.1:${port}/v1`,
      );
    });

    if (!this.bridgeWatchdogTimer) {
      this.bridgeWatchdogTimer = setInterval(async () => {
        if (this.openAiServer && this.openAiServer.listening) {
          return;
        }
        const alive = await loopbackRequest(port, "/health", "GET", 1500);
        if (!alive) {
          tryListenWithRetry(6);
        }
      }, 6000);
      this.bridgeWatchdogTimer.unref?.();
    }
  }

  /**
   * Synchronizes Microsoft 365 Copilot models into VS Code's `User/chatLanguageModels.json`
   * while preserving Harvard AI Sandbox (`:11436`) and any other custom providers untouched.
   */
  public syncChatLanguageModelsConfig(
    port: number = DEFAULT_OPENAI_BRIDGE_PORT,
  ): void {
    try {
      const models = this.modelManager.getModels();
      if (!models || models.length === 0) {
        return;
      }

      const userDirs = getIdeUserDirectories(this.context);
      const endpointUrl = `http://127.0.0.1:${port}/v1/${this.getBridgeSecret()}/chat/completions`;

      const m365Entry: Record<string, any> = {
        name: "Microsoft 365 Copilot",
        vendor: "customendpoint",
        apiType: "chat-completions",
        models: models.map((m) => {
          const limits = M365LanguageModelProvider.computeTokenLimits(m);
          return {
            id: m.id,
            name: `M365 Copilot: ${m.name}`,
            url: endpointUrl,
            apiType: "chat-completions",
            toolCalling: Boolean(m.supportsTools),
            agentMode: true,
            vision: Boolean(m.supportsVision),
            thinking: true,
            streaming: true,
            contextWindow: limits.contextWindow,
            maxInputTokens: limits.maxInputTokens,
            maxOutputTokens: limits.maxOutputTokens,
            editTools: ["find-replace", "multi-find-replace"],
          };
        }),
      };

      for (const userDir of userDirs) {
        if (!fs.existsSync(userDir)) continue;
        const targetPath = path.join(userDir, "chatLanguageModels.json");

        let existing: any[] = [];
        if (fs.existsSync(targetPath)) {
          try {
            const parsed = JSON.parse(fs.readFileSync(targetPath, "utf8"));
            if (Array.isArray(parsed)) {
              existing = parsed;
            }
          } catch {
            existing = [];
          }
        }

        const priorM365 = existing.find(
          (entry) =>
            entry?.name === "Microsoft 365 Copilot" ||
            (entry?.vendor === "customendpoint" &&
              Array.isArray(entry?.models) &&
              entry.models.some((m: any) =>
                String(m?.url || "").includes(`:${port}`),
              )),
        );

        const preserved = existing.filter((entry) => entry !== priorM365);
        const entryToWrite: Record<string, any> = { ...m365Entry };
        if (
          typeof priorM365?.apiKey === "string" &&
          priorM365.apiKey.startsWith("${input:")
        ) {
          entryToWrite.apiKey = priorM365.apiKey;
        }
        if (priorM365?.settings && typeof priorM365.settings === "object") {
          entryToWrite.settings = priorM365.settings;
        }

        preserved.push(entryToWrite);
        const serialized = JSON.stringify(preserved, null, 2) + "\n";
        const tmpPath = `${targetPath}.${process.pid}.${Date.now()}.tmp`;
        try {
          fs.writeFileSync(tmpPath, serialized, "utf8");
          fs.renameSync(tmpPath, targetPath);
        } catch {
          try {
            fs.unlinkSync(tmpPath);
          } catch {
            // ignore
          }
          fs.writeFileSync(targetPath, serialized, "utf8");
        }
      }
    } catch (err: any) {
      console.warn(
        "[M365LanguageModelProvider] Failed to sync chatLanguageModels.json:",
        err.message,
      );
    }
  }

  public async handleOpenAiChatCompletion(
    body: any,
    req: http.IncomingMessage,
    res: http.ServerResponse,
  ): Promise<void> {
    let creds = await this.authManager.getActiveCredentials();
    if (!creds) {
      const loggedIn = await this.authManager.login();
      if (loggedIn) {
        creds = await this.authManager.getActiveCredentials();
      }
    }
    if (!creds) {
      res.writeHead(401, { "Content-Type": "application/json" });
      res.end(
        JSON.stringify({
          error: {
            message:
              "Not authenticated with Microsoft 365 Copilot. Run 'Microsoft 365 Copilot Bridge: Sign In with Microsoft 365 Account' in VS Code.",
            type: "authentication_error",
          },
        }),
      );
      return;
    }

    const model = this.resolveRequestedModel(
      body.model || this.modelManager.getCurrentModelId(),
    );
    this.log?.(
      `[Bridge] Chat request -> ${model.name} (id=${model.id}, tone=${model.tone}, scenario=${model.scenarioMode}, stream=${Boolean(body.stream)})`,
    );

    const rawMessages: any[] = Array.isArray(body.messages)
      ? body.messages
      : [];
    const toolCallNamesById = new Map<string, string>();
    for (const m of rawMessages) {
      if (Array.isArray(m?.tool_calls)) {
        for (const tc of m.tool_calls) {
          if (tc?.id && tc?.function?.name) {
            toolCallNamesById.set(String(tc.id), String(tc.function.name));
          }
        }
      }
    }

    const messages: ChatMessage[] = rawMessages.map((m: any) => {
      let contentStr = "";
      const extractedImages: ImageAttachment[] = [];

      if (typeof m.content === "string") {
        contentStr = m.content;
      } else if (Array.isArray(m.content)) {
        const textParts: string[] = [];
        for (const c of m.content) {
          if (typeof c === "string") {
            textParts.push(c);
          } else if (c?.type === "text" && typeof c.text === "string") {
            textParts.push(c.text);
          } else if (
            c?.type === "image_url" &&
            typeof c.image_url?.url === "string"
          ) {
            const dataMatch = /^data:(image\/[a-zA-Z0-9.+-]+);base64,(.+)$/i.exec(
              c.image_url.url,
            );
            if (dataMatch) {
              extractedImages.push({
                mimeType: dataMatch[1],
                dataBase64: dataMatch[2],
              });
            }
          }
        }
        contentStr = textParts.join("\n");
      }

      const parsedToolCalls: ParsedToolCall[] | undefined = Array.isArray(
        m.tool_calls,
      )
        ? m.tool_calls
            .map((tc: any) => {
              const fn = tc?.function;
              if (!fn?.name) return undefined;
              let argsObj: Record<string, any> = {};
              if (typeof fn.arguments === "string") {
                try {
                  argsObj = JSON.parse(fn.arguments || "{}");
                } catch {
                  argsObj = {};
                }
              } else if (fn.arguments && typeof fn.arguments === "object") {
                argsObj = fn.arguments;
              }
              return {
                id: String(tc.id || `call_${Date.now()}`),
                name: String(fn.name),
                arguments: argsObj,
              };
            })
            .filter(Boolean)
        : undefined;

      return {
        role: m.role === "developer" ? "system" : m.role || "user",
        content: contentStr,
        toolCallId: m.tool_call_id,
        name:
          m.name ||
          (m.tool_call_id
            ? toolCallNamesById.get(String(m.tool_call_id))
            : undefined),
        ...(parsedToolCalls && parsedToolCalls.length > 0
          ? { toolCalls: parsedToolCalls }
          : {}),
        ...(extractedImages.length > 0 ? { images: extractedImages } : {}),
      };
    });

    const callerTools = this.convertToolsList(body.tools, 64);
    const isTemp = this.isBackgroundUtilityRequest(messages, callerTools);
    const runtimeCfg = this.getRuntimeSettings();

    const extractedRoot =
      M365LanguageModelProvider.extractWorkspaceRootFromMessages(messages);
    if (extractedRoot) {
      this.lastKnownWorkspaceRoot = extractedRoot;
    }
    const inferredWorkspaceRoot =
      extractedRoot ||
      this.lastKnownWorkspaceRoot ||
      resolveActiveWorkspaceRoot();

    const sessionKey = this.computeSessionKey(messages, model.id);
    const continuation = isTemp
      ? {}
      : this.prepareContinuation(sessionKey, messages, model.id);

    const abortController = new AbortController();
    res.on("close", () => {
      if (!res.writableFinished) {
        abortController.abort();
      }
    });

    const completionId = `chatcmpl-m365-${Date.now()}`;
    const createdTs = Math.floor(Date.now() / 1000);
    const isStream = Boolean(body.stream);
    const includeUsage = Boolean(body.stream_options?.include_usage);

    if (isStream) {
      res.writeHead(200, {
        "Content-Type": "text/event-stream; charset=utf-8",
        "Cache-Control": "no-cache",
        Connection: "keep-alive",
      });

      res.write(
        `data: ${JSON.stringify({
          id: completionId,
          object: "chat.completion.chunk",
          created: createdTs,
          model: model.id,
          choices: [
            {
              index: 0,
              delta: { role: "assistant", content: "" },
              finish_reason: null,
            },
          ],
        })}\n\n`,
      );

      let emittedVisible = false;
      const runStreamOnce = (useContinuation: boolean) =>
        this.copilotClient.streamTurn(
          {
            model,
            messages,
            deltaMessagesOnly: useContinuation
              ? continuation.deltaMessages
              : undefined,
            tools: callerTools,
            conversationId: useContinuation
              ? continuation.existing?.conversationId
              : undefined,
            sessionId: useContinuation
              ? continuation.existing?.sessionId
              : undefined,
            isFirstTurn: !useContinuation || !continuation.existing,
            temporaryChat: isTemp || runtimeCfg.temporaryChat,
            workIqGrounded: runtimeCfg.workIqGrounded,
            transportMode: runtimeCfg.transportMode,
            accountTier: runtimeCfg.accountTier,
          },
          (chunk) => {
            if (chunk.type === "thinking" && chunk.content) {
              res.write(
                `data: ${JSON.stringify({
                  id: completionId,
                  object: "chat.completion.chunk",
                  created: createdTs,
                  model: model.id,
                  choices: [
                    {
                      index: 0,
                      delta: { reasoning_content: chunk.content },
                      finish_reason: null,
                    },
                  ],
                })}\n\n`,
              );
            } else if (chunk.type === "token" && chunk.content) {
              emittedVisible = true;
              res.write(
                `data: ${JSON.stringify({
                  id: completionId,
                  object: "chat.completion.chunk",
                  created: createdTs,
                  model: model.id,
                  choices: [
                    {
                      index: 0,
                      delta: { content: chunk.content },
                      finish_reason: null,
                    },
                  ],
                })}\n\n`,
              );
            }
          },
          abortController.signal,
        );

      try {
        let result;
        try {
          result = await runStreamOnce(Boolean(continuation.existing));
        } catch (err) {
          if (
            continuation.existing &&
            !emittedVisible &&
            !abortController.signal.aborted
          ) {
            this.sessionMap.delete(sessionKey);
            result = await runStreamOnce(false);
          } else {
            throw err;
          }
        }

        if (!isTemp) {
          this.commitSessionAfterTurn({
            key: sessionKey,
            conversationId: result.conversationId,
            sessionId: result.sessionId,
            modelId: model.id,
            messagesSent: messages,
            assistantReply: result.fullText,
            toolCalls: result.toolCalls,
            priorTurnCount: continuation.existing?.turnCount ?? 0,
            workspaceRoot: inferredWorkspaceRoot,
          });
        }

        if (result.toolCalls.length > 0) {
          for (let idx = 0; idx < result.toolCalls.length; idx++) {
            const tc = result.toolCalls[idx];
            const resolvedName = resolveRequestedToolName(
              tc.name,
              callerTools,
              tc.arguments,
              inferredWorkspaceRoot,
            );
            const matchedTool = callerTools?.find((t) => t.name === resolvedName);
            const normalizedArgs = normalizeToolArguments(
              resolvedName,
              tc.arguments,
              inferredWorkspaceRoot,
              matchedTool?.inputSchema,
            );
            res.write(
              `data: ${JSON.stringify({
                id: completionId,
                object: "chat.completion.chunk",
                created: createdTs,
                model: model.id,
                choices: [
                  {
                    index: 0,
                    delta: {
                      tool_calls: [
                        {
                          index: idx,
                          id: tc.id || `call_${Date.now()}_${idx}`,
                          type: "function",
                          function: {
                            name: resolvedName,
                            arguments: JSON.stringify(normalizedArgs),
                          },
                        },
                      ],
                    },
                    finish_reason: null,
                  },
                ],
              })}\n\n`,
            );
          }

          res.write(
            `data: ${JSON.stringify({
              id: completionId,
              object: "chat.completion.chunk",
              created: createdTs,
              model: model.id,
              choices: [{ index: 0, delta: {}, finish_reason: "tool_calls" }],
            })}\n\n`,
          );
        } else {
          if (!emittedVisible && result.fullText.trim()) {
            const clean = M365CopilotClient.stripToolCallsAndArtifacts(
              result.fullText,
            );
            if (clean) {
              res.write(
                `data: ${JSON.stringify({
                  id: completionId,
                  object: "chat.completion.chunk",
                  created: createdTs,
                  model: model.id,
                  choices: [
                    { index: 0, delta: { content: clean }, finish_reason: null },
                  ],
                })}\n\n`,
              );
            }
          }

          res.write(
            `data: ${JSON.stringify({
              id: completionId,
              object: "chat.completion.chunk",
              created: createdTs,
              model: model.id,
              choices: [{ index: 0, delta: {}, finish_reason: "stop" }],
            })}\n\n`,
          );
        }

        if (includeUsage) {
          const promptTokens = Math.ceil(
            messages.reduce((acc, m) => acc + (m.content?.length || 0), 0) / 4,
          );
          const completionTokens = Math.ceil(result.fullText.length / 4);
          res.write(
            `data: ${JSON.stringify({
              id: completionId,
              object: "chat.completion.chunk",
              created: createdTs,
              model: model.id,
              choices: [],
              usage: {
                prompt_tokens: promptTokens,
                completion_tokens: completionTokens,
                total_tokens: promptTokens + completionTokens,
              },
            })}\n\n`,
          );
        }

        res.write("data: [DONE]\n\n");
        res.end();
      } catch (err: any) {
        if (!res.writableEnded) {
          res.write(
            `data: ${JSON.stringify({ error: { message: err.message } })}\n\n`,
          );
          res.end();
        }
      }
      return;
    }

    // Non-streaming OpenAI chat completion
    try {
      const result = await this.copilotClient.streamTurn(
        {
          model,
          messages,
          deltaMessagesOnly: continuation.deltaMessages,
          tools: callerTools,
          conversationId: continuation.existing?.conversationId,
          sessionId: continuation.existing?.sessionId,
          isFirstTurn: !continuation.existing,
          temporaryChat: isTemp || runtimeCfg.temporaryChat,
          workIqGrounded: runtimeCfg.workIqGrounded,
          transportMode: runtimeCfg.transportMode,
          accountTier: runtimeCfg.accountTier,
        },
        () => {},
        abortController.signal,
      );

      if (!isTemp) {
        this.commitSessionAfterTurn({
          key: sessionKey,
          conversationId: result.conversationId,
          sessionId: result.sessionId,
          modelId: model.id,
          messagesSent: messages,
          assistantReply: result.fullText,
          toolCalls: result.toolCalls,
          priorTurnCount: continuation.existing?.turnCount ?? 0,
          workspaceRoot: inferredWorkspaceRoot,
        });
      }

      const cleanContent = M365CopilotClient.stripToolCallsAndArtifacts(
        result.fullText,
      );
      const hasTools = result.toolCalls.length > 0;

      res.writeHead(200, { "Content-Type": "application/json" });
      res.end(
        JSON.stringify({
          id: completionId,
          object: "chat.completion",
          created: createdTs,
          model: model.id,
          choices: [
            {
              index: 0,
              message: {
                role: "assistant",
                content: cleanContent || null,
                ...(hasTools
                  ? {
                      tool_calls: result.toolCalls.map((tc) => {
                        const resolvedName = resolveRequestedToolName(
                          tc.name,
                          callerTools,
                          tc.arguments,
                          inferredWorkspaceRoot,
                        );
                        const matchedTool = callerTools?.find(
                          (t) => t.name === resolvedName,
                        );
                        const normalizedArgs = normalizeToolArguments(
                          resolvedName,
                          tc.arguments,
                          inferredWorkspaceRoot,
                          matchedTool?.inputSchema,
                        );
                        return {
                          id: tc.id,
                          type: "function",
                          function: {
                            name: resolvedName,
                            arguments: JSON.stringify(normalizedArgs),
                          },
                        };
                      }),
                    }
                  : {}),
              },
              finish_reason: hasTools ? "tool_calls" : "stop",
            },
          ],
        }),
      );
    } catch (err: any) {
      res.writeHead(500, { "Content-Type": "application/json" });
      res.end(JSON.stringify({ error: { message: err.message } }));
    }
  }

  // =========================================================================
  // 2. Native vscode.LanguageModelChatProvider Implementation
  // =========================================================================

  public async provideLanguageModelChatInformation(
    options: vscode.PrepareLanguageModelChatModelOptions,
    _token: vscode.CancellationToken,
  ): Promise<vscode.LanguageModelChatInformation[]> {
    if (options && options.silent === false) {
      const isAuth = await this.authManager.isAuthenticated();
      if (!isAuth) {
        const loggedIn = await this.authManager.login();
        if (loggedIn) {
          await this.modelManager.refreshModels();
        }
      }
    }

    let models = this.modelManager.getModels();
    if (models.length === 0 && (await this.authManager.isAuthenticated())) {
      models = await this.modelManager.refreshModels();
    }

    const userLabel = this.authManager.getUserDisplayLabel();

    return models.map((m) => {
      const limits = M365LanguageModelProvider.computeTokenLimits(m);
      const badge = m.verifiedFromPicker
        ? "M365 App Verified"
        : m.scenarioMode === "paid"
          ? "M365 Premium"
          : "M365 Included";

      const info: any = {
        id: m.id,
        name: `M365 Copilot: ${m.name}`,
        family: M365LanguageModelProvider.getCopilotModelFamily(m),
        version: "1.0.0",
        detail: `Microsoft 365 Copilot (${badge})`,
        tooltip: `${m.name} via Microsoft 365 Copilot (${userLabel})`,
        maxInputTokens: limits.maxInputTokens,
        maxOutputTokens: limits.maxOutputTokens,
        maxContextWindowTokens: limits.contextWindow,
        isUserSelectable: true,
        // Use strictly stable LanguageModelChatCapabilities (never proposed-API `editTools`, which
        // makes VS Code's $provideLanguageModelChatInfo throw `chatProvider` proposal errors and register 0 models).
        capabilities: {
          toolCalling: Boolean(m.supportsTools),
          imageInput: Boolean(m.supportsVision),
        },
      };
      return info as vscode.LanguageModelChatInformation;
    });
  }

  public async provideLanguageModelChatResponse(
    model: vscode.LanguageModelChatInformation,
    messages: readonly vscode.LanguageModelChatRequestMessage[],
    options: vscode.ProvideLanguageModelChatResponseOptions,
    progress: vscode.Progress<vscode.LanguageModelResponsePart>,
    token: vscode.CancellationToken,
  ): Promise<void> {
    let creds = await this.authManager.getActiveCredentials();
    if (!creds) {
      const loggedIn = await this.authManager.login();
      if (!loggedIn) {
        throw new Error(
          "Microsoft 365 Copilot sign-in is required. Run 'Microsoft 365 Copilot Bridge: Sign In with Microsoft 365 Account' in VS Code.",
        );
      }
      creds = await this.authManager.getActiveCredentials();
      if (!creds) {
        throw new Error("Microsoft 365 Copilot authentication required.");
      }
    }

    const discovered = this.resolveRequestedModel(model?.id);
    this.log?.(
      `[NativeLM] Chat request -> ${discovered.name} (id=${discovered.id}, tone=${discovered.tone}, scenario=${discovered.scenarioMode})`,
    );
    const convertedMessages = this.convertVsCodeMessages(messages);
    const callerTools = this.convertToolsList(options?.tools, 64);
    const isTemp = this.isBackgroundUtilityRequest(
      convertedMessages,
      callerTools,
    );
    const runtimeCfg = this.getRuntimeSettings();

    const extractedRoot =
      M365LanguageModelProvider.extractWorkspaceRootFromMessages(
        convertedMessages,
      );
    if (extractedRoot) {
      this.lastKnownWorkspaceRoot = extractedRoot;
    }
    const inferredWorkspaceRoot =
      extractedRoot ||
      this.lastKnownWorkspaceRoot ||
      resolveActiveWorkspaceRoot();

    const sessionKey = this.computeSessionKey(convertedMessages, discovered.id);
    const continuation = isTemp
      ? {}
      : this.prepareContinuation(sessionKey, convertedMessages, discovered.id);

    const abortController = new AbortController();
    const cancelSub = token.onCancellationRequested(() =>
      abortController.abort(),
    );

    const TextPartCtor = vscode.LanguageModelTextPart;
    const ToolCallPartCtor = vscode.LanguageModelToolCallPart;
    const ThinkingPartCtor = (vscode as any).LanguageModelThinkingPart;

    let isThinkingOpen = false;
    let emittedVisible = false;

    const closeThinkingIfNeeded = () => {
      if (isThinkingOpen && ThinkingPartCtor) {
        isThinkingOpen = false;
        try {
          progress.report(
            new ThinkingPartCtor("", "", { vscode_reasoning_done: true }),
          );
        } catch {
          // 1-arg constructor fallback
        }
      }
    };

    const runNativeOnce = (useContinuation: boolean) =>
      this.copilotClient.streamTurn(
        {
          model: discovered,
          messages: convertedMessages,
          deltaMessagesOnly: useContinuation
            ? continuation.deltaMessages
            : undefined,
          tools: callerTools,
          conversationId: useContinuation
            ? continuation.existing?.conversationId
            : undefined,
          sessionId: useContinuation
            ? continuation.existing?.sessionId
            : undefined,
          isFirstTurn: !useContinuation || !continuation.existing,
          temporaryChat: isTemp || runtimeCfg.temporaryChat,
          workIqGrounded: runtimeCfg.workIqGrounded,
          transportMode: runtimeCfg.transportMode,
          accountTier: runtimeCfg.accountTier,
        },
        (chunk) => {
          if (chunk.type === "thinking" && chunk.content && ThinkingPartCtor) {
            isThinkingOpen = true;
            progress.report(new ThinkingPartCtor(chunk.content));
          } else if (chunk.type === "token" && chunk.content) {
            closeThinkingIfNeeded();
            emittedVisible = true;
            progress.report(new TextPartCtor(chunk.content));
          }
        },
        abortController.signal,
      );

    try {
      let result;
      try {
        result = await runNativeOnce(Boolean(continuation.existing));
      } catch (err) {
        if (
          continuation.existing &&
          !emittedVisible &&
          !abortController.signal.aborted
        ) {
          this.sessionMap.delete(sessionKey);
          result = await runNativeOnce(false);
        } else {
          throw err;
        }
      }

      if (!isTemp) {
        this.commitSessionAfterTurn({
          key: sessionKey,
          conversationId: result.conversationId,
          sessionId: result.sessionId,
          modelId: discovered.id,
          messagesSent: convertedMessages,
          assistantReply: result.fullText,
          toolCalls: result.toolCalls,
          priorTurnCount: continuation.existing?.turnCount ?? 0,
          workspaceRoot: inferredWorkspaceRoot,
        });
      }

      if (result.toolCalls.length > 0) {
        closeThinkingIfNeeded();
        const reportedIds = new Set<string>();
        for (const tc of result.toolCalls) {
          const callId = tc.id || `call_${Date.now()}_${reportedIds.size}`;
          if (reportedIds.has(callId)) continue;
          reportedIds.add(callId);

          const resolvedName = resolveRequestedToolName(
            tc.name,
            callerTools,
            tc.arguments,
            inferredWorkspaceRoot,
          );
          const matchedTool = callerTools?.find((t) => t.name === resolvedName);
          const normalizedArgs = normalizeToolArguments(
            resolvedName,
            tc.arguments,
            inferredWorkspaceRoot,
            matchedTool?.inputSchema,
          );
          progress.report(
            new ToolCallPartCtor(callId, resolvedName, normalizedArgs),
          );
        }
      } else if (!emittedVisible && result.fullText.trim()) {
        const clean = M365CopilotClient.stripToolCallsAndArtifacts(
          result.fullText,
        );
        if (clean) {
          closeThinkingIfNeeded();
          progress.report(new TextPartCtor(clean));
        }
      }
    } finally {
      closeThinkingIfNeeded();
      cancelSub.dispose();
    }
  }

  public async provideTokenCount(
    _model: vscode.LanguageModelChatInformation,
    text: string | vscode.LanguageModelChatRequestMessage,
    _token: vscode.CancellationToken,
  ): Promise<number> {
    if (typeof text === "string") {
      return Math.ceil(text.length / 4);
    }
    return Math.ceil(JSON.stringify(text || "").length / 4);
  }

  public dispose(): void {
    if (this.bridgeWatchdogTimer) {
      clearInterval(this.bridgeWatchdogTimer);
      this.bridgeWatchdogTimer = undefined;
    }
    if (this.openAiServer) {
      try {
        (this.openAiServer as any).closeAllConnections?.();
        this.openAiServer.close();
      } catch {
        // ignore
      }
      this.openAiServer = undefined;
    }
    for (const d of this.disposables) {
      d.dispose();
    }
    this.onDidChangeEmitter.dispose();
  }
}
