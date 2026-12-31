import * as crypto from "crypto";
import type {
  ActiveM365Credentials,
  M365AuthManager,
} from "../auth/M365AuthManager";
import {
  extractLivePickerFromHtml,
  extractLivePickerItemsFromObject,
  M365LivePickerItem,
} from "../auth/M365CdpClient";
import { M365Transport, M365WsUpgradeError } from "./M365Transport";

const RS = "\x1e";

export type M365TransportMode = "auto" | "chathub" | "streamhub";
export type M365AccountTier = "enterprise" | "edu" | "individual";

export interface ImageAttachment {
  mimeType: string;
  dataBase64: string;
  name?: string;
}

export interface DiscoveredM365Model {
  id: string;
  name: string;
  provider: "openai" | "anthropic";
  tone: string;
  scenarioMode: "included" | "paid";
  preferredTransport?: "chathub" | "streamhub";
  description?: string;
  contextWindow: number;
  maxOutputTokens: number;
  supportsTools: boolean;
  supportsVision: boolean;
  usesCredits?: boolean;
  verifiedFromPicker?: boolean;
}

export interface ToolDefinition {
  name: string;
  description: string;
  inputSchema?: Record<string, any>;
}

export interface ParsedToolCall {
  id: string;
  name: string;
  arguments: Record<string, any>;
}

export interface ChatMessage {
  role: "system" | "user" | "assistant" | "tool";
  content: string;
  name?: string;
  toolCallId?: string;
  toolCalls?: ParsedToolCall[];
  images?: ImageAttachment[];
}

export interface StreamChunk {
  type: "token" | "thinking" | "tool_call" | "done";
  content: string;
  toolCall?: ParsedToolCall;
}

export interface M365TurnOptions {
  model: DiscoveredM365Model;
  messages: ChatMessage[];
  deltaMessagesOnly?: ChatMessage[];
  tools?: ToolDefinition[];
  conversationId?: string;
  sessionId?: string;
  isFirstTurn?: boolean;
  temporaryChat?: boolean;
  workIqGrounded?: boolean;
  transportMode?: M365TransportMode;
  accountTier?: M365AccountTier;
}

export interface M365TurnResult {
  conversationId: string;
  sessionId: string;
  fullText: string;
  toolCalls: ParsedToolCall[];
}

const CHATHUB_VARIANTS = [
  "EnableMcpServerWidgets",
  "feature.EnableMcpServerWidgets",
  "feature.EnableLuForChatCIQ",
  "feature.enableChatCIQPlugin",
  "EnableRequestPlugins",
  "feature.EnableSensitivityLabels",
  "EnableUnsupportedUrlDetector",
  "feature.IsCustomEngineCopilotEnabled",
  "feature.bizchatfluxv3",
  "feature.enablechatpages",
  "feature.enableCodeCanvas",
  "feature.turnOnWorkTabRecommendation",
  "turnOffWorkTabUpsellFromClient",
  "feature.turnOnDARecommendation",
  "feature.IsStreamingModeInChatRequestEnabled",
  "IncludeSourceAttributionsConcise",
  "SkipPublishEmptyMessage",
  "feature.EnableDeduplicatingSourceAttributions",
  "Enable3PActionProgressMessages",
  "feature.enableClientWebRtc",
  "feature.EnableMeetingRecapOfSeriesMeetingWithCiq",
  "feature.EnableReferencesListCompleteSignal",
  "feature.StorageMessageSplitDisabled",
  "feature.EnableCuaTakeControlApi",
  "feature.cwcallowedos",
  "feature.disabledisallowedmsgs",
  "feature.enableCitationsForSynthesisData",
  "feature.enableGenerateGraphicArtOptionsSet",
  "cdximagen",
  "feature.EnableUpdatedUXForConfirmationDialog",
  "feature.EnableClientFileURLSupportForOfficeWebPaidCopilot",
  "feature.EnableDesignEditorImageGrounding",
  "feature.EnableDesignerEditor",
  "feature.OfficeWebToHelix",
  "feature.OfficeDesktopToHelix",
  "feature.M365TeamsHubToHelix",
  "feature.OwaHubToHelix",
  "feature.MonarchHubToHelix",
  "feature.Win32OutlookHubToHelix",
  "feature.MacOutlookHubToHelix",
  "Agt_bizchat_enableGpt5ForHelix",
].join(",");

const STREAMHUB_VARIANTS = `${CHATHUB_VARIANTS},streamhub11,feature.enablestreamhubstop`;

const CODE_INTERPRETER_OPTIONS_SETS = [
  "cwc_code_interpreter",
  "cwc_code_interpreter_amsfix",
  "cwc_code_interpreter_citation_fix",
  "code_interpreter_interactive_charts",
  "code_interpreter_matplotlib_patching",
];

const ALLOWED_MESSAGE_TYPES = [
  "Chat",
  "Suggestion",
  "InternalSearchQuery",
  "Disengaged",
  "InternalLoaderMessage",
  "Progress",
  "RenderCardRequest",
  "SemanticSerp",
  "GenerateContentQuery",
  "SearchQuery",
  "ConfirmationCard",
  "DeveloperLogs",
  "EndOfRequest",
  "ReferencesListComplete",
  "GeneratedCode",
];

/**
 * Built-in catalog of verified Microsoft 365 Copilot tones & scenario configurations.
 */
export const DEFAULT_M365_MODELS: ReadonlyArray<DiscoveredM365Model> = [
  {
    id: "gpt-6.2-sol",
    name: "GPT-6.2 Sol",
    provider: "openai",
    tone: "Gpt_62_Sol_Reasoning",
    scenarioMode: "included",
    description: "GPT-6.2 Sol reasoning model via Microsoft 365 Copilot",
    contextWindow: 400000,
    maxOutputTokens: 32768,
    supportsTools: true,
    supportsVision: true,
  },
  {
    id: "gpt-6.1-sol",
    name: "GPT-6.1 Sol",
    provider: "openai",
    tone: "Gpt_61_Sol_Reasoning",
    scenarioMode: "included",
    description: "GPT-6.1 Sol reasoning model via Microsoft 365 Copilot",
    contextWindow: 400000,
    maxOutputTokens: 32768,
    supportsTools: true,
    supportsVision: true,
  },
  {
    id: "claude-sonnet-5.5",
    name: "Claude Sonnet 5.5",
    provider: "anthropic",
    tone: "Claude_Sonnet",
    scenarioMode: "paid",
    description: "Anthropic Claude Sonnet 5.5 via Microsoft 365 Copilot",
    contextWindow: 640000,
    maxOutputTokens: 32768,
    supportsTools: true,
    supportsVision: true,
  },
  {
    id: "claude-opus-5.5",
    name: "Claude Opus 5.5",
    provider: "anthropic",
    tone: "Claude_Opus",
    scenarioMode: "paid",
    description: "Anthropic Claude Opus 5.5 via Microsoft 365 Copilot",
    contextWindow: 640000,
    maxOutputTokens: 32768,
    supportsTools: true,
    supportsVision: true,
  },
  {
    id: "claude-auto",
    name: "Claude Auto (Opus 5.5 StreamHub)",
    provider: "anthropic",
    tone: "Claude_Auto",
    scenarioMode: "paid",
    preferredTransport: "streamhub",
    description:
      "Claude Auto (Opus 5.5 over StreamHub without priority-access cap)",
    contextWindow: 640000,
    maxOutputTokens: 32768,
    supportsTools: true,
    supportsVision: true,
  },
  {
    id: "claude-sonnet-5",
    name: "Claude Sonnet 5",
    provider: "anthropic",
    tone: "Claude_Sonnet_5",
    scenarioMode: "paid",
    description: "Anthropic Claude Sonnet 5 via Microsoft 365 Copilot",
    contextWindow: 640000,
    maxOutputTokens: 32768,
    supportsTools: true,
    supportsVision: true,
  },
  {
    id: "claude-sonnet-4.6",
    name: "Claude Sonnet 4.6",
    provider: "anthropic",
    tone: "Claude_Sonnet",
    scenarioMode: "included",
    description: "Anthropic Claude Sonnet 4.6 (Included Scenario)",
    contextWindow: 640000,
    maxOutputTokens: 32768,
    supportsTools: true,
    supportsVision: true,
  },
  {
    id: "claude-opus-4.8",
    name: "Claude Opus 4.8",
    provider: "anthropic",
    tone: "Claude_Opus",
    scenarioMode: "included",
    description: "Anthropic Claude Opus 4.8 (Included Scenario, Unmetered)",
    contextWindow: 640000,
    maxOutputTokens: 32768,
    supportsTools: true,
    supportsVision: true,
  },
  {
    id: "gpt-6-sol",
    name: "GPT-6.0 Sol",
    provider: "openai",
    tone: "Gpt_6_Sol_Reasoning",
    scenarioMode: "included",
    description: "GPT-6.0 Sol reasoning model via Microsoft 365 Copilot",
    contextWindow: 400000,
    maxOutputTokens: 32768,
    supportsTools: true,
    supportsVision: true,
  },
  {
    id: "gpt-6-think-deeper",
    name: "GPT-6 Think Deeper",
    provider: "openai",
    tone: "Gpt_6_Reasoning",
    scenarioMode: "paid",
    description: "GPT-6 Think Deeper reasoning model via Microsoft 365 Copilot",
    contextWindow: 400000,
    maxOutputTokens: 32768,
    supportsTools: true,
    supportsVision: true,
  },
  {
    id: "gpt-6.2-astra",
    name: "GPT-6.2 Astra",
    provider: "openai",
    tone: "Gpt_62_Astra_Reasoning",
    scenarioMode: "included",
    usesCredits: true,
    description:
      "GPT-6.2 Astra reasoning model via Microsoft 365 Copilot (Uses Copilot Credits)",
    contextWindow: 400000,
    maxOutputTokens: 32768,
    supportsTools: true,
    supportsVision: true,
  },
  {
    id: "claude-fable-5.1",
    name: "Claude Fable 5.1",
    provider: "anthropic",
    tone: "Claude_Fable",
    scenarioMode: "included",
    usesCredits: true,
    description:
      "Anthropic Claude Fable 5.1 via Microsoft 365 Copilot (Uses Copilot Credits)",
    contextWindow: 640000,
    maxOutputTokens: 32768,
    supportsTools: true,
    supportsVision: true,
  },
  {
    id: "gpt-5.6-think-deeper",
    name: "GPT-5.6 Think Deeper",
    provider: "openai",
    tone: "Gpt_5_6_Reasoning",
    scenarioMode: "included",
    description: "GPT-5.6 Sol Think Deeper reasoning model",
    contextWindow: 400000,
    maxOutputTokens: 32768,
    supportsTools: true,
    supportsVision: true,
  },
  {
    id: "gpt-5.6",
    name: "GPT-5.6 Quick Response",
    provider: "openai",
    tone: "Gpt_5_6_Chat",
    scenarioMode: "included",
    description: "GPT-5.6 Sol Quick Response chat model",
    contextWindow: 400000,
    maxOutputTokens: 32768,
    supportsTools: true,
    supportsVision: true,
  },
  {
    id: "gpt-5.5-think-deeper",
    name: "GPT-5.5 Think Deeper",
    provider: "openai",
    tone: "Gpt_5_5_Reasoning",
    scenarioMode: "included",
    description: "GPT-5.5 Think Deeper reasoning model",
    contextWindow: 400000,
    maxOutputTokens: 32768,
    supportsTools: true,
    supportsVision: true,
  },
  {
    id: "gpt-5.5",
    name: "GPT-5.5 Quick Response",
    provider: "openai",
    tone: "Gpt_5_5_Chat",
    scenarioMode: "included",
    description: "GPT-5.5 fast chat & agentic model",
    contextWindow: 400000,
    maxOutputTokens: 32768,
    supportsTools: true,
    supportsVision: true,
  },
  {
    id: "m365-copilot",
    name: "Auto (M365 Copilot)",
    provider: "openai",
    tone: "magic",
    scenarioMode: "included",
    description: "Microsoft 365 Copilot default automatic model router",
    contextWindow: 400000,
    maxOutputTokens: 32768,
    supportsTools: true,
    supportsVision: true,
  },
];

const BRACKET_COLON_RE = /\[\w+\]:\s*/y;

/**
 * Restores `[word]: ` tokens that Microsoft 365 Copilot's final-snapshot post-processor
 * strips from code blocks while preserving them in raw streaming deltas.
 */
export function restoreStrippedBracketTokens(
  rawFromDeltas: string,
  postProcessedFinal: string,
): string | null {
  let i = 0;
  let j = 0;
  while (i < rawFromDeltas.length && j < postProcessedFinal.length) {
    if (rawFromDeltas[i] === postProcessedFinal[j]) {
      i++;
      j++;
      continue;
    }
    BRACKET_COLON_RE.lastIndex = i;
    const match = BRACKET_COLON_RE.exec(rawFromDeltas);
    if (!match) {
      return null;
    }
    i += match[0].length;
  }
  while (i < rawFromDeltas.length) {
    BRACKET_COLON_RE.lastIndex = i;
    const match = BRACKET_COLON_RE.exec(rawFromDeltas);
    if (!match) {
      return null;
    }
    i += match[0].length;
  }
  return rawFromDeltas + postProcessedFinal.slice(j);
}

/**
 * Assembles multi-message bot turns from M365 Copilot's mixed cursor + delta + snapshot
 * stream without dropping message heads or duplicating StreamHub restarts.
 */
export class M365TurnComposer {
  private readonly messageTexts = new Map<string, string>();
  private readonly activeDeltaRuns = new Map<
    string,
    { base: string; deltas: string }
  >();
  private readonly longestDeltaBuilt = new Map<string, string>();
  private currentMessageKey: string | null = null;

  private finalizeRun(key: string): void {
    const run = this.activeDeltaRuns.get(key);
    this.activeDeltaRuns.delete(key);
    if (!run || !run.deltas) return;
    const combined = run.base + run.deltas;
    const prevBest = this.longestDeltaBuilt.get(key) || "";
    if (combined.length > prevBest.length) {
      this.longestDeltaBuilt.set(key, combined);
    }
  }

  public setCursor(messageId: string): void {
    this.currentMessageKey = messageId;
  }

  public applyDelta(deltaText: string): void {
    if (!deltaText) return;
    const key = this.currentMessageKey ?? "";
    const current = this.messageTexts.get(key) ?? "";
    const run = this.activeDeltaRuns.get(key) ?? { base: current, deltas: "" };
    run.deltas += deltaText;
    this.activeDeltaRuns.set(key, run);
    this.messageTexts.set(key, current + deltaText);
  }

  public applySnapshot(messageId: string | undefined, snapshotText: string): void {
    const key = messageId ?? this.currentMessageKey ?? "";
    if (this.currentMessageKey === null) {
      this.currentMessageKey = key;
    }
    this.finalizeRun(key);
    const current = this.messageTexts.get(key) ?? "";
    if (snapshotText.length > current.length) {
      this.messageTexts.set(key, snapshotText);
      return;
    }
    if (snapshotText && snapshotText.length <= current.length) {
      const restored = restoreStrippedBracketTokens(current, snapshotText);
      if (restored && restored.length > current.length) {
        this.messageTexts.set(key, restored);
      }
    }
  }

  public restartStreamHubMessage(messageId: string, baseText: string): void {
    this.currentMessageKey = messageId;
    this.finalizeRun(messageId);
    this.messageTexts.set(messageId, baseText);
  }

  public get currentText(): string {
    return Array.from(this.messageTexts.values())
      .filter((t) => t.length > 0)
      .join("\n\n");
  }

  public get settledText(): string {
    return Array.from(this.messageTexts.entries())
      .map(([key, finalSnap]) => {
        const active = this.activeDeltaRuns.get(key);
        const activeText = active?.deltas ? active.base + active.deltas : "";
        const bestSaved = this.longestDeltaBuilt.get(key) || "";
        const rawCandidate =
          activeText.length > bestSaved.length ? activeText : bestSaved;
        return rawCandidate
          ? (restoreStrippedBracketTokens(rawCandidate, finalSnap) ?? finalSnap)
          : finalSnap;
      })
      .filter((t) => t.length > 0)
      .join("\n\n");
  }
}

function extractCursorMessageId(cursorJ?: string): string | null {
  if (!cursorJ) return null;
  const m = /^\$\['([^']+)'\]/.exec(cursorJ);
  return m ? m[1] : null;
}

function extractCursorBaseText(
  msg: Record<string, any>,
  cursorJ?: string,
): string | undefined {
  if (cursorJ) {
    const subMatch = /^\$\['[^']+'\]\.(.+)$/.exec(cursorJ);
    if (
      subMatch?.[1] &&
      /^([A-Za-z_]\w*|\[\d+\])(\.[A-Za-z_]\w*|\[\d+\])*$/.test(subMatch[1])
    ) {
      let cur: any = msg;
      const segRe = /([A-Za-z_]\w*)|\[(\d+)\]/g;
      let sm: RegExpExecArray | null;
      while ((sm = segRe.exec(subMatch[1])) !== null) {
        const prop = sm[1] ?? sm[2];
        if (cur == null || typeof cur !== "object" || !(prop in cur)) {
          return typeof msg.text === "string" ? msg.text : undefined;
        }
        cur = cur[prop];
      }
      if (typeof cur === "string") {
        return cur;
      }
    }
  }
  return typeof msg.text === "string" ? msg.text : undefined;
}

function normalizePickerWireTone(pickerId: string): string {
  const trimmed = pickerId.trim();
  const lower = trimmed.toLowerCase();
  if (lower === "magic" || lower === "auto") return "magic";
  if (lower === "chat" || lower === "quick") return "Gpt_5_5_Chat";
  if (lower === "reasoning" || lower === "thinkdeeper") {
    return "Gpt_5_5_Reasoning";
  }
  return trimmed;
}

/**
 * Client for Microsoft 365 Copilot (`substrate.office.com` ChatHub + `substrate.svc.cloud.microsoft` StreamHub)
 * and live zero-quota model picker discovery (`copilot.cloud.microsoft`).
 */
export class M365CopilotClient {
  constructor(
    private readonly authManager: M365AuthManager,
    private readonly log?: (msg: string) => void,
  ) {}

  /**
   * Minimal placeholder shown before the user signs in so unlicensed/unverified models
   * are never spammed into GitHub Copilot Chat.
   */
  public getSignedOutPlaceholderModels(): DiscoveredM365Model[] {
    return [
      {
        id: "m365-copilot",
        name: "Auto (Sign in to sync your M365 license models)",
        provider: "openai",
        tone: "magic",
        scenarioMode: "included",
        description:
          "Sign in with your Microsoft 365 Copilot account to discover the exact models enabled on your license",
        contextWindow: 400000,
        maxOutputTokens: 32768,
        supportsTools: true,
        supportsVision: true,
      },
    ];
  }

  /**
   * Conservative baseline returned only if signed in without live picker metadata
   * (e.g. bare WebSocket token paste without cookies or refresh token).
   */
  public getInitialModels(): DiscoveredM365Model[] {
    return [
      {
        id: "m365-copilot",
        name: "Auto (M365 Copilot)",
        provider: "openai",
        tone: "magic",
        scenarioMode: "included",
        description: "Microsoft 365 Copilot automatic model router",
        contextWindow: 400000,
        maxOutputTokens: 32768,
        supportsTools: true,
        supportsVision: true,
      },
      {
        id: "gpt-5.5",
        name: "Quick response",
        provider: "openai",
        tone: "Gpt_5_5_Chat",
        scenarioMode: "included",
        description: "Microsoft 365 Copilot Quick response",
        contextWindow: 400000,
        maxOutputTokens: 32768,
        supportsTools: true,
        supportsVision: true,
      },
      {
        id: "gpt-5.5-think-deeper",
        name: "Think deeper",
        provider: "openai",
        tone: "Gpt_5_5_Reasoning",
        scenarioMode: "included",
        description: "Microsoft 365 Copilot Think deeper",
        contextWindow: 400000,
        maxOutputTokens: 32768,
        supportsTools: true,
        supportsVision: true,
      },
    ];
  }

  /**
   * Maps the EXACT enabled items returned by the user's live M365 Copilot model picker
   * (`availableModelSelectionOptions`) into selectable VS Code / Copilot Chat models.
   * Policy-disabled or unlicensed entries are strictly excluded.
   */
  public static mapLivePickerItemsToModels(
    pickerItems: M365LivePickerItem[],
  ): DiscoveredM365Model[] {
    const out: DiscoveredM365Model[] = [];
    const seenIds = new Set<string>();

    for (const item of pickerItems) {
      if (item.disabled) {
        continue;
      }
      const rawId = item.id.trim();
      const lowerRaw = rawId.toLowerCase();
      const title = (item.title || rawId).trim();
      const lowerTitle = title.toLowerCase();

      let id = "";
      let wireTone = normalizePickerWireTone(rawId);
      let provider: "openai" | "anthropic" = /^claude/i.test(rawId) ||
        lowerTitle.includes("claude") ||
        lowerTitle.includes("sonnet") ||
        lowerTitle.includes("opus") ||
        lowerTitle.includes("fable")
        ? "anthropic"
        : "openai";
      let scenarioMode: "included" | "paid" = "included";
      let preferredTransport: "chathub" | "streamhub" | undefined;
      // Advertise realistic M365 retrieval-backed budgets (640k for Anthropic Claude,
      // 400k for GPT/Auto) so Copilot CLI's pre-flight static-context check never blocks
      // workspaces with hundreds of MCP tool schemas (our bridge compacts to top 64 tools).
      let contextWindow = provider === "anthropic" ? 640000 : 400000;
      let usesCredits = lowerTitle.includes("credit");

      if (lowerRaw === "magic" || lowerRaw === "auto") {
        id = "m365-copilot";
        wireTone = "magic";
      } else if (lowerRaw === "chat" || lowerRaw === "quick") {
        id = "m365-quick";
        wireTone = "Gpt_5_5_Chat";
      } else if (lowerRaw === "reasoning" || lowerRaw === "thinkdeeper") {
        id = "m365-think-deeper";
        wireTone = "Gpt_5_5_Reasoning";
      } else if (lowerRaw === "gpt_6_sol_chat") {
        id = "gpt-6";
        wireTone = "Gpt_6_Sol_Chat";
        scenarioMode = "paid";
        preferredTransport = "streamhub";
        contextWindow = 400000;
      } else if (lowerRaw === "claude_sonnet") {
        const is55 = lowerTitle.includes("5.5");
        id = is55 ? "claude-sonnet-5.5" : "claude-sonnet";
        wireTone = "Claude_Sonnet";
        scenarioMode = is55 ? "paid" : "included";
        contextWindow = 640000;
      } else if (lowerRaw === "claude_opus") {
        const isIncludedOpus =
          lowerTitle.includes("4.8") || lowerTitle.includes("4.5");
        id = isIncludedOpus ? "claude-opus-4.8" : "claude-opus-5.5";
        wireTone = "Claude_Opus";
        scenarioMode = isIncludedOpus ? "included" : "paid";
        contextWindow = 640000;
      } else {
        const catalogMatch = DEFAULT_M365_MODELS.find(
          (m) => m.tone.toLowerCase() === wireTone.toLowerCase(),
        );
        if (catalogMatch) {
          id = catalogMatch.id;
          wireTone = catalogMatch.tone;
          provider = catalogMatch.provider;
          scenarioMode = catalogMatch.scenarioMode;
          preferredTransport = catalogMatch.preferredTransport;
          contextWindow = catalogMatch.contextWindow;
          usesCredits = Boolean(catalogMatch.usesCredits || usesCredits);
        } else {
          id = rawId
            .toLowerCase()
            .replace(/_/g, "-")
            .replace(/[^a-z0-9.-]/g, "");
          if (/^claude/i.test(rawId)) {
            contextWindow = 640000;
          } else {
            contextWindow = 400000;
          }
          if (
            rawId === "Claude_Sonnet_5" ||
            rawId === "Gpt_6_Reasoning" ||
            rawId === "Gpt_6_Astra_Reasoning" ||
            rawId === "Claude_Auto"
          ) {
            scenarioMode = "paid";
          }
          if (rawId === "Claude_Auto") {
            preferredTransport = "streamhub";
          }
        }
      }

      if (!id || seenIds.has(id)) {
        continue;
      }
      // Namespace every M365 model ID with `m365-` so it never collides with
      // built-in GitHub Copilot model IDs (e.g. `gpt-6.2-sol`, `claude-sonnet-5.5`)
      // inside VS Code's Copilot CLI Agent Host model registry.
      if (!id.startsWith("m365-")) {
        id = `m365-${id}`;
      }
      if (seenIds.has(id)) {
        continue;
      }
      seenIds.add(id);

      out.push({
        id,
        name: title,
        provider,
        tone: wireTone,
        scenarioMode,
        ...(preferredTransport ? { preferredTransport } : {}),
        ...(usesCredits ? { usesCredits: true } : {}),
        description: `${title} (Verified on your Microsoft 365 Copilot license • tone: ${wireTone})`,
        contextWindow,
        maxOutputTokens: 32768,
        supportsTools: true,
        supportsVision: true,
        verifiedFromPicker: true,
      });
    }

    return out;
  }

  /**
   * Discovers the exact models enabled on the user's Microsoft 365 Copilot license:
   * 1. Live picker items captured during interactive web sign-in
   * 2. Direct SSR bootstrap / RefreshNavPane using stored `OhpAuth` web session cookies
   * 3. RefreshNavPane using `M365Copilot.Read.All` bearer token
   * Returns ONLY the user's entitled models when discovery succeeds.
   */
  public async discoverModels(): Promise<DiscoveredM365Model[]> {
    // 1. Live picker captured during the most recent interactive web sign-in
    const capturedItems = this.authManager.consumeCapturedLivePickerItems();
    if (capturedItems && capturedItems.length > 0) {
      this.log?.(
        `[Models] Captured ${capturedItems.length} live picker item(s) from web sign-in: ${capturedItems
          .map((p) => `${p.id}("${p.title}"${p.disabled ? ", disabled" : ""})`)
          .join(", ")}`,
      );
      const mapped = M365CopilotClient.mapLivePickerItemsToModels(capturedItems);
      if (mapped.length > 0) {
        return mapped;
      }
    }

    let pickerItems: M365LivePickerItem[] = [];
    const webCookies = await this.authManager.getWebSessionCookies();
    const pickerToken = await this.authManager.getPickerDiscoveryToken();

    const browserUa =
      "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/134.0.0.0 Safari/537.36";

    // 2. Query RefreshNavPane using stored web cookies and/or M365Copilot.Read.All token
    const navEndpoints = [
      "https://copilot.cloud.microsoft/resources/app-shell-action",
      "https://m365.cloud.microsoft/resources/app-shell-action",
    ];

    const authVariants: Array<Record<string, string>> = [];
    if (pickerToken) {
      authVariants.push({ Authorization: `Bearer ${pickerToken}` });
    }
    if (webCookies) {
      authVariants.push({ Cookie: webCookies });
    }

    for (const authHdr of authVariants) {
      if (pickerItems.length > 0) break;
      for (const url of navEndpoints) {
        try {
          const res = await M365Transport.request(url, {
            method: "POST",
            headers: {
              ...authHdr,
              Accept: "application/json",
              "Content-Type": "application/json",
              Origin: new URL(url).origin,
              "User-Agent": browserUa,
            },
            body: JSON.stringify({ action: "RefreshNavPane" }),
            allowRedirects: false,
            timeoutMs: 12000,
          });

          if (!res.ok) continue;
          const text = await res.text();
          if (!text.trim().startsWith("{")) continue;
          const json = JSON.parse(text);
          const extracted = extractLivePickerItemsFromObject(json);
          if (extracted.items.length > 0) {
            pickerItems = extracted.items;
            break;
          }
        } catch {
          // try next endpoint
        }
      }
    }

    // 3. Fallback: SSR HTML bootstrap (`GET https://copilot.cloud.microsoft/chat/`) using stored web cookies
    if (pickerItems.length === 0 && webCookies) {
      try {
        const res = await M365Transport.request(
          "https://copilot.cloud.microsoft/chat/",
          {
            method: "GET",
            headers: {
              Cookie: webCookies,
              Accept: "text/html,application/xhtml+xml",
              "User-Agent": browserUa,
            },
            allowRedirects: false,
            timeoutMs: 12000,
          },
        );
        if (res.ok) {
          const html = await res.text();
          const extracted = extractLivePickerFromHtml(html);
          if (extracted.items.length > 0) {
            pickerItems = extracted.items;
          }
        }
      } catch {
        // ignore
      }
    }

    if (pickerItems.length > 0) {
      this.log?.(
        `[Models] Live M365 picker returned ${pickerItems.length} item(s): ${pickerItems
          .map((p) => `${p.id}("${p.title}"${p.disabled ? ", disabled" : ""})`)
          .join(", ")}`,
      );
      const mapped = M365CopilotClient.mapLivePickerItemsToModels(pickerItems);
      if (mapped.length > 0) {
        return mapped;
      }
    }

    return this.getInitialModels();
  }

  public static extractPickerItemsFromAppShell(
    root: any,
  ): M365LivePickerItem[] {
    return extractLivePickerItemsFromObject(root).items;
  }

  /**
   * Executes one streaming M365 Copilot turn with automatic token refresh on 401
   * and ChatHub -> StreamHub failover in `auto` transport mode.
   */
  public async streamTurn(
    options: M365TurnOptions,
    onChunk: (chunk: StreamChunk) => void,
    abortSignal?: AbortSignal,
  ): Promise<M365TurnResult> {
    let creds = await this.authManager.getActiveCredentials(false);
    if (!creds) {
      throw new Error(
        "Not signed in to Microsoft 365 Copilot. Run 'Microsoft 365 Copilot Bridge: Sign In with Microsoft 365 Account'.",
      );
    }

    const conversationId = options.conversationId || crypto.randomUUID();
    const sessionId = options.sessionId || crypto.randomUUID();
    const isFirstTurn = options.isFirstTurn ?? !options.conversationId;

    const promptText = M365CopilotClient.buildCollaborativeTurnPrompt({
      messages:
        !isFirstTurn &&
        options.deltaMessagesOnly &&
        options.deltaMessagesOnly.length > 0
          ? options.deltaMessagesOnly
          : options.messages,
      tools: isFirstTurn ? options.tools : undefined,
      isDeltaContinuation: Boolean(
        !isFirstTurn &&
          options.deltaMessagesOnly &&
          options.deltaMessagesOnly.length > 0,
      ),
      hasToolsActive: Boolean(options.tools && options.tools.length > 0),
    });

    // Collect images attached on the active turn(s)
    const sourceMessagesForImages =
      !isFirstTurn && options.deltaMessagesOnly
        ? options.deltaMessagesOnly
        : options.messages;
    const turnImages: ImageAttachment[] = [];
    for (const m of sourceMessagesForImages) {
      if (Array.isArray(m.images)) {
        turnImages.push(...m.images);
      }
    }

    const configuredMode = options.transportMode || "auto";
    const initialTransport: "chathub" | "streamhub" =
      options.model.preferredTransport === "streamhub"
        ? "streamhub"
        : configuredMode === "streamhub"
          ? "streamhub"
          : "chathub";

    const executeWithCreds = async (
      activeCreds: ActiveM365Credentials,
      transport: "chathub" | "streamhub",
      scenarioOverride?: { scenario: string; licenseType: string },
    ): Promise<M365TurnResult> => {
      const imageAnnotations =
        turnImages.length > 0
          ? await this.uploadImages(
              turnImages,
              conversationId,
              activeCreds.accessToken,
              abortSignal,
            )
          : [];

      return this.runSingleWebSocketTurn({
        creds: activeCreds,
        transport,
        model: options.model,
        promptText,
        imageAnnotations,
        conversationId,
        sessionId,
        isFirstTurn,
        temporaryChat: options.temporaryChat ?? true,
        workIqGrounded: options.workIqGrounded ?? false,
        accountTier: options.accountTier ?? "enterprise",
        hasTools: Boolean(options.tools && options.tools.length > 0),
        scenarioOverride,
        onChunk,
        abortSignal,
      });
    };

    try {
      return await executeWithCreds(creds, initialTransport);
    } catch (err: any) {
      if (abortSignal?.aborted) {
        throw err;
      }

      // 1. If WebSocket upgrade returned 401 Unauthorized, force-refresh token once and retry
      if (
        err instanceof M365WsUpgradeError &&
        err.statusCode === 401 &&
        creds.hasRefreshToken
      ) {
        const refreshed = await this.authManager.getActiveCredentials(true);
        if (refreshed) {
          creds = refreshed;
          return executeWithCreds(creds, initialTransport);
        }
      }

      // 2. If Paid Scenario failed with license error on a dual-scenario tone (`Claude_Sonnet`),
      // fall back automatically to Included Scenario (`OfficeWebIncludedCopilot`)
      const errCode = String((err as any)?.m365ErrorCode || "");
      if (
        errCode === "InvalidCopilotLicense" &&
        options.model.scenarioMode === "paid" &&
        options.model.tone === "Claude_Sonnet"
      ) {
        return executeWithCreds(creds, initialTransport, {
          scenario: "OfficeWebIncludedCopilot",
          licenseType: "Starter",
        });
      }

      // 3. In `auto` mode, if ChatHub failed with InputTokenLimitExceeded or handshake failure before emitting text,
      // automatically retry over StreamHub (`substrate.svc.cloud.microsoft`)
      if (
        configuredMode === "auto" &&
        initialTransport === "chathub" &&
        !(err as any)?.emittedAnyVisibleText &&
        (errCode === "InputTokenLimitExceeded" ||
          err instanceof M365WsUpgradeError)
      ) {
        return executeWithCreds(creds, "streamhub");
      }

      throw err;
    }
  }

  private async uploadImages(
    images: ImageAttachment[],
    conversationId: string,
    accessToken: string,
    abortSignal?: AbortSignal,
  ): Promise<Record<string, any>[]> {
    const annotations: Record<string, any>[] = [];
    for (let idx = 0; idx < Math.min(images.length, 6); idx++) {
      const img = images[idx];
      if (!img?.dataBase64) continue;
      const ext =
        img.mimeType.split("/")[1]?.replace(/[^a-z0-9]/gi, "") || "png";
      const fileName = img.name || `image-${idx + 1}.${ext}`;
      const dataUrl = `data:${img.mimeType || "image/png"};base64,${img.dataBase64}`;

      const form = new URLSearchParams();
      form.append("scenario", "UploadImage");
      form.append("conversationId", conversationId);
      form.append("FileBase64", dataUrl);
      form.append("optionsSets", "cwcgptvsan");
      form.append(
        "optionsSets",
        "flux_v3_gptv_enable_upload_multi_image_in_turn_wo_ch",
      );

      try {
        const res = await M365Transport.request(
          "https://substrate.office.com/m365Copilot/UploadFile",
          {
            method: "POST",
            headers: {
              Authorization: `Bearer ${accessToken}`,
              "Content-Type": "application/x-www-form-urlencoded",
              Origin: "https://m365.cloud.microsoft",
              Referer: "https://m365.cloud.microsoft/",
              "X-Scenario": "OfficeWebIncludedCopilot",
              "X-Variants": "feature.EnableImageSupportInUploadFile",
            },
            body: form.toString(),
            signal: abortSignal,
            timeoutMs: 25000,
          },
        );
        if (res.ok) {
          const body = await res.json<{ docId?: string }>();
          if (body?.docId) {
            annotations.push({
              id: body.docId,
              messageAnnotationType: "ImageFile",
              messageAnnotationMetadata: {
                "@type": "File",
                annotationType: "File",
                fileType: ext,
                fileName,
              },
            });
          }
        }
      } catch {
        // ignore individual image upload error
      }
    }
    return annotations;
  }

  private runSingleWebSocketTurn(params: {
    creds: ActiveM365Credentials;
    transport: "chathub" | "streamhub";
    model: DiscoveredM365Model;
    promptText: string;
    imageAnnotations: Record<string, any>[];
    conversationId: string;
    sessionId: string;
    isFirstTurn: boolean;
    temporaryChat: boolean;
    workIqGrounded: boolean;
    accountTier: M365AccountTier;
    hasTools: boolean;
    scenarioOverride?: { scenario: string; licenseType: string };
    onChunk: (chunk: StreamChunk) => void;
    abortSignal?: AbortSignal;
  }): Promise<M365TurnResult> {
    const {
      creds,
      transport,
      model,
      promptText,
      imageAnnotations,
      conversationId,
      sessionId,
      isFirstTurn,
      temporaryChat,
      workIqGrounded,
      accountTier,
      hasTools,
      scenarioOverride,
      onChunk,
      abortSignal,
    } = params;

    const isStreamHub = transport === "streamhub";
    const requestId = crypto.randomUUID();
    const isEdu = accountTier === "edu" ? "true" : "false";

    const scenarioPair = scenarioOverride
      ? scenarioOverride
      : isStreamHub && model.tone !== "Claude_Auto"
        ? {
            scenario: workIqGrounded ? "officeweb" : "OfficeWebPaidCopilot",
            licenseType: "Premium",
          }
        : model.scenarioMode === "paid"
          ? { scenario: "OfficeWebPaidCopilot", licenseType: "Premium" }
          : { scenario: "OfficeWebIncludedCopilot", licenseType: "Starter" };

    let wsUrl: string;
    let wsHeaders: Record<string, string>;

    if (isStreamHub) {
      const q = new URLSearchParams({
        chatsessionid: requestId,
        XRoutingParameterSessionKey: creds.oid,
        clientrequestid: requestId,
        "X-SessionId": sessionId,
      });
      if (temporaryChat) q.set("disableMemory", "1");
      q.set("access_token", creds.accessToken);
      q.set("variants", STREAMHUB_VARIANTS);
      q.set("source", "officeweb");
      q.set("product", "Office");
      q.set("agentHost", "Bizchat.FullScreen");
      q.set("licenseType", scenarioPair.licenseType);
      q.set("isEdu", isEdu);
      q.set("agent", accountTier === "individual" ? "web" : "work");
      q.set("scenario", scenarioPair.scenario);

      wsUrl = `wss://substrate.svc.cloud.microsoft/m365Copilot/StreamHub/${creds.oid}@${creds.tid}?${q.toString()}`;
      wsHeaders = {
        Origin: "https://copilot.cloud.microsoft",
        "User-Agent":
          "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/134.0.0.0 Safari/537.36",
        "Accept-Language": "en-US,en;q=0.9",
        "Cache-Control": "no-cache",
        Pragma: "no-cache",
      };
    } else {
      const q = new URLSearchParams({
        chatsessionid: requestId,
        clientrequestid: requestId,
        "X-SessionId": sessionId,
        ConversationId: conversationId,
        access_token: creds.accessToken,
        variants: CHATHUB_VARIANTS,
        source: '"officeweb"',
        product: "Office",
        agentHost: "Bizchat.FullScreen",
        licenseType: scenarioPair.licenseType,
        agent: "web",
        scenario: scenarioPair.scenario,
      });
      if (temporaryChat) q.set("disableMemory", "1");

      wsUrl = `wss://substrate.office.com/m365Copilot/Chathub/${creds.oid}@${creds.tid}?${q.toString()}`;
      wsHeaders = {
        Origin: "https://m365.cloud.microsoft",
        "User-Agent":
          "Mozilla/5.0 (Windows NT 10.0; Win64; x64; rv:136.0) Gecko/20100101 Firefox/136.0",
        "Accept-Language": "en-US,en;q=0.9",
        "Cache-Control": "no-cache",
        Pragma: "no-cache",
        "X-RoutingParameter-SessionKey": conversationId,
      };
    }

    return new Promise<M365TurnResult>((resolve, reject) => {
      const composer = new M365TurnComposer();
      const thoughtMap = new Map<string, string>();
      const streamedThoughtMap = new Map<string, string>();
      const answerMsgIds = new Set<string>();

      let streamedTextSoFar = "";
      let handshakeDone = false;
      let finished = false;
      let cancelledByCaller = false;
      let sawDisengaged = false;
      let serverOutcome: {
        value: string;
        errorCode?: string;
        message?: string;
      } | null = null;

      let emittedAnyVisibleText = false;
      const streamFilter = hasTools
        ? M365CopilotClient.createToolTagStreamFilter((cleanDelta) => {
            if (!cleanDelta) return;
            emittedAnyVisibleText = true;
            onChunk({ type: "token", content: cleanDelta });
          })
        : {
            push(chunk: string) {
              if (!chunk) return;
              emittedAnyVisibleText = true;
              onChunk({ type: "token", content: chunk });
            },
            flush() {},
          };

      let idleTimer: NodeJS.Timeout | undefined;
      let endGraceTimer: NodeJS.Timeout | undefined;

      const ws = M365Transport.createWebSocket(wsUrl, wsHeaders);

      const resetIdleTimer = () => {
        if (finished || cancelledByCaller) return;
        if (idleTimer) clearTimeout(idleTimer);
        idleTimer = setTimeout(() => {
          finishWithError(
            new Error("Microsoft 365 Copilot stream timed out (120s idle)."),
          );
          ws.terminate();
        }, 120_000);
        idleTimer.unref?.();
      };

      const cleanupTimers = () => {
        if (idleTimer) clearTimeout(idleTimer);
        if (endGraceTimer) clearTimeout(endGraceTimer);
        abortSignal?.removeEventListener("abort", onAbort);
      };

      const advanceComposedText = () => {
        const next = composer.currentText;
        if (
          next.length > streamedTextSoFar.length &&
          next.startsWith(streamedTextSoFar)
        ) {
          const suffix = next.slice(streamedTextSoFar.length);
          streamedTextSoFar = next;
          streamFilter.push(suffix);
        } else if (next.length > streamedTextSoFar.length) {
          streamedTextSoFar = next;
        }
      };

      const emitThoughtSnapshot = (msgId: string, fullThought: string) => {
        const prev = thoughtMap.get(msgId) ?? "";
        if (fullThought.length <= prev.length) return;
        thoughtMap.set(msgId, fullThought);
        const alreadySent = streamedThoughtMap.get(msgId);
        if (alreadySent === undefined) {
          const prefix = streamedThoughtMap.size > 0 ? "\n\n" : "";
          streamedThoughtMap.set(msgId, fullThought);
          onChunk({ type: "thinking", content: prefix + fullThought });
        } else if (fullThought.startsWith(alreadySent)) {
          const delta = fullThought.slice(alreadySent.length);
          streamedThoughtMap.set(msgId, fullThought);
          if (delta) {
            onChunk({ type: "thinking", content: delta });
          }
        }
      };

      const finishWithError = (err: Error) => {
        if (finished) return;
        finished = true;
        cleanupTimers();
        (err as any).emittedAnyVisibleText = emittedAnyVisibleText;
        try {
          ws.close();
        } catch {
          // ignore
        }
        reject(err);
      };

      const finishTurn = () => {
        if (finished) return;
        finished = true;
        cleanupTimers();

        const settled = composer.settledText;
        if (
          settled.length > streamedTextSoFar.length &&
          settled.startsWith(streamedTextSoFar)
        ) {
          streamFilter.push(settled.slice(streamedTextSoFar.length));
          streamedTextSoFar = settled;
        }
        streamFilter.flush();

        try {
          ws.close();
        } catch {
          // ignore
        }

        // Check structured error outcomes when no answer text was generated
        if (!settled.trim() && serverOutcome && serverOutcome.value !== "Success") {
          const code = serverOutcome.errorCode || serverOutcome.value;
          const detail = serverOutcome.message || "";
          const err = new Error(
            M365CopilotClient.formatOutcomeErrorMessage(
              model,
              code,
              detail,
            ),
          );
          (err as any).m365ErrorCode = code;
          (err as any).emittedAnyVisibleText = emittedAnyVisibleText;
          reject(err);
          return;
        }

        if (!settled.trim() && sawDisengaged) {
          const err = new Error(
            "Microsoft 365 Copilot safety filter (Disengaged) declined this prompt. Try rephrasing or starting a fresh chat session.",
          );
          (err as any).m365ErrorCode = "Disengaged";
          reject(err);
          return;
        }

        const parsedToolCalls = hasTools
          ? M365CopilotClient.parseToolCalls(settled)
          : [];

        for (const tc of parsedToolCalls) {
          onChunk({ type: "tool_call", content: "", toolCall: tc });
        }
        onChunk({ type: "done", content: "" });

        resolve({
          conversationId,
          sessionId,
          fullText: settled,
          toolCalls: parsedToolCalls,
        });
      };

      const sendStreamHubClientItem = (item: Record<string, any>) => {
        ws.send(
          JSON.stringify({
            invocationId: "0",
            item: { ...item, noteId: crypto.randomUUID() },
            type: 2,
          }) + RS,
        );
      };

      const onAbort = () => {
        if (finished || cancelledByCaller) return;
        cancelledByCaller = true;
        if (handshakeDone) {
          try {
            if (isStreamHub) {
              sendStreamHubClientItem({
                type: "stop",
                topicId: `/conversations/${conversationId}`,
                turnId: requestId,
                requestId,
                reason: "ClientRequested",
              });
            } else {
              ws.send(
                JSON.stringify({
                  arguments: [{}],
                  invocationId: "1",
                  target: "stop",
                  type: 1,
                }) + RS,
              );
            }
          } catch {
            // ignore
          }
        }
        const abortErr = new Error("The operation was aborted.");
        abortErr.name = "AbortError";
        finishWithError(abortErr);
      };

      if (abortSignal) {
        if (abortSignal.aborted) {
          queueMicrotask(onAbort);
          return;
        }
        abortSignal.addEventListener("abort", onAbort, { once: true });
      }

      resetIdleTimer();

      ws.on("open", () => {
        if (finished || cancelledByCaller) return;
        ws.send(JSON.stringify({ protocol: "json", version: 1 }) + RS);
      });

      ws.on("error", (err: Error) => {
        finishWithError(err);
      });

      ws.on("close", () => {
        if (!handshakeDone) {
          finishWithError(
            new Error("Microsoft 365 Copilot WebSocket closed before handshake."),
          );
        } else {
          finishTurn();
        }
      });

      const sendChatInvocation = () => {
        const tz =
          Intl.DateTimeFormat().resolvedOptions().timeZone || "UTC";
        const tzOffsetHours = -Math.round(new Date().getTimezoneOffset() / 60);

        const optionsSets = hasTools ? [] : [...CODE_INTERPRETER_OPTIONS_SETS];
        const plugins = workIqGrounded || !hasTools
          ? [{ Id: "BingWebSearch", Source: "BuiltIn" }]
          : [];

        const baseMessage: Record<string, any> = {
          author: "user",
          inputMethod: "Keyboard",
          text: promptText,
          entityAnnotationTypes: [
            "People",
            "File",
            "Event",
            "Email",
            "TeamsMessage",
          ],
          requestId,
          locationInfo: {
            timeZoneOffset: tzOffsetHours,
            timeZone: tz,
          },
          locale: "en-US",
          messageType: "Chat",
          experienceType: "Default",
          adaptiveCards: [],
          clientPreferences: {},
          ...(imageAnnotations.length > 0
            ? { messageAnnotations: imageAnnotations }
            : {}),
        };

        if (isStreamHub) {
          const topicId = `/conversations/${conversationId}`;
          const clientInfo = {
            clientPlatform: "ccmcopilot-web",
            clientAppName: "Office",
            clientEntrypoint: "ccmcopilot-officeweb",
            clientSessionId: sessionId,
            ProductCategory: "Chat",
            clientAppType: "Web",
            productEntryPoint: "ChatPanel",
            deviceOS: "Windows",
            deviceType: "Desktop",
            clientPlatformVersion: "10",
          };
          const {
            entityAnnotationTypes: _ea,
            experienceType: _et,
            ...cleanMsg
          } = baseMessage;

          const chatStreamRequest: Record<string, any> = {
            source: "officeweb",
            optionsSets,
            streamingMode: "ConciseV2",
            options: {},
            extraExtensionParameters: {},
            allowedMessageTypes: ALLOWED_MESSAGE_TYPES,
            sliceIds: [],
            threadLevelGptId: {},
            conversationId,
            requestId,
            traceId: requestId,
            isStartOfSession: isFirstTurn,
            clientInfo,
            message: { ...cleanMsg, locale: "en-us", clientInfo },
            ...(workIqGrounded
              ? {
                  gpts: [
                    {
                      id: "bizchat-as-gpt-scenario",
                      source: "BuiltInAgents",
                    },
                  ],
                }
              : {}),
            plugins,
            tone: model.tone,
            disconnectBehavior: "continue",
          };

          const pingFrame = JSON.stringify({ type: 6 }) + RS;
          const openStreamFrame =
            JSON.stringify({
              arguments: [],
              invocationId: "1",
              streamIds: ["0"],
              target: "stream",
              type: 4,
            }) + RS;
          ws.send(pingFrame + openStreamFrame);
          sendStreamHubClientItem({
            type: "subscribe",
            topicId,
            action: "create",
          });
          sendStreamHubClientItem({
            type: "chat_request",
            topicId,
            chatStreamRequest,
          });
          return;
        }

        const nowIso = new Date().toISOString();
        const chatFrame = {
          arguments: [
            {
              source: "officeweb",
              clientCorrelationId: requestId,
              sessionId,
              optionsSets,
              streamingMode: "ConciseWithPadding",
              spokenTextMode: "None",
              options: {},
              extraExtensionParameters: {},
              allowedMessageTypes: ALLOWED_MESSAGE_TYPES,
              sliceIds: [],
              threadLevelGptId: {},
              traceId: requestId,
              isStartOfSession: isFirstTurn,
              clientInfo: {
                clientPlatform: "mcmcopilot-web",
                clientAppName: "Office",
                clientEntrypoint: "mcmcopilot-officeweb",
                clientSessionId: sessionId,
                clientAppType: "Web",
                deviceOS: "Windows",
                deviceType: "Desktop",
              },
              message: baseMessage,
              plugins,
              isSbsSupported: true,
              tone: model.tone,
              renderReferencesBehindEOS: true,
              disconnectBehavior: "continue",
            },
          ],
          invocationId: "0",
          target: "chat",
          type: 4,
        };

        const metricsFrame = {
          arguments: [
            {
              Timestamps: {
                ConnectionStart: nowIso,
                UserInputStart: nowIso,
                ConnectionEstablished: nowIso,
                UserInputSubmit: nowIso,
              },
            },
          ],
          target: "Metrics",
          type: 1,
        };

        ws.send(
          JSON.stringify(chatFrame) + RS + JSON.stringify(metricsFrame) + RS,
        );
      };

      const handleUpdatePayload = (arg: any) => {
        if (!arg || typeof arg !== "object") return;

        // 1. ChatHub incremental delta (`writeAtCursor`)
        if (typeof arg.writeAtCursor === "string") {
          composer.applyDelta(arg.writeAtCursor);
          advanceComposedText();
          return;
        }

        // 2. StreamHub incremental delta (`w`)
        if (isStreamHub && typeof arg.w === "string") {
          composer.applyDelta(arg.w);
          advanceComposedText();
          return;
        }

        // 3. Cursor + Messages snapshot
        if (Array.isArray(arg.messages)) {
          const cursorId = extractCursorMessageId(arg.cursor?.j);
          if (cursorId) {
            composer.setCursor(cursorId);
          }

          for (const m of arg.messages) {
            if (!m || typeof m !== "object") continue;

            if (m.author === "bot") {
              if (m.messageType === "Disengaged") {
                sawDisengaged = true;
              }
              if (
                m.contentOrigin === "ChainOfThoughtSummary" &&
                typeof m.text === "string"
              ) {
                emitThoughtSnapshot(String(m.messageId || "cot"), m.text);
              }
            }

            if (m.author !== "bot" || m.messageType) {
              continue;
            }

            if (typeof m.messageId === "string") {
              answerMsgIds.add(m.messageId);
            }

            const snapText =
              cursorId && m.messageId === cursorId
                ? extractCursorBaseText(m, arg.cursor?.j)
                : typeof m.text === "string"
                  ? m.text
                  : undefined;

            if (typeof snapText !== "string") continue;

            if (isStreamHub && cursorId && m.messageId === cursorId) {
              composer.restartStreamHubMessage(cursorId, snapText);
              advanceComposedText();
            } else if (snapText) {
              composer.applySnapshot(m.messageId, snapText);
              advanceComposedText();
            }
          }
        }

        // 4. StreamHub adaptiveCard final patches
        if (isStreamHub && Array.isArray(arg.patches)) {
          for (const p of arg.patches) {
            if (p?.op !== "replace" || typeof p?.path !== "string") continue;
            const wholeCard = /^\/([^/]+)\/adaptiveCards$/.exec(p.path);
            if (wholeCard && answerMsgIds.has(wholeCard[1])) {
              const txt = p.value?.[0]?.body?.[0]?.text;
              if (typeof txt === "string" && txt.length > 0) {
                composer.applySnapshot(wholeCard[1], txt);
                advanceComposedText();
              }
              continue;
            }
            const textPatch =
              /^\/([^/]+)\/adaptiveCards\/0\/body\/0\/text$/.exec(p.path);
            if (
              textPatch &&
              answerMsgIds.has(textPatch[1]) &&
              typeof p.value === "string" &&
              p.value.length > 0
            ) {
              composer.applySnapshot(textPatch[1], p.value);
              advanceComposedText();
            }
          }
        }
      };

      ws.on("message", (rawMessage: string) => {
        if (finished) return;
        resetIdleTimer();

        const frames = rawMessage.split(RS).filter((f) => f.length > 0);
        for (const frameStr of frames) {
          if (finished) break;
          let frame: any;
          try {
            frame = JSON.parse(frameStr);
          } catch {
            if (!handshakeDone) {
              handshakeDone = true;
              sendChatInvocation();
            }
            continue;
          }

          if (!handshakeDone) {
            if (frame?.error) {
              finishWithError(
                new Error(
                  `Microsoft 365 Copilot SignalR handshake failed: ${frame.error}`,
                ),
              );
              return;
            }
            handshakeDone = true;
            sendChatInvocation();
            continue;
          }

          // SignalR Ping -> Pong
          if (frame?.type === 6) {
            ws.send(JSON.stringify({ type: 6 }) + RS);
            continue;
          }

          // SignalR Close
          if (frame?.type === 7) {
            if (frame.error) {
              finishWithError(
                new Error(`M365 Copilot closed connection: ${frame.error}`),
              );
            } else {
              finishTurn();
            }
            return;
          }

          // SignalR Completion
          if (frame?.type === 3) {
            if (frame.error) {
              const err = new Error(
                `M365 Copilot invocation failed: ${frame.error}`,
              );
              (err as any).m365ErrorCode = "InvalidToneOrInvocation";
              finishWithError(err);
            } else {
              finishTurn();
            }
            return;
          }

          // StreamHub server items (`type: 2`)
          if (isStreamHub && frame?.type === 2) {
            const item = frame.item;
            if (!item || typeof item !== "object") continue;
            const normReq = requestId.replace(/-/g, "").toLowerCase();
            if (
              typeof item.requestId === "string" &&
              item.requestId.replace(/-/g, "").toLowerCase() !== normReq
            ) {
              // Skip replayed items from earlier turns on resumed conversation
              continue;
            }

            if (item.type === "message_part" && item.argument) {
              if (
                Array.isArray(item.argument.messages) &&
                item.argument.messages.some(
                  (m: any) => m?.messageType === "EndOfRequest",
                ) &&
                !endGraceTimer
              ) {
                endGraceTimer = setTimeout(() => finishTurn(), 4000);
                endGraceTimer.unref?.();
              }
              handleUpdatePayload(item.argument);
              continue;
            }

            if (item.type === "request_end") {
              const out = item.outcome;
              if (out && typeof out.category === "string") {
                serverOutcome = {
                  value: out.category,
                  errorCode: out.errorCode || out.code,
                  message: out.message,
                };
              }
              finishTurn();
              return;
            }

            if (item.type === "error") {
              serverOutcome = {
                value: item.errorCategory || "InternalError",
                errorCode: item.errorCode,
                message: item.message || item.detail,
              };
              finishTurn();
              return;
            }
            continue;
          }

          // ChatHub final stream item (`type: 2`)
          if (!isStreamHub && frame?.type === 2) {
            const item = frame.item;
            if (item && typeof item === "object") {
              if (typeof item.result?.value === "string") {
                serverOutcome = {
                  value: item.result.value,
                  errorCode: item.result.errorCode,
                  message: item.result.message,
                };
              }
              if (Array.isArray(item.messages)) {
                for (const m of item.messages) {
                  if (m?.author !== "bot") continue;
                  if (m.messageType === "Disengaged") sawDisengaged = true;
                  if (
                    m.contentOrigin === "ChainOfThoughtSummary" &&
                    typeof m.text === "string"
                  ) {
                    emitThoughtSnapshot(String(m.messageId || "cot"), m.text);
                  }
                  if (!m.messageType && typeof m.text === "string" && m.text) {
                    composer.applySnapshot(m.messageId, m.text);
                  }
                }
              }
            }
            finishTurn();
            return;
          }

          // ChatHub incremental update (`type: 1`, `target: "update"`)
          if (
            frame?.type === 1 &&
            frame?.target === "update" &&
            Array.isArray(frame.arguments)
          ) {
            for (const arg of frame.arguments) {
              handleUpdatePayload(arg);
            }
          }
        }
      });
    });
  }

  public static formatOutcomeErrorMessage(
    model: DiscoveredM365Model,
    code: string,
    detail: string,
  ): string {
    if (code === "ClaudeUnavailableForLicense") {
      return `Model '${model.name}' is not enabled on your Microsoft 365 license/tenant (${code}). Switch to a GPT model (such as GPT-5.6 or Auto) or ask your M365 admin to enable Anthropic models.`;
    }
    if (
      code === "PremiumModelUnavailableForLicense" ||
      code === "InvalidCopilotLicense"
    ) {
      return `Model '${model.name}' requires a Microsoft 365 Copilot Premium add-on license (${code}). Switch to an included model such as 'GPT-5.6 Quick Response', 'GPT-5.5', or 'Auto (M365 Copilot)'.`;
    }
    if (code === "PerUserThrottled" || code === "Throttled") {
      return `Microsoft 365 Copilot rate-limited this account (${code}). Wait a moment before sending the next request.`;
    }
    if (code === "OutOfCredits" || code === "ReasoningTurnExhausted") {
      return `Priority-access / reasoning allowance reached for '${model.name}' (${code}). Switch to 'Claude Auto', 'Claude Opus 4.8', 'Claude Sonnet 4.6', or 'GPT-5.5'.`;
    }
    return `Microsoft 365 Copilot returned ${code}${detail ? `: ${detail}` : ""}`;
  }

  /**
   * Formats conversation history and available VS Code tools using collaborative
   * developer-relay phrasing (avoiding adversarial `[SYSTEM OVERRIDE]` patterns that
   * trigger Microsoft 365 Copilot's `Disengaged` classifier).
   */
  public static buildCollaborativeTurnPrompt(params: {
    messages: ChatMessage[];
    tools?: ToolDefinition[];
    isDeltaContinuation: boolean;
    hasToolsActive: boolean;
  }): string {
    const { messages, tools, isDeltaContinuation, hasToolsActive } = params;
    const sections: string[] = [];

    if (!isDeltaContinuation && tools && tools.length > 0) {
      const compactTools = tools.map((t) => ({
        name: t.name,
        description: (t.description || "").slice(0, 320),
        parameters: t.inputSchema || { type: "object", properties: {} },
      }));

      sections.push(
        [
          "We are collaborating inside Visual Studio Code on a software engineering task.",
          "I can execute local workspace tools on your behalf and return their exact outputs in my next message.",
          "Available local tools (JSON schema):",
          "```json",
          JSON.stringify(compactTools),
          "```",
          "When you need one or more local tools executed before answering:",
          '1. Emit each tool request wrapped strictly inside `<tool_call>{"name":"<tool_name>","arguments":{...}}</tool_call>` tags with valid JSON arguments matching the schema.',
          "2. Stop immediately after the closing `</tool_call>` tag and wait for my tool output — never fabricate or guess tool outputs.",
          "3. Once you have enough information and no further tool calls are needed, respond normally in Markdown without `<tool_call>` tags.",
        ].join("\n"),
      );
    }

    const systemNotes: string[] = [];
    const transcriptParts: string[] = [];

    for (const msg of messages) {
      if (msg.role === "system") {
        if (msg.content && msg.content.trim()) {
          systemNotes.push(msg.content.trim());
        }
        continue;
      }

      if (msg.role === "user") {
        if (msg.content && msg.content.trim()) {
          transcriptParts.push(
            messages.length === 1
              ? msg.content.trim()
              : `User:\n${msg.content.trim()}`,
          );
        }
        continue;
      }

      if (msg.role === "assistant") {
        const parts: string[] = [];
        if (msg.content && msg.content.trim()) {
          parts.push(msg.content.trim());
        }
        if (Array.isArray(msg.toolCalls) && msg.toolCalls.length > 0) {
          for (const tc of msg.toolCalls) {
            parts.push(
              `<tool_call>${JSON.stringify({ name: tc.name, arguments: tc.arguments })}</tool_call>`,
            );
          }
        }
        if (parts.length > 0) {
          transcriptParts.push(`Assistant:\n${parts.join("\n")}`);
        }
        continue;
      }

      if (msg.role === "tool") {
        const label = msg.name || "tool";
        let toolText = (msg.content || "").trim();
        if (!isDeltaContinuation && toolText.length > 32000) {
          toolText =
            toolText.slice(0, 24000) +
            `\n...[${toolText.length - 28000} chars trimmed for context safety]...\n` +
            toolText.slice(-4000);
        }
        transcriptParts.push(
          `Tool output (${label}${msg.toolCallId ? `, id=${msg.toolCallId}` : ""}):\n\`\`\`text\n${toolText}\n\`\`\``,
        );
      }
    }

    if (!isDeltaContinuation && systemNotes.length > 0) {
      const combinedSys = systemNotes.join("\n\n");
      // Keep workspace context concise so we don't waste context budget
      const cappedSys =
        combinedSys.length > 24000
          ? combinedSys.slice(0, 24000) + "\n...[truncated context]"
          : combinedSys;
      sections.push(`Workspace & task context:\n${cappedSys}`);
    }

    if (transcriptParts.length > 0) {
      sections.push(transcriptParts.join("\n\n"));
    }

    if (isDeltaContinuation && hasToolsActive) {
      sections.push(
        "Continue from the tool outputs above. If another tool call is needed, emit `<tool_call>{\"name\":\"...\",\"arguments\":{...}}</tool_call>` and wait; otherwise provide the final response.",
      );
    }

    return sections.join("\n\n---\n\n").trim() || "Hello";
  }

  /**
   * Repairs unescaped literal newlines inside JSON string values emitted by LLMs.
   */
  public static repairJsonStringLiterals(raw: string): string {
    let out = "";
    let inString = false;
    let escaped = false;
    for (let i = 0; i < raw.length; i++) {
      const ch = raw[i];
      if (inString) {
        if (escaped) {
          out += ch;
          escaped = false;
        } else if (ch === "\\") {
          out += ch;
          escaped = true;
        } else if (ch === '"') {
          out += ch;
          inString = false;
        } else if (ch === "\n") {
          out += "\\n";
        } else if (ch === "\r") {
          out += "\\r";
        } else if (ch === "\t") {
          out += "\\t";
        } else {
          out += ch;
        }
      } else {
        if (ch === '"') {
          inString = true;
        }
        out += ch;
      }
    }
    return out;
  }

  /**
   * Parses `<tool_call>...</tool_call>`, ```` ```tool_call ... ``` ````, and Claude `<invoke>` blocks
   * while ignoring non-tool bookkeeping snippets like `{"confidence": 0.9}`.
   */
  public static parseToolCalls(rawText: string): ParsedToolCall[] {
    if (!rawText) return [];
    const calls: ParsedToolCall[] = [];
    const seen = new Set<string>();
    let idx = 0;

    const pushCandidate = (item: any) => {
      if (!item || typeof item !== "object") return;
      const fnName =
        typeof item.name === "string"
          ? item.name
          : typeof item.tool === "string"
            ? item.tool
            : typeof item.function?.name === "string"
              ? item.function.name
              : undefined;
      if (!fnName) return;

      const rawArgs =
        item.arguments ??
        item.input ??
        item.parameters ??
        item.function?.arguments ??
        {};
      let argsObj: Record<string, any> = {};
      if (typeof rawArgs === "string") {
        try {
          const p = JSON.parse(
            M365CopilotClient.repairJsonStringLiterals(rawArgs),
          );
          if (p && typeof p === "object") argsObj = p;
        } catch {
          argsObj = {};
        }
      } else if (rawArgs && typeof rawArgs === "object") {
        argsObj = rawArgs;
      }

      const key = `${fnName}::${JSON.stringify(argsObj)}`;
      if (seen.has(key)) return;
      seen.add(key);

      calls.push({
        id: item.id || `call_${Date.now()}_${idx++}`,
        name: fnName,
        arguments: argsObj,
      });
    };

    // 1. <tool_call>...</tool_call>
    const tagRe =
      /<(?:tool_call|function_call)>([\s\S]*?)<\/(?:tool_call|function_call)>/gi;
    let tm: RegExpExecArray | null;
    while ((tm = tagRe.exec(rawText)) !== null) {
      const inner = tm[1]
        .replace(/^```(?:json)?\s*/i, "")
        .replace(/\s*```$/i, "")
        .trim();
      if (!inner) continue;
      for (const candidate of [
        inner,
        M365CopilotClient.repairJsonStringLiterals(inner),
      ]) {
        try {
          const parsed = JSON.parse(candidate);
          if (Array.isArray(parsed)) {
            parsed.forEach(pushCandidate);
          } else {
            pushCandidate(parsed);
          }
          break;
        } catch {
          // continue
        }
      }
    }

    // 2. ```tool_call ... ``` fences
    const fenceRe = /```tool_call\s*\r?\n([\s\S]*?)\r?\n\s*```/gi;
    let fm: RegExpExecArray | null;
    while ((fm = fenceRe.exec(rawText)) !== null) {
      const inner = fm[1].trim();
      for (const candidate of [
        inner,
        M365CopilotClient.repairJsonStringLiterals(inner),
      ]) {
        try {
          pushCandidate(JSON.parse(candidate));
          break;
        } catch {
          // ignore
        }
      }
    }

    // 3. Anthropic XML <invoke name="..."><parameter name="...">...</parameter></invoke>
    const invokeRe =
      /<(?:antml:)?invoke\s+name=["']([^"']+)["'][^>]*>([\s\S]*?)<\/(?:antml:)?invoke>/gi;
    let im: RegExpExecArray | null;
    while ((im = invokeRe.exec(rawText)) !== null) {
      const fnName = im[1].trim();
      const body = im[2] || "";
      if (!fnName) continue;
      const argsObj: Record<string, any> = {};
      const paramRe =
        /<(?:antml:)?parameter\s+name=["']([^"']+)["'][^>]*>([\s\S]*?)<\/(?:antml:)?parameter>/gi;
      let pm: RegExpExecArray | null;
      while ((pm = paramRe.exec(body)) !== null) {
        const pKey = pm[1].trim();
        const rawVal = pm[2];
        const trimmed = rawVal.trim();
        if (
          (trimmed.startsWith("{") && trimmed.endsWith("}")) ||
          (trimmed.startsWith("[") && trimmed.endsWith("]")) ||
          trimmed === "true" ||
          trimmed === "false" ||
          /^-?\d+(?:\.\d+)?$/.test(trimmed)
        ) {
          try {
            argsObj[pKey] = JSON.parse(trimmed);
            continue;
          } catch {
            // keep string
          }
        }
        const unpadded = rawVal.replace(/^\r?\n/, "").replace(/\r?\n$/, "");
        argsObj[pKey] = !unpadded.includes("\n") ? unpadded.trim() : unpadded;
      }
      pushCandidate({ name: fnName, arguments: argsObj });
    }

    return calls;
  }

  public static stripToolCallsAndArtifacts(text: string): string {
    if (!text) return "";
    let cleaned = text.replace(/\{\s*"confidence"\s*:\s*-?[0-9.]+\s*\}/g, "");
    const firstTag =
      /<(?:tool_call|function_call|(?:antml:)?function_calls|(?:antml:)?invoke\b)[^>]*>|```tool_call/i.exec(
        cleaned,
      );
    if (firstTag && firstTag.index !== undefined) {
      cleaned = cleaned.slice(0, firstTag.index);
    }
    return cleaned.trim();
  }

  public static createToolTagStreamFilter(
    onCleanToken: (text: string) => void,
  ): { push: (chunk: string) => void; flush: () => void } {
    let suppressed = false;
    let emittedAny = false;
    let buf = "";
    const openRe =
      /<(?:tool_call|function_call|(?:antml:)?function_calls|(?:antml:)?invoke\b)|```tool_call/i;

    return {
      push(chunk: string) {
        if (suppressed || !chunk) return;
        buf += chunk;
        const m = openRe.exec(buf);
        if (m && m.index !== undefined) {
          const before = buf.slice(0, m.index);
          if (before && (emittedAny || before.trim().length > 0)) {
            const out = emittedAny ? before : before.replace(/^\s+/, "");
            if (out) {
              emittedAny = true;
              onCleanToken(out);
            }
          }
          buf = "";
          suppressed = true;
          return;
        }

        if (!emittedAny && !buf.trim()) {
          if (buf.length > 64) buf = buf.slice(-24);
          return;
        }

        const safeLen = Math.max(0, buf.length - 24);
        if (safeLen > 0) {
          const part = buf.slice(0, safeLen);
          if (emittedAny || part.trim().length > 0) {
            const out = emittedAny ? part : part.replace(/^\s+/, "");
            if (out) {
              emittedAny = true;
              onCleanToken(out);
            }
          }
          buf = buf.slice(safeLen);
        }
      },
      flush() {
        if (!suppressed && buf) {
          const cleaned = buf.replace(
            /\{\s*"confidence"\s*:\s*-?[0-9.]+\s*\}/g,
            "",
          );
          if (emittedAny || cleaned.trim().length > 0) {
            const out = emittedAny ? cleaned : cleaned.replace(/^\s+/, "");
            if (out) {
              emittedAny = true;
              onCleanToken(out);
            }
          }
          buf = "";
        }
      },
    };
  }
}
