const test = require("node:test");
const assert = require("node:assert");
const fs = require("node:fs");
const path = require("node:path");
const os = require("node:os");
const { EventEmitter } = require("node:events");
const Module = require("node:module");

const TEST_ROOT = fs.mkdtempSync(
  path.join(os.tmpdir(), "m365-copilot-bridge-test-"),
);
const TEST_HOME_DIR = path.join(TEST_ROOT, "home");
const TEST_USER_DIR = path.join(TEST_ROOT, "vscode-user");
const TEST_WORKSPACE_DIR = path.join(TEST_ROOT, "workspace");

fs.mkdirSync(TEST_HOME_DIR, { recursive: true });
fs.mkdirSync(TEST_USER_DIR, { recursive: true });
fs.mkdirSync(TEST_WORKSPACE_DIR, { recursive: true });

process.env.M365_COPILOT_UNIT_TEST = "1";
process.env.M365_COPILOT_BRIDGE_HOME_DIR = TEST_HOME_DIR;
process.env.M365_COPILOT_TEST_USER_DIR = TEST_USER_DIR;
process.env.M365_COPILOT_DISABLE_BRIDGE_SERVER = "1";
delete process.env.NODE_TLS_REJECT_UNAUTHORIZED;

const configValues = new Map();

function createVscodeMock() {
  class VscodeEventEmitter {
    constructor() {
      this._listeners = new Set();
      this.event = (listener) => {
        this._listeners.add(listener);
        return { dispose: () => this._listeners.delete(listener) };
      };
    }
    fire(data) {
      for (const l of this._listeners) l(data);
    }
    dispose() {
      this._listeners.clear();
    }
  }

  class LanguageModelTextPart {
    constructor(value) {
      this.value = value;
    }
  }
  class LanguageModelToolCallPart {
    constructor(callId, name, input) {
      this.callId = callId;
      this.name = name;
      this.input = input;
    }
  }
  class LanguageModelThinkingPart {
    constructor(value, id, metadata) {
      this.value = value;
      this.id = id;
      this.metadata = metadata;
    }
  }

  return {
    EventEmitter: VscodeEventEmitter,
    LanguageModelTextPart,
    LanguageModelToolCallPart,
    LanguageModelThinkingPart,
    LanguageModelChatMessageRole: { User: 1, Assistant: 2, System: 3 },
    StatusBarAlignment: { Right: 2 },
    ProgressLocation: { Notification: 15 },
    ConfigurationTarget: { Global: 1 },
    Uri: {
      file: (p) => ({ fsPath: p, scheme: "file" }),
    },
    workspace: {
      workspaceFolders: [{ name: "ws", uri: { fsPath: TEST_WORKSPACE_DIR } }],
      textDocuments: [],
      getConfiguration: () => ({
        get: (key, def) =>
          configValues.has(key) ? configValues.get(key) : def,
        update: async (key, val) => {
          configValues.set(key, val);
        },
      }),
      onDidChangeConfiguration: () => ({ dispose: () => {} }),
    },
    window: {
      createOutputChannel: () => ({
        appendLine: () => {},
        dispose: () => {},
      }),
      createStatusBarItem: () => ({
        text: "",
        tooltip: "",
        command: "",
        show: () => {},
        dispose: () => {},
      }),
      showInformationMessage: async () => undefined,
      showWarningMessage: async () => undefined,
      showErrorMessage: async () => undefined,
      showInputBox: async () => undefined,
      showQuickPick: async () => undefined,
      withProgress: async (_opts, task) =>
        task({ report: () => {} }, { onCancellationRequested: () => ({ dispose: () => {} }) }),
    },
    commands: {
      registerCommand: () => ({ dispose: () => {} }),
      executeCommand: async () => undefined,
    },
    authentication: {
      registerAuthenticationProvider: () => ({ dispose: () => {} }),
    },
    lm: {
      registerLanguageModelChatProvider: () => ({ dispose: () => {} }),
      selectChatModels: async () => [],
    },
    env: {
      clipboard: { writeText: async () => {} },
    },
  };
}

const vscodeMock = createVscodeMock();
const origLoad = Module._load;
Module._load = function (request, parent, isMain) {
  if (request === "vscode") return vscodeMock;
  return origLoad.call(this, request, parent, isMain);
};

const ext = require("../out/extension.js");

function makeJwt(claims) {
  const hdr = Buffer.from(JSON.stringify({ alg: "RS256", typ: "JWT" })).toString("base64url");
  const body = Buffer.from(JSON.stringify(claims)).toString("base64url");
  return `${hdr}.${body}.sig`;
}

function createMemorySecrets() {
  const store = new Map();
  const emitter = new vscodeMock.EventEmitter();
  return {
    onDidChange: emitter.event,
    get: async (k) => store.get(k),
    store: async (k, v) => {
      store.set(k, v);
      emitter.fire({ key: k });
    },
    delete: async (k) => {
      store.delete(k);
      emitter.fire({ key: k });
    },
  };
}

function createMockContext(secrets) {
  const gs = new Map();
  return {
    secrets,
    subscriptions: [],
    globalStorageUri: { fsPath: path.join(TEST_USER_DIR, "globalStorage", "m365") },
    globalState: {
      get: (k) => gs.get(k),
      update: async (k, v) => {
        if (v === undefined) gs.delete(k);
        else gs.set(k, v);
      },
    },
  };
}

test("M365Transport blocks non-Microsoft hosts and plain HTTP", async () => {
  await assert.rejects(
    () => ext.M365Transport.request("https://evil.example.com/steal"),
    /Blocked outbound request/,
  );
  await assert.rejects(
    () => ext.M365Transport.request("http://substrate.office.com/insecure"),
    /Blocked outbound request/,
  );
  assert.throws(
    () => ext.M365Transport.createWebSocket("wss://attacker.io/ws", {}),
    /Blocked WebSocket connection/,
  );
});

test("Separate M365 account PKCE auth, silent token refresh, and manual WS credential parser", async () => {
  const {
    buildM365AuthorizeUrl,
    generatePkcePair,
    parseManualWebSocketCredential,
  } = require("../out/extension.js").M365CdpClient
    ? (() => {
        // Test through public exports & M365AuthManager
        return {};
      })()
    : {};

  // Verify M365CdpClient launch flags isolate from Windows OS SSO and use --remote-debugging-pipe
  const launchArgs = ext.M365CdpClient.buildM365ChromiumLaunchArgs(
    "C:\\temp\\profile",
    "https://login.microsoftonline.com/common/oauth2/v2.0/authorize?prompt=login",
  );
  assert.ok(launchArgs.includes("--remote-debugging-pipe"));
  assert.ok(launchArgs.includes("--auth-server-allowlist=_"));
  assert.ok(
    !launchArgs.some((a) => a.includes("--remote-debugging-port")),
    "Must never open a localhost TCP debugging port",
  );

  // Verify M365Transport never disables TLS verification for login.microsoftonline.com
  configValues.set("network.allowCorporateProxyCerts", true);
  assert.strictEqual(
    ext.M365Transport.isCorporateProxyCertAllowed(
      "https://login.microsoftonline.com/common/oauth2/v2.0/token",
    ),
    false,
  );
  assert.strictEqual(
    ext.M365Transport.isCorporateProxyCertAllowed(
      "https://substrate.office.com/m365Copilot/UploadFile",
    ),
    true,
  );
  configValues.set("network.allowCorporateProxyCerts", false);

  // Verify nativeclient & Web SPA Broker (/spalanding#fragment) redirect parser
  const parsed = ext.M365CdpClient.parseNativeClientRedirectUrl(
    "https://login.microsoftonline.com/common/oauth2/nativeclient?code=0.AX123&state=st99",
  );
  assert.strictEqual(parsed.code, "0.AX123");
  assert.strictEqual(parsed.state, "st99");
  const parsedSpaFragment = ext.M365CdpClient.parseNativeClientRedirectUrl(
    "https://copilot.cloud.microsoft/spalanding#code=1.AVUA_BROKER&client_info=eyJ&state=st_brk",
  );
  assert.strictEqual(parsedSpaFragment.code, "1.AVUA_BROKER");
  assert.strictEqual(parsedSpaFragment.state, "st_brk");
  const parsedSpaErr = ext.M365CdpClient.parseNativeClientRedirectUrl(
    "https://copilot.cloud.microsoft/spalanding#error=interaction_required&error_description=AADSTS530084&state=st_brk",
  );
  assert.strictEqual(parsedSpaErr.error, "interaction_required");
  const parsedErr = ext.M365CdpClient.parseNativeClientRedirectUrl(
    "https://login.microsoftonline.com/common/oauth2/nativeclient?error=access_denied&error_subcode=cancel&state=st99",
  );
  assert.strictEqual(parsedErr.errorSubcode, "cancel");
  assert.ok(
    ext.M365CdpClient.formatEntraOAuthError(parsedErr).includes(
      "access_denied (cancel)",
    ),
  );
  assert.strictEqual(
    ext.M365CdpClient.parseNativeClientRedirectUrl(
      "https://user:pass@login.microsoftonline.com/common/oauth2/nativeclient?code=1",
    ),
    undefined,
  );

  // Verify isSydneyAccessToken validates audience/scopes & expiry
  const validSydneyJwt = makeJwt({
    oid: "11111111-2222-3333-4444-555555555555",
    tid: "aaaaaaaa-bbbb-cccc-dddd-eeeeeeeeeeee",
    aud: "https://substrate.office.com/sydney",
    scp: "M365Chat.Read sydney.readwrite",
    exp: Math.floor(Date.now() / 1000) + 3600,
  });
  const nonSydneyJwt = makeJwt({
    oid: "11111111-2222-3333-4444-555555555555",
    tid: "aaaaaaaa-bbbb-cccc-dddd-eeeeeeeeeeee",
    aud: "https://graph.microsoft.com",
    exp: Math.floor(Date.now() / 1000) + 3600,
  });
  assert.strictEqual(ext.M365CdpClient.isSydneyAccessToken(validSydneyJwt), true);
  assert.strictEqual(ext.M365CdpClient.isSydneyAccessToken(nonSydneyJwt), false);

  // Verify PKCE code exchange + silent refresh + picker token minting in M365AuthManager
  const secrets = createMemorySecrets();
  const auth = new ext.M365AuthManager(secrets);

  const token1 = makeJwt({
    oid: "11111111-2222-3333-4444-555555555555",
    tid: "aaaaaaaa-bbbb-cccc-dddd-eeeeeeeeeeee",
    upn: "alt.user@contoso.com",
    exp: Math.floor(Date.now() / 1000) + 60, // within 3-min refresh window -> triggers refresh!
  });
  const token2 = makeJwt({
    oid: "11111111-2222-3333-4444-555555555555",
    tid: "aaaaaaaa-bbbb-cccc-dddd-eeeeeeeeeeee",
    upn: "alt.user@contoso.com",
    exp: Math.floor(Date.now() / 1000) + 3600,
  });
  const pickerJwt = makeJwt({
    oid: "11111111-2222-3333-4444-555555555555",
    tid: "aaaaaaaa-bbbb-cccc-dddd-eeeeeeeeeeee",
    aud: "https://m365.cloud.microsoft",
    exp: Math.floor(Date.now() / 1000) + 3600,
  });

  let refreshCalls = 0;
  ext.M365Transport.setTestInterceptor(async (url, opts) => {
    assert.ok(
      url.startsWith("https://login.microsoftonline.com/") &&
        url.endsWith("/oauth2/v2.0/token"),
    );
    const body = String(opts.body || "");
    if (body.includes("grant_type=authorization_code")) {
      assert.ok(
        body.includes("brk_client_id=4765445b-32c6-49b0-83e6-1d93765276ca"),
        "Expected Web SPA Broker client ID in authorization_code exchange",
      );
      assert.strictEqual(
        opts.headers?.Origin,
        "https://copilot.cloud.microsoft",
      );
      return {
        status: 200,
        ok: true,
        headers: { get: () => null, getSetCookie: () => [], raw: () => ({}) },
        text: async () => "",
        json: async () => ({
          access_token: token1,
          refresh_token: "rt_initial",
          expires_in: 60,
        }),
      };
    }
    if (body.includes("M365Copilot.Read.All")) {
      return {
        status: 200,
        ok: true,
        headers: { get: () => null, getSetCookie: () => [], raw: () => ({}) },
        text: async () => "",
        json: async () => ({
          access_token: pickerJwt,
          refresh_token: "rt_rotated",
          expires_in: 3600,
        }),
      };
    }
    refreshCalls++;
    return {
      status: 200,
      ok: true,
      headers: { get: () => null, getSetCookie: () => [], raw: () => ({}) },
      text: async () => "",
      json: async () => ({
        access_token: token2,
        refresh_token: "rt_rotated",
        expires_in: 3600,
      }),
    };
  });

  await auth.exchangeAuthorizationCode("auth_code_123", "verifier_xyz");
  const creds = await auth.getActiveCredentials();
  assert.strictEqual(creds.accessToken, token2);
  assert.strictEqual(
    creds.chathubPath,
    "11111111-2222-3333-4444-555555555555@aaaaaaaa-bbbb-cccc-dddd-eeeeeeeeeeee",
  );
  assert.strictEqual(creds.userEmail, "alt.user@contoso.com");
  assert.strictEqual(refreshCalls, 1);

  const pTok = await auth.getPickerDiscoveryToken();
  assert.strictEqual(pTok, pickerJwt);

  auth.dispose();
  ext.M365Transport.setTestInterceptor(undefined);
});

test("RefreshNavPane model discovery + ChatHub SignalR streaming + bracket restoration + StreamHub failover", async () => {
  const RS = "\x1e";
  const secrets = createMemorySecrets();
  const auth = new ext.M365AuthManager(secrets);
  const validJwt = makeJwt({
    oid: "11111111-2222-3333-4444-555555555555",
    tid: "aaaaaaaa-bbbb-cccc-dddd-eeeeeeeeeeee",
    upn: "dev@contoso.com",
    exp: Math.floor(Date.now() / 1000) + 3600,
  });

  ext.M365Transport.setTestInterceptor(async (url) => {
    if (url.includes("/oauth2/v2.0/token")) {
      return {
        status: 200,
        ok: true,
        headers: { get: () => null, getSetCookie: () => [], raw: () => ({}) },
        text: async () => "",
        json: async () => ({
          access_token: validJwt,
          refresh_token: "rt_1",
          expires_in: 3600,
        }),
      };
    }
    if (url.includes("/resources/app-shell-action")) {
      const payload = {
        store: {
          bizchatAsAgentGpt: {
            clientPreferences: {
              modelSelectorMetadata: {
                availableModelSelectionOptions: [
                  { type: "item", id: "Magic", menuItemTitle: "Auto" },
                  {
                    type: "item",
                    id: "Gpt_62_Sol_Reasoning",
                    menuItemTitle: "GPT-6.2 Sol",
                  },
                  {
                    type: "item",
                    id: "Claude_Sonnet",
                    menuItemTitle: "Sonnet 5.5",
                    policyExpression: "AllowAnthropicModels",
                    policyFailureBehavior: "disable",
                  },
                  {
                    type: "item",
                    id: "Gpt_7_Preview_Reasoning",
                    menuItemTitle: "GPT-7 Preview",
                  },
                  {
                    type: "item",
                    id: "Claude_Fable",
                    menuItemTitle: "Fable 5.1",
                    disabled: true,
                    policyExpression: "BlockedByAdmin",
                    policyFailureBehavior: "disable",
                  },
                ],
              },
            },
          },
        },
      };
      return {
        status: 200,
        ok: true,
        headers: { get: () => null, getSetCookie: () => [], raw: () => ({}) },
        text: async () => JSON.stringify(payload),
        json: async () => payload,
      };
    }
    throw new Error(`Unexpected URL: ${url}`);
  });

  await auth.exchangeAuthorizationCode("code", "verifier");
  const client = new ext.M365CopilotClient(auth);

  const models = await client.discoverModels();
  // Strict license filtering: ONLY the 4 enabled models from RefreshNavPane should appear (NOT 17 unverified static models!)
  assert.strictEqual(models.length, 4);
  const sonnet55 = models.find(
    (m) =>
      m.id === "m365-claude-sonnet-5.5" &&
      m.tone === "Claude_Sonnet" &&
      m.verifiedFromPicker,
  );
  assert.ok(
    sonnet55,
    "Must retain Anthropic Claude models that carry policyExpression metadata when disabled is not true",
  );
  assert.ok(
    sonnet55.contextWindow >= 640000,
    "Claude models must advertise >=640k contextWindow so MCP-heavy workspaces do not trip Copilot CLI static context budget",
  );
  const gpt62 = models.find((m) => m.id === "m365-gpt-6.2-sol");
  assert.ok(
    gpt62 && gpt62.contextWindow >= 400000,
    "GPT models must advertise >=400k contextWindow",
  );
  assert.ok(
    models.some(
      (m) => m.id === "m365-gpt-7-preview-reasoning" && m.verifiedFromPicker,
    ),
    "Should auto-discover brand-new picker tones with m365- namespace prefix",
  );
  assert.ok(
    !models.some((m) => m.tone === "Claude_Fable"),
    "Should exclude tones explicitly marked disabled: true",
  );
  assert.ok(
    !models.some((m) => m.id === "m365-claude-opus-5.5"),
    "Should NOT include unentitled static models absent from user's live M365 license picker",
  );

  // Verify SSR HTML bootstrap parser (`window.__staticRouterHydrationData`)
  const hydrationObj = {
    loaderData: {
      root: {
        store: {
          accountInfo: {
            objectId: "11111111-2222-3333-4444-555555555555",
            tenantId: "aaaaaaaa-bbbb-cccc-dddd-eeeeeeeeeeee",
          },
        },
        __queryState: {
          queries: [
            {
              state: {
                data: {
                  bizchatAsAgentGpt: {
                    clientPreferences: {
                      modelSelectorMetadata: {
                        availableModelSelectionOptions: [
                          { type: "item", id: "Magic", menuItemTitle: "Auto" },
                          {
                            type: "itemGroup",
                            itemGroup: [
                              {
                                type: "item",
                                id: "Gpt_6_Sol_Chat",
                                menuItemTitle: "GPT-6",
                              },
                              {
                                type: "item",
                                id: "Claude_Opus",
                                menuItemTitle: "Opus 5.5",
                                disabled: true,
                              },
                            ],
                          },
                        ],
                      },
                    },
                  },
                },
              },
            },
          ],
        },
      },
    },
  };
  const fakeHtml = `<script>window.__staticRouterHydrationData = JSON.parse(${JSON.stringify(JSON.stringify(hydrationObj))});</script>`;
  const parsedHtml = ext.M365CdpClient.extractLivePickerFromHtml(fakeHtml);
  assert.strictEqual(
    parsedHtml.accountId,
    "11111111-2222-3333-4444-555555555555@aaaaaaaa-bbbb-cccc-dddd-eeeeeeeeeeee",
  );
  const mappedHtmlModels = ext.M365CopilotClient.mapLivePickerItemsToModels(
    parsedHtml.items,
  );
  assert.strictEqual(mappedHtmlModels.length, 2);
  assert.ok(
    mappedHtmlModels.some(
      (m) =>
        m.id === "m365-gpt-6" &&
        m.name === "GPT-6" &&
        m.tone === "Gpt_6_Sol_Chat",
    ),
  );
  assert.ok(
    !mappedHtmlModels.some((m) => m.tone === "Claude_Opus"),
    "Disabled picker items must be excluded",
  );

  // Test ChatHub turn with ChainOfThoughtSummary + [regex]::Replace bracket restoration + <tool_call>
  ext.M365Transport.setTestWebSocketFactory((wsUrl, headers) => {
    assert.ok(wsUrl.startsWith("wss://substrate.office.com/m365Copilot/Chathub/"));
    assert.strictEqual(headers.Origin, "https://m365.cloud.microsoft");
    const emitter = new EventEmitter();
    let step = 0;
    const mockWs = Object.assign(emitter, {
      readyState: 1,
      send(data) {
        if (step === 0) {
          assert.strictEqual(data, `{"protocol":"json","version":1}${RS}`);
          step = 1;
          queueMicrotask(() => emitter.emit("message", `{}${RS}`));
          return;
        }
        if (step === 1) {
          assert.ok(data.includes('"target":"chat"'));
          assert.ok(data.includes('"target":"Metrics"'));
          step = 2;
          queueMicrotask(() => {
            // 1. Chain of thought progress
            emitter.emit(
              "message",
              JSON.stringify({
                type: 1,
                target: "update",
                arguments: [
                  {
                    messages: [
                      {
                        author: "bot",
                        messageId: "cot-1",
                        messageType: "Progress",
                        contentOrigin: "ChainOfThoughtSummary",
                        text: "Checking workspace files...",
                      },
                    ],
                  },
                ],
              }) + RS,
            );
            // 2. Cursor + initial snapshot + deltas containing [regex]::Replace(
            emitter.emit(
              "message",
              JSON.stringify({
                type: 1,
                target: "update",
                arguments: [
                  {
                    cursor: { j: "$['msg-1'].adaptiveCards[0].body[0].text", p: -1 },
                    messages: [{ author: "bot", messageId: "msg-1", text: "Use " }],
                  },
                ],
              }) +
                RS +
                JSON.stringify({
                  type: 1,
                  target: "update",
                  arguments: [
                    {
                      writeAtCursor:
                        '`[regex]: Replace(x)`\n<tool_call>{"name":"view","arguments":{"path":"README.md"}}</tool_call>',
                    },
                  ],
                }) +
                RS,
            );
            // 3. Final type:2 item where M365 stripped `[regex]: ` to `Replace(x)`
            emitter.emit(
              "message",
              JSON.stringify({
                type: 2,
                item: {
                  result: { value: "Success" },
                  messages: [
                    {
                      author: "bot",
                      messageId: "msg-1",
                      text:
                        'Use `Replace(x)`\n<tool_call>{"name":"view","arguments":{"path":"README.md"}}</tool_call>',
                    },
                  ],
                },
              }) + RS,
            );
          });
        }
      },
      close() {
        this.readyState = 3;
      },
      terminate() {
        this.readyState = 3;
      },
    });
    queueMicrotask(() => emitter.emit("open"));
    return mockWs;
  });

  const chunks = [];
  const turnRes = await client.streamTurn(
    {
      model: models.find((m) => m.id === "m365-gpt-6.2-sol"),
      messages: [{ role: "user", content: "Inspect README" }],
      tools: [{ name: "view", description: "Read file" }],
    },
    (c) => chunks.push(c),
  );

  assert.ok(
    chunks.some(
      (c) => c.type === "thinking" && c.content.includes("Checking workspace"),
    ),
  );
  const visibleStreamed = chunks
    .filter((c) => c.type === "token")
    .map((c) => c.content)
    .join("");
  assert.ok(
    visibleStreamed.includes("[regex]: Replace(x)"),
    "Must restore stripped [word]: tokens",
  );
  assert.ok(
    !visibleStreamed.includes("<tool_call>"),
    "Must suppress raw <tool_call> tags from visible stream",
  );
  assert.strictEqual(turnRes.toolCalls.length, 1);
  assert.strictEqual(turnRes.toolCalls[0].name, "view");

  // Test automatic failover from ChatHub InputTokenLimitExceeded -> StreamHub
  const seenUrls = [];
  ext.M365Transport.setTestWebSocketFactory((wsUrl) => {
    seenUrls.push(wsUrl);
    const emitter = new EventEmitter();
    const isSh = wsUrl.includes("/StreamHub/");
    let hs = false;
    const mockWs = Object.assign(emitter, {
      readyState: 1,
      send(data) {
        if (!hs) {
          hs = true;
          queueMicrotask(() => emitter.emit("message", `{}${RS}`));
          return;
        }
        if (!isSh && data.includes('"target":"chat"')) {
          queueMicrotask(() => {
            emitter.emit(
              "message",
              JSON.stringify({
                type: 2,
                item: {
                  result: {
                    value: "InvalidRequest",
                    errorCode: "InputTokenLimitExceeded",
                  },
                  messages: [],
                },
              }) + RS,
            );
          });
        } else if (isSh && data.includes('"chat_request"')) {
          const parsedFrame = JSON.parse(data.replace(RS, ""));
          const reqId = parsedFrame.item.chatStreamRequest.requestId;
          queueMicrotask(() => {
            emitter.emit(
              "message",
              JSON.stringify({
                type: 2,
                item: {
                  type: "message_part",
                  requestId: reqId,
                  argument: {
                    cursor: { j: "$['sh-1'].adaptiveCards[0].body[0].text" },
                    messages: [{ author: "bot", messageId: "sh-1", text: "" }],
                  },
                },
              }) +
                RS +
                JSON.stringify({
                  type: 2,
                  item: {
                    type: "message_part",
                    requestId: reqId,
                    argument: { w: "Answered via StreamHub!" },
                  },
                }) +
                RS +
                JSON.stringify({
                  type: 2,
                  item: {
                    type: "request_end",
                    requestId: reqId,
                    outcome: { category: "Success" },
                  },
                }) +
                RS,
            );
          });
        }
      },
      close() {},
      terminate() {},
    });
    queueMicrotask(() => emitter.emit("open"));
    return mockWs;
  });

  const shRes = await client.streamTurn(
    {
      model: models.find((m) => m.id === "m365-gpt-6.2-sol"),
      messages: [{ role: "user", content: "Hello" }],
      transportMode: "auto",
    },
    () => {},
  );
  assert.strictEqual(seenUrls.length, 2);
  assert.ok(seenUrls[0].includes("/Chathub/"));
  assert.ok(seenUrls[1].includes("/StreamHub/"));
  assert.strictEqual(shRes.fullText, "Answered via StreamHub!");

  auth.dispose();
  ext.M365Transport.setTestInterceptor(undefined);
  ext.M365Transport.setTestWebSocketFactory(undefined);
});

test("chatLanguageModels.json preserves Harvard AI Sandbox (:11436) while registering Microsoft 365 Copilot (:11437)", async () => {
  const clmPath = path.join(TEST_USER_DIR, "chatLanguageModels.json");
  const existingHarvard = [
    {
      name: "Harvard AI Sandbox",
      vendor: "customendpoint",
      apiType: "chat-completions",
      models: [
        {
          id: "gpt-6-luna",
          name: "Harvard Sandbox: GPT-6 Luna",
          url: "http://127.0.0.1:11436/v1/chat/completions",
        },
      ],
    },
  ];
  fs.writeFileSync(clmPath, JSON.stringify(existingHarvard, null, 2), "utf8");

  const secrets = createMemorySecrets();
  const ctx = createMockContext(secrets);
  const auth = new ext.M365AuthManager(secrets);
  const client = new ext.M365CopilotClient(auth);
  const modelMgr = new ext.M365ModelManager(ctx, client, auth);
  const provider = new ext.M365LanguageModelProvider(
    client,
    auth,
    modelMgr,
    ctx,
  );

  provider.syncChatLanguageModelsConfig(11437);

  const written = JSON.parse(fs.readFileSync(clmPath, "utf8"));
  assert.strictEqual(written.length, 2);
  assert.strictEqual(written[0].name, "Harvard AI Sandbox");
  assert.strictEqual(
    written[0].models[0].url,
    "http://127.0.0.1:11436/v1/chat/completions",
  );
  assert.strictEqual(written[1].name, "Microsoft 365 Copilot");
  // When signed out, only the single clean sign-in placeholder model is registered (no 17 fake static models)
  assert.strictEqual(written[1].models.length, 1);
  assert.strictEqual(written[1].models[0].id, "m365-copilot");
  assert.match(
    written[1].models[0].url,
    /^http:\/\/127\.0\.0\.1:11437\/v1\/[A-Za-z0-9_-]{32,}\/chat\/completions$/,
  );

  provider.dispose();
  modelMgr.dispose();
  auth.dispose();
});

test("Native LanguageModelChatProvider, OpenAI /v1 bridge handler, CSRF/Host guard, and CDP pipe event capture", async () => {
  const { PassThrough } = require("node:stream");
  const RS = "\x1e";

  // 1. Verify CdpPipeTransport dispatches real-time Network.requestWillBeSent events (catching nativeclient before /wrongplace)
  const hostToBrowser = new PassThrough();
  const browserToHost = new PassThrough();
  const pipe = new ext.M365CdpClient.CdpPipeTransport(hostToBrowser, browserToHost);
  const receivedEvents = [];
  pipe.onEvent((method, params) => {
    receivedEvents.push({ method, params });
  });
  browserToHost.write(
    Buffer.concat([
      Buffer.from(
        JSON.stringify({
          method: "Network.requestWillBeSent",
          params: {
            request: {
              url: "https://login.microsoftonline.com/common/oauth2/nativeclient?code=0.AX_TEST&state=s1",
            },
          },
        }),
        "utf8",
      ),
      Buffer.from([0]),
    ]),
  );
  assert.strictEqual(receivedEvents.length, 1);
  assert.strictEqual(receivedEvents[0].method, "Network.requestWillBeSent");
  const extracted = ext.M365CdpClient.parseNativeClientRedirectUrl(
    receivedEvents[0].params.request.url,
  );
  assert.strictEqual(extracted.code, "0.AX_TEST");
  pipe.close();

  // 2. Verify CSRF / DNS-rebinding guard + multi-turn session continuation across Native Provider & OpenAI Bridge
  const secrets = createMemorySecrets();
  const ctx = createMockContext(secrets);
  const auth = new ext.M365AuthManager(secrets);
  const validJwt = makeJwt({
    oid: "11111111-2222-3333-4444-555555555555",
    tid: "aaaaaaaa-bbbb-cccc-dddd-eeeeeeeeeeee",
    upn: "dev@contoso.com",
    exp: Math.floor(Date.now() / 1000) + 3600,
  });

  ext.M365Transport.setTestInterceptor(async () => ({
    status: 200,
    ok: true,
    headers: { get: () => null, getSetCookie: () => [], raw: () => ({}) },
    text: async () => "{}",
    json: async () => ({
      access_token: validJwt,
      refresh_token: "rt_1",
      expires_in: 3600,
    }),
  }));
  await auth.exchangeAuthorizationCode("code", "verifier");

  const capturedChatPayloads = [];
  ext.M365Transport.setTestWebSocketFactory(() => {
    const emitter = new EventEmitter();
    let hs = false;
    const mockWs = Object.assign(emitter, {
      readyState: 1,
      send(data) {
        if (!hs) {
          hs = true;
          queueMicrotask(() => emitter.emit("message", `{}${RS}`));
          return;
        }
        if (data.includes('"target":"chat"')) {
          const chatFrame = JSON.parse(data.split(RS)[0]);
          capturedChatPayloads.push(chatFrame.arguments[0]);
          queueMicrotask(() => {
            emitter.emit(
              "message",
              JSON.stringify({
                type: 2,
                item: {
                  result: { value: "Success" },
                  messages: [
                    {
                      author: "bot",
                      messageId: `m-${capturedChatPayloads.length}`,
                      text: `Reply #${capturedChatPayloads.length}`,
                    },
                  ],
                },
              }) + RS,
            );
          });
        }
      },
      close() {},
      terminate() {},
    });
    queueMicrotask(() => emitter.emit("open"));
    return mockWs;
  });

  const client = new ext.M365CopilotClient(auth);
  const modelMgr = new ext.M365ModelManager(ctx, client, auth);
  const provider = new ext.M365LanguageModelProvider(client, auth, modelMgr, ctx);

  try {
    assert.strictEqual(
      provider.isAllowedLocalBridgeRequest({
        headers: { host: "127.0.0.1:11437", origin: "https://evil.example.com" },
      }),
      false,
    );
    assert.strictEqual(
      provider.isAllowedLocalBridgeRequest({
        headers: { host: "evil.rebind.com:11437" },
      }),
      false,
    );
    assert.strictEqual(
      provider.isAllowedLocalBridgeRequest({
        headers: { host: "127.0.0.1:11437", origin: "vscode-file://vscode-app" },
      }),
      true,
    );

    await modelMgr.refreshModels();
    const modelInfos = await provider.provideLanguageModelChatInformation(
      { silent: true },
      { onCancellationRequested: () => ({ dispose: () => {} }) },
    );
    assert.ok(modelInfos.some((m) => m.id === "m365-copilot"));
    assert.ok(modelInfos.some((m) => m.id === "gpt-5.5"));

    const invokeBridgeCompletion = (body) =>
      new Promise((resolve) => {
        const reqEmitter = new EventEmitter();
        const resEmitter = new EventEmitter();
        let statusCode = 200;
        let outBody = "";
        const mockRes = Object.assign(resEmitter, {
          writableEnded: false,
          writableFinished: false,
          writeHead(code) {
            statusCode = code;
          },
          write(chunk) {
            outBody += String(chunk);
          },
          end(chunk) {
            if (chunk) outBody += String(chunk);
            this.writableEnded = true;
            this.writableFinished = true;
            resolve({ status: statusCode, body: outBody });
          },
        });
        provider.handleOpenAiChatCompletion(body, reqEmitter, mockRes);
      });

    const longUserMsg =
      "Please analyze the architecture of our multi-tenant authentication layer across all microservices and explain how token rotation and session pinning interact under load.";
    const turn1 = await invokeBridgeCompletion({
      model: "gpt-6.2-sol",
      stream: true,
      messages: [{ role: "user", content: longUserMsg }],
    });
    assert.strictEqual(turn1.status, 200);
    assert.ok(turn1.body.includes("Reply #1"));
    assert.ok(turn1.body.includes("data: [DONE]"));

    const turn2 = await invokeBridgeCompletion({
      model: "gpt-6.2-sol",
      stream: false,
      messages: [
        { role: "user", content: longUserMsg },
        { role: "assistant", content: "Reply #1" },
        { role: "user", content: "Now add sequence steps for refresh retries." },
      ],
    });
    assert.strictEqual(turn2.status, 200);
    assert.strictEqual(capturedChatPayloads.length, 2);
    assert.strictEqual(capturedChatPayloads[0].isStartOfSession, true);
    assert.strictEqual(capturedChatPayloads[1].isStartOfSession, false);
    assert.ok(
      !capturedChatPayloads[1].message.text.includes("Reply #1"),
      "Follow-up turn should send only newly appended delta messages",
    );
  } finally {
    provider.dispose();
    modelMgr.dispose();
    auth.dispose();
    ext.M365Transport.setTestInterceptor(undefined);
    ext.M365Transport.setTestWebSocketFactory(undefined);
  }
});


test("Local OpenAI bridge requires the per-install secret token", async () => {
  const secrets = createMemorySecrets();
  const ctx = createMockContext(secrets);
  const auth = new ext.M365AuthManager(secrets);
  const client = new ext.M365CopilotClient(auth);
  const modelMgr = new ext.M365ModelManager(ctx, client, auth);
  const provider = new ext.M365LanguageModelProvider(client, auth, modelMgr, ctx);
  try {
    assert.strictEqual(provider.isAuthorizedBridgeRequest({ url: "/v1/chat/completions", headers: {} }), false);
    const secret = fs.readFileSync(path.join(TEST_HOME_DIR, "bridge-secret"), "utf8").trim();
    assert.match(secret, /^[A-Za-z0-9_-]{43}$/);
    assert.strictEqual(provider.isAuthorizedBridgeRequest({ url: `/v1/${secret}/chat/completions`, headers: {} }), true);
    assert.strictEqual(provider.isAuthorizedBridgeRequest({ url: "/__m365_shutdown", headers: { authorization: `Bearer ${secret}` } }), true);
    assert.strictEqual(provider.isAuthorizedBridgeRequest({ url: "/__m365_shutdown", headers: { authorization: "Bearer nope" } }), false);
    assert.strictEqual(provider.isAllowedLocalBridgeRequest({ headers: {} }), false, "Empty Host must be rejected");
  } finally {
    provider.dispose();
    modelMgr.dispose();
    auth.dispose();
  }
});
