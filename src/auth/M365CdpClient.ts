import * as fs from "fs";
import * as path from "path";
import * as crypto from "crypto";
import { Readable, Writable } from "stream";
import { spawn, ChildProcess } from "child_process";
import { getExtensionHomeDir } from "../utils/idePaths";

/**
 * Finds an installed Chromium-based browser across Windows, macOS, and Linux.
 * Prioritizes Chrome/Brave before Edge on Windows because corporate Edge policies
 * (`BrowserSignin=2`) can bind profiles to the Windows OS Entra account, whereas our
 * isolated profile needs clean support for a separate M365 username & password.
 */
export function findChromiumBrowserExecutable(): string | undefined {
  const realLocalAppData =
    process.platform === "win32" && process.env.USERPROFILE
      ? path.join(process.env.USERPROFILE, "AppData", "Local")
      : process.env.LOCALAPPDATA || "";

  const candidates =
    process.platform === "win32"
      ? [
          "C:\\Program Files\\Google\\Chrome\\Application\\chrome.exe",
          "C:\\Program Files (x86)\\Google\\Chrome\\Application\\chrome.exe",
          path.join(realLocalAppData, "Google\\Chrome\\Application\\chrome.exe"),
          "C:\\Program Files\\BraveSoftware\\Brave-Browser\\Application\\brave.exe",
          path.join(
            realLocalAppData,
            "BraveSoftware\\Brave-Browser\\Application\\brave.exe",
          ),
          "C:\\Program Files (x86)\\Microsoft\\Edge\\Application\\msedge.exe",
          "C:\\Program Files\\Microsoft\\Edge\\Application\\msedge.exe",
          path.join(realLocalAppData, "Microsoft\\Edge\\Application\\msedge.exe"),
        ]
      : process.platform === "darwin"
        ? [
            "/Applications/Google Chrome.app/Contents/MacOS/Google Chrome",
            "/Applications/Brave Browser.app/Contents/MacOS/Brave Browser",
            "/Applications/Microsoft Edge.app/Contents/MacOS/Microsoft Edge",
            "/Applications/Chromium.app/Contents/MacOS/Chromium",
          ]
        : [
            "/usr/bin/google-chrome",
            "/usr/bin/google-chrome-stable",
            "/usr/bin/brave-browser",
            "/usr/bin/microsoft-edge",
            "/usr/bin/microsoft-edge-stable",
            "/usr/bin/chromium",
            "/usr/bin/chromium-browser",
            "/snap/bin/chromium",
          ];

  for (const candidate of candidates) {
    if (candidate && fs.existsSync(candidate)) {
      return candidate;
    }
  }
  return undefined;
}

/**
 * Builds hardened Chromium launch arguments using `--remote-debugging-pipe`
 * (OS-inherited stdio pipes fd 3/4, ZERO localhost TCP debugging ports) and
 * disables automatic Windows Integrated Auth (`--auth-server-allowlist=_`) so
 * the user can sign in with a different Microsoft 365 username and password
 * than their primary Windows OS account.
 */
export function buildM365ChromiumLaunchArgs(
  profileDir: string,
  authorizeUrl: string,
): string[] {
  return [
    `--user-data-dir=${profileDir}`,
    "--remote-debugging-pipe",
    "--no-first-run",
    "--no-default-browser-check",
    "--auth-server-allowlist=_",
    `--app=${authorizeUrl}`,
  ];
}

export interface ParsedNativeClientRedirect {
  code?: string;
  state?: string;
  error?: string;
  errorSubcode?: string;
  errorDescription?: string;
}

/**
 * Parses a candidate URL to check whether it is Microsoft Entra ID's
 * `/oauth2/nativeclient` or Web SPA Broker (`/spalanding` / `/landingv2`)
 * redirect URI carrying an authorization `code` or `error`
 * (including `#fragment` and `?query` parameters, `error_subcode`, and `error_description`).
 */
export function parseNativeClientRedirectUrl(
  rawUrl: string,
): ParsedNativeClientRedirect | undefined {
  if (
    !rawUrl ||
    (!rawUrl.includes("/oauth2/nativeclient") &&
      !rawUrl.includes("/spalanding") &&
      !rawUrl.includes("/landingv2"))
  ) {
    return undefined;
  }
  try {
    const parsed = new URL(rawUrl);
    if (parsed.protocol !== "https:" || parsed.username || parsed.password) {
      return undefined;
    }
    const host = parsed.hostname.toLowerCase();
    const pathLower = parsed.pathname.toLowerCase();
    const isNativeClient =
      host === "login.microsoftonline.com" &&
      pathLower.endsWith("/oauth2/nativeclient");
    const isSpaBrokerLanding =
      (host === "copilot.cloud.microsoft" || host === "m365.cloud.microsoft") &&
      (pathLower.endsWith("/spalanding") || pathLower.endsWith("/landingv2"));
    if (!isNativeClient && !isSpaBrokerLanding) {
      return undefined;
    }
    const hashParams = parsed.hash.startsWith("#")
      ? new URLSearchParams(parsed.hash.slice(1))
      : undefined;
    const getParam = (key: string): string | undefined =>
      parsed.searchParams.get(key) || hashParams?.get(key) || undefined;
    const code = getParam("code");
    const state = getParam("state");
    const error = getParam("error");
    const errorSubcode = getParam("error_subcode");
    const errorDescription = getParam("error_description");
    if (!code && !error) {
      return undefined;
    }
    return { code, state, error, errorSubcode, errorDescription };
  } catch {
    return undefined;
  }
}

export function formatEntraOAuthError(parsed: ParsedNativeClientRedirect): string {
  const err = parsed.error || "unknown_error";
  const sub = parsed.errorSubcode ? ` (${parsed.errorSubcode})` : "";
  const desc = parsed.errorDescription ? `: ${parsed.errorDescription}` : "";
  return `Microsoft Entra sign-in failed: ${err}${sub}${desc}`;
}

export function timingSafeStringEqual(a: string, b: string): boolean {
  const bufA = Buffer.from(a, "utf8");
  const bufB = Buffer.from(b, "utf8");
  if (bufA.length !== bufB.length) return false;
  return crypto.timingSafeEqual(bufA, bufB);
}

interface PendingCdpRequest {
  resolve: (result: any) => void;
  reject: (err: Error) => void;
  timer: NodeJS.Timeout;
}

export type CdpEventListener = (
  method: string,
  params: Record<string, any>,
  sessionId?: string,
) => void;

/**
 * Zero-TCP Chrome DevTools Protocol transport over Chromium's `--remote-debugging-pipe`
 * (null-byte `0x00` delimited JSON-RPC frames over inherited OS pipes fd 3 -> write, fd 4 -> read).
 * Supports both correlated RPC calls AND real-time CDP event streaming (`Network.requestWillBeSent`,
 * `Target.attachedToTarget`, `Page.frameRequestedNavigation`) to catch transient `nativeclient` redirects.
 */
export class CdpPipeTransport {
  private nextId = 1;
  private closed = false;
  private readBuffer: Buffer = Buffer.alloc(0);
  private pending = new Map<number, PendingCdpRequest>();
  private eventListeners = new Set<CdpEventListener>();

  constructor(
    private readonly writable: Writable,
    private readonly readable: Readable,
  ) {
    this.readable.on("data", (chunk: Buffer | string) => {
      const buf = Buffer.isBuffer(chunk) ? chunk : Buffer.from(chunk, "utf8");
      this.onData(buf);
    });
    this.readable.on("end", () => this.handleClose("CDP pipe ended"));
    this.readable.on("close", () => this.handleClose("CDP pipe closed"));
    this.readable.on("error", (err: Error) =>
      this.handleClose(`CDP pipe read error: ${err.message}`),
    );
    this.writable.on("error", (err: Error) =>
      this.handleClose(`CDP pipe write error: ${err.message}`),
    );
  }

  public isClosed(): boolean {
    return this.closed;
  }

  public onEvent(listener: CdpEventListener): () => void {
    this.eventListeners.add(listener);
    return () => {
      this.eventListeners.delete(listener);
    };
  }

  public send(
    method: string,
    params: Record<string, any> = {},
    sessionId?: string,
    timeoutMs: number = 4000,
  ): Promise<any> {
    if (this.closed) {
      return Promise.reject(new Error("CDP pipe is closed"));
    }

    const id = this.nextId++;
    const frame: Record<string, any> = { id, method, params };
    if (sessionId) {
      frame.sessionId = sessionId;
    }

    return new Promise((resolve, reject) => {
      const timer = setTimeout(() => {
        this.pending.delete(id);
        reject(new Error(`CDP pipe command timeout: ${method}`));
      }, timeoutMs);
      timer.unref?.();

      this.pending.set(id, { resolve, reject, timer });

      try {
        const payload = Buffer.concat([
          Buffer.from(JSON.stringify(frame), "utf8"),
          Buffer.from([0]),
        ]);
        this.writable.write(payload);
      } catch (err: any) {
        clearTimeout(timer);
        this.pending.delete(id);
        reject(err instanceof Error ? err : new Error(String(err)));
      }
    });
  }

  private onData(chunk: Buffer): void {
    this.readBuffer =
      this.readBuffer.length > 0
        ? Buffer.concat([this.readBuffer, chunk])
        : chunk;

    let nulIdx = this.readBuffer.indexOf(0);
    while (nulIdx !== -1) {
      const frameStr = this.readBuffer.subarray(0, nulIdx).toString("utf8");
      this.readBuffer = this.readBuffer.subarray(nulIdx + 1);
      if (frameStr.trim()) {
        this.dispatchFrame(frameStr);
      }
      nulIdx = this.readBuffer.indexOf(0);
    }
  }

  private dispatchFrame(frameStr: string): void {
    let parsed: any;
    try {
      parsed = JSON.parse(frameStr);
    } catch {
      return;
    }

    if (typeof parsed?.id !== "number") {
      if (typeof parsed?.method === "string") {
        for (const listener of this.eventListeners) {
          try {
            listener(parsed.method, parsed.params || {}, parsed.sessionId);
          } catch {
            // ignore listener error
          }
        }
      }
      return;
    }

    const entry = this.pending.get(parsed.id);
    if (!entry) {
      return;
    }
    this.pending.delete(parsed.id);
    clearTimeout(entry.timer);

    if (parsed.error) {
      entry.reject(
        new Error(
          parsed.error.message || JSON.stringify(parsed.error) || "CDP error",
        ),
      );
    } else {
      entry.resolve(parsed.result);
    }
  }

  private handleClose(reason: string): void {
    if (this.closed) return;
    this.closed = true;
    for (const [id, entry] of this.pending.entries()) {
      clearTimeout(entry.timer);
      entry.reject(new Error(reason));
      this.pending.delete(id);
    }
  }

  public close(): void {
    this.handleClose("CDP pipe closed by client");
    try {
      this.writable.end();
    } catch {
      // ignore
    }
  }
}

export interface M365LivePickerItem {
  id: string;
  title: string;
  disabled?: boolean;
  disabledByPolicy?: boolean;
}

export interface M365WebSignInResult {
  sydneyAccessToken?: string;
  refreshToken?: string;
  oauthClientId?: string;
  tenantId?: string;
  accountId?: string;
  userEmail?: string;
  msalLoginHint?: string;
  webCookies?: string;
  webOrigin?: string;
  livePickerItems?: M365LivePickerItem[];
  pkceCode?: string;
  pkceVerifier?: string;
  pkceRedirectUri?: string;
  pkceBrkClientId?: string;
  pkceBrkRedirectUri?: string;
  silentPkceDiagnostic?: string;
}

export interface M365WebSignInCaptureSession {
  promise: Promise<M365WebSignInResult | undefined>;
  cancel: () => void;
}

export interface M365PkceBrowserCaptureSession {
  promise: Promise<{ code: string } | undefined>;
  cancel: () => void;
}

const M365_WEB_CHAT_HOSTS = new Set([
  "copilot.cloud.microsoft",
  "m365.cloud.microsoft",
  "www.microsoft365.com",
]);
const M365_WEB_COOKIE_ALLOW = /^(?:OhpAuth(?:C\d+)?|OhpToken|SSRUserType|OH\.SID)$/i;
const GUID_RE =
  /^[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}$/i;

function decodeJwtPayloadLoose(token: string): Record<string, any> | null {
  if (!token || !token.startsWith("eyJ")) return null;
  const parts = token.split(".");
  if (parts.length < 2) return null;
  try {
    const b64 = parts[1].replace(/-/g, "+").replace(/_/g, "/");
    const padded = b64 + "=".repeat((4 - (b64.length % 4)) % 4);
    const parsed = JSON.parse(Buffer.from(padded, "base64").toString("utf8"));
    return parsed && typeof parsed === "object" ? parsed : null;
  } catch {
    return null;
  }
}

export function isSydneyAccessToken(token: string): boolean {
  const claims = decodeJwtPayloadLoose(token);
  if (!claims) return false;
  const aud = String(claims.aud || "").toLowerCase();
  const scp = String(claims.scp || "").toLowerCase();
  const hasSydney =
    aud.includes("substrate.office.com/sydney") ||
    scp.includes("m365chat.read") ||
    scp.includes("sydney.readwrite");
  if (!hasSydney) return false;
  if (typeof claims.exp === "number" && claims.exp * 1000 <= Date.now() + 30_000) {
    return false;
  }
  return Boolean(claims.oid && claims.tid);
}

/**
 * Extracts `availableModelSelectionOptions` items from either:
 * - `window.__staticRouterHydrationData` / SSR HTML bootstrap (`__queryState.queries`)
 * - `RefreshNavPane` JSON (`store.bizchatAsAgentGpt` & `store.bizchatAsAgentGptWebTab`)
 */
export function extractLivePickerItemsFromObject(
  root: any,
): { accountId?: string; userEmail?: string; items: M365LivePickerItem[] } {
  const items: M365LivePickerItem[] = [];
  const seen = new Set<string>();
  let accountId: string | undefined;
  let userEmail: string | undefined;

  const acct = root?.store?.accountInfo || root?.accountInfo;
  if (
    acct &&
    typeof acct.objectId === "string" &&
    typeof acct.tenantId === "string" &&
    GUID_RE.test(acct.objectId) &&
    GUID_RE.test(acct.tenantId)
  ) {
    accountId = `${acct.objectId}@${acct.tenantId}`;
  }
  if (typeof acct?.email === "string" && acct.email) {
    userEmail = acct.email;
  } else if (typeof acct?.upn === "string" && acct.upn) {
    userEmail = acct.upn;
  }

  const candidateOptionArrays: any[] = [];
  const pushIfArray = (arr: any) => {
    if (Array.isArray(arr) && arr.length > 0) {
      candidateOptionArrays.push(arr);
    }
  };

  pushIfArray(
    root?.store?.bizchatAsAgentGpt?.clientPreferences?.modelSelectorMetadata
      ?.availableModelSelectionOptions,
  );
  pushIfArray(
    root?.store?.bizchatAsAgentGptWebTab?.clientPreferences
      ?.modelSelectorMetadata?.availableModelSelectionOptions,
  );

  const queries = root?.__queryState?.queries;
  if (Array.isArray(queries)) {
    for (const q of queries.slice(0, 256)) {
      const data = q?.state?.data;
      pushIfArray(
        data?.bizchatAsAgentGpt?.clientPreferences?.modelSelectorMetadata
          ?.availableModelSelectionOptions,
      );
      pushIfArray(
        data?.bizchatAsAgentGptWebTab?.clientPreferences?.modelSelectorMetadata
          ?.availableModelSelectionOptions,
      );
    }
  }

  const walk = (list: any[], depth: number) => {
    if (depth > 8) return;
    for (const opt of list) {
      if (!opt || typeof opt !== "object") continue;
      if (Array.isArray(opt.itemGroup)) {
        walk(opt.itemGroup, depth + 1);
      }
      if (
        opt.type === "item" &&
        typeof opt.id === "string" &&
        opt.id.trim().length > 0
      ) {
        const id = opt.id.trim();
        if (seen.has(id)) continue;
        seen.add(id);
        const title =
          typeof opt.menuItemTitle === "string" && opt.menuItemTitle.trim()
            ? opt.menuItemTitle.trim()
            : id;
        // NOTE: Microsoft attaches `policyExpression` + `policyFailureBehavior: "disable"`
        // as static rule metadata on EVERY Anthropic Claude option even when enabled on the tenant.
        // Only treat an item as disabled when the server/UI explicitly marks it disabled.
        const disabled =
          opt.disabled === true ||
          opt.isDisabled === true ||
          opt.isEnabled === false;
        const disabledByPolicy = disabled && Boolean(opt.policyExpression);
        items.push({ id, title, disabled, disabledByPolicy });
      }
    }
  };

  for (const arr of candidateOptionArrays) {
    walk(arr, 0);
  }

  return { accountId, userEmail, items };
}

export function extractLivePickerFromHtml(html: string): {
  accountId?: string;
  userEmail?: string;
  items: M365LivePickerItem[];
} {
  if (!html || typeof html !== "string") {
    return { items: [] };
  }
  const m =
    /window\.__staticRouterHydrationData\s*=\s*JSON\.parse\(\s*("(?:[^"\\]|\\.)*")\s*\)/.exec(
      html,
    );
  if (!m?.[1]) {
    return { items: [] };
  }
  try {
    const hydrated = JSON.parse(JSON.parse(m[1]));
    const root = hydrated?.loaderData?.root;
    if (root && typeof root === "object") {
      return extractLivePickerItemsFromObject(root);
    }
  } catch {
    // ignore malformed hydration payload
  }
  return { items: [] };
}

/**
 * Primary Microsoft 365 Copilot sign-in flow: opens the real Microsoft 365 Copilot web app
 * (`https://copilot.cloud.microsoft/chat/`) inside an isolated Chromium profile over
 * `--remote-debugging-pipe` (zero open localhost TCP ports, Windows SSO disabled via
 * `--auth-server-allowlist=_` so a separate M365 username & password can be used).
 *
 * Why this solves `access_denied` AND wrong-model issues simultaneously:
 * 1. Uses Microsoft's real first-party web sign-in flow (passes Conditional Access & MFA cleanly).
 * 2. Captures the EXACT live licensed model roster from `window.__staticRouterHydrationData` /
 *    `RefreshNavPane` / SSR HTML bootstrap.
 * 3. Captures `OhpAuth` / `OhpToken` web session cookies, live Sydney `access_token`, and any
 *    FOCI `refresh_token` directly via CDP — with an opportunistic silent PKCE backup (`prompt=none`).
 */
export function startM365WebSignInCapture(
  browserExe: string,
  userEmail: string,
  options: {
    headless?: boolean;
    silentPkceBuilder?: (
      tenantId: string,
      hints?: { loginHint?: string; anchorMailbox?: string; interactive?: boolean },
    ) => { authorizeUrl: string; state: string; codeVerifier: string };
  } = {},
): M365WebSignInCaptureSession {
  let proc: ChildProcess | undefined;
  let transport: CdpPipeTransport | undefined;
  let cancelled = false;

  const killProc = () => {
    cancelled = true;
    if (transport) {
      try {
        transport.close();
      } catch {
        // ignore
      }
      transport = undefined;
    }
    if (proc) {
      try {
        proc.kill();
      } catch {
        // ignore
      }
      proc = undefined;
    }
  };

  const promise = (async (): Promise<M365WebSignInResult | undefined> => {
    const profileDir = path.join(getExtensionHomeDir(), "browser-profile");
    fs.mkdirSync(profileDir, { recursive: true, mode: 0o700 });

    const startUrl = "https://copilot.cloud.microsoft/chat/";
    const args = buildM365ChromiumLaunchArgs(profileDir, startUrl);
    if (options.headless) {
      args.unshift("--headless=new");
    }

    proc = spawn(browserExe, args, {
      detached: false,
      stdio: ["ignore", "ignore", "ignore", "pipe", "pipe"],
    });

    const pipeWrite = proc.stdio[3] as Writable | null | undefined;
    const pipeRead = proc.stdio[4] as Readable | null | undefined;
    if (!pipeWrite || !pipeRead) {
      killProc();
      return undefined;
    }

    transport = new CdpPipeTransport(pipeWrite, pipeRead);
    const attachedSessions = new Map<string, string>();
    const enabledSessions = new Set<string>();
    const tokenRequestMeta = new Map<
      string,
      { url: string; clientId?: string; sessionId?: string }
    >();

    const captured: M365WebSignInResult = {};
    let silentPkceAttempted = false;
    let interactivePkceFallbackAttempted = false;
    let silentPkceState = "";
    let silentPkceVerifier = "";
    let silentPkceFinished = false;
    let signedInWebSince = 0;
    let homePageSince = 0;

    const recordSydneyToken = (jwt?: string) => {
      if (!jwt || !isSydneyAccessToken(jwt)) return;
      captured.sydneyAccessToken = jwt;
      const claims = decodeJwtPayloadLoose(jwt);
      if (claims?.oid && claims?.tid) {
        captured.accountId = `${claims.oid}@${claims.tid}`;
        captured.tenantId = String(claims.tid);
      }
      const em =
        claims?.upn || claims?.preferred_username || claims?.email || "";
      if (em && !captured.userEmail) {
        captured.userEmail = String(em);
      }
    };

    const recordRefreshToken = (
      rt?: string,
      clientId?: string,
      tid?: string,
      expiresOnSec?: string | number,
    ) => {
      if (!rt || rt.length < 30) return;
      if (expiresOnSec !== undefined && expiresOnSec !== "") {
        const expMs = Number(expiresOnSec) * 1000;
        if (Number.isFinite(expMs) && expMs > 0 && expMs <= Date.now() + 60_000) {
          return;
        }
      }
      captured.refreshToken = rt;
      if (clientId) captured.oauthClientId = clientId;
      if (tid && GUID_RE.test(tid)) captured.tenantId = tid;
    };

    const NEW_DOC_HOOK_SCRIPT = `
      (function() {
        if (window.__m365BridgeHookInstalled) return;
        window.__m365BridgeHookInstalled = true;
        window.__m365BridgeCaptured = { sydneyTokens: [], refreshTokens: [] };
        try {
          const nowSec = Math.floor(Date.now() / 1000) + 60;
          const cleanStorage = (st) => {
            if (!st) return;
            const toDelete = [];
            for (let i = 0; i < st.length; i++) {
              const k = st.key(i);
              if (!k) continue;
              const v = st.getItem(k);
              if (!v) continue;
              if (k.startsWith('server-telemetry-') && v.includes('refresh_token_expired')) {
                toDelete.push(k);
                continue;
              }
              if (v[0] === '{') {
                try {
                  const obj = JSON.parse(v);
                  const ctype = String(obj.credentialType || '').toLowerCase();
                  if ((ctype === 'refreshtoken' || ctype === 'accesstoken') && obj.expiresOn) {
                    const exp = Number(obj.expiresOn);
                    if (Number.isFinite(exp) && exp > 0 && exp <= nowSec) {
                      toDelete.push(k);
                    }
                  }
                } catch {}
              }
            }
            for (const k of toDelete) {
              try { st.removeItem(k); } catch {}
            }
          };
          cleanStorage(window.localStorage);
          cleanStorage(window.sessionStorage);
        } catch {}
        try {
          const OrigWS = window.WebSocket;
          if (typeof OrigWS === 'function') {
            const WrappedWS = function(url, protocols) {
              try {
                const u = new URL(String(url), location.href);
                const tok = u.searchParams.get('access_token');
                if (tok && tok.startsWith('eyJ')) {
                  window.__m365BridgeCaptured.sydneyTokens.push(tok);
                }
              } catch {}
              return protocols !== undefined ? new OrigWS(url, protocols) : new OrigWS(url);
            };
            WrappedWS.prototype = OrigWS.prototype;
            Object.assign(WrappedWS, OrigWS);
            window.WebSocket = WrappedWS;
          }
        } catch {}
        try {
          const origFetch = window.fetch;
          if (typeof origFetch === 'function') {
            window.fetch = async function(...args) {
              try {
                const reqUrl = typeof args[0] === 'string' ? args[0] : (args[0]?.url || '');
                const init = args[1] || {};
                const hdrs = init.headers;
                let auth = '';
                if (hdrs) {
                  if (typeof hdrs.get === 'function') auth = hdrs.get('Authorization') || hdrs.get('authorization') || '';
                  else if (typeof hdrs === 'object') auth = hdrs.Authorization || hdrs.authorization || '';
                }
                if (auth && auth.startsWith('Bearer eyJ')) {
                  window.__m365BridgeCaptured.sydneyTokens.push(auth.slice(7).trim());
                }
                const res = await origFetch.apply(this, args);
                if (reqUrl.includes('/oauth2/v2.0/token')) {
                  try {
                    const clone = res.clone();
                    clone.json().then((d) => {
                      if (d && typeof d.access_token === 'string' && d.access_token.startsWith('eyJ')) {
                        window.__m365BridgeCaptured.sydneyTokens.push(d.access_token);
                      }
                      if (d && typeof d.refresh_token === 'string' && d.refresh_token.length > 30) {
                        window.__m365BridgeCaptured.refreshTokens.push({ secret: d.refresh_token, clientId: '', realm: '' });
                      }
                    }).catch(() => {});
                  } catch {}
                }
                return res;
              } catch (e) {
                throw e;
              }
            };
          }
        } catch {}
      })();
    `;

    const enableDomainsOnSession = (sessionId: string, targetType: string = "page") => {
      if (!transport || transport.isClosed() || enabledSessions.has(sessionId)) {
        return;
      }
      enabledSessions.add(sessionId);
      transport.send("Network.enable", {}, sessionId).catch(() => {});
      if (targetType === "page" || targetType === "iframe") {
        transport.send("Page.enable", {}, sessionId).catch(() => {});
        transport
          .send(
            "Page.addScriptToEvaluateOnNewDocument",
            { source: NEW_DOC_HOOK_SCRIPT },
            sessionId,
          )
          .catch(() => {});
      }
    };

    transport.onEvent((method, params, sessionId) => {
      if (method === "Target.attachedToTarget" && params?.sessionId) {
        const sid = String(params.sessionId);
        const tType = String(params?.targetInfo?.type || "page");
        if (params?.targetInfo?.targetId) {
          attachedSessions.set(String(params.targetInfo.targetId), sid);
        }
        if (
          tType === "page" ||
          tType === "iframe" ||
          tType === "worker" ||
          tType === "service_worker" ||
          tType === "shared_worker"
        ) {
          enableDomainsOnSession(sid, tType);
        }
        return;
      }

      // 1. Capture live Chathub / StreamHub WebSocket URLs containing access_token
      if (method === "Network.webSocketCreated" && typeof params?.url === "string") {
        try {
          const u = new URL(params.url);
          const tok = u.searchParams.get("access_token") || "";
          if (tok) recordSydneyToken(tok);
        } catch {
          // ignore
        }
        return;
      }

      // 2. Track Entra token requests & passive Substrate Authorization headers
      if (method === "Network.requestWillBeSent" && params?.request?.url) {
        const reqUrl = String(params.request.url);
        const hdrs = params.request.headers || {};
        const authHdr = String(
          hdrs.Authorization || hdrs.authorization || "",
        ).trim();
        if (authHdr.startsWith("Bearer eyJ")) {
          recordSydneyToken(authHdr.slice(7).trim());
        }

        if (
          reqUrl.includes("login.microsoftonline.com/") &&
          reqUrl.includes("/oauth2/v2.0/token")
        ) {
          let cid: string | undefined;
          if (typeof params.request.postData === "string") {
            try {
              const sp = new URLSearchParams(params.request.postData);
              cid = sp.get("client_id") || undefined;
            } catch {
              // ignore
            }
          }
          tokenRequestMeta.set(String(params.requestId), {
            url: reqUrl,
            clientId: cid,
            sessionId,
          });
        }
        return;
      }

      // 3. Read completed Entra /oauth2/v2.0/token JSON responses to capture FOCI refresh_token + Sydney JWT
      if (method === "Network.loadingFinished" && params?.requestId) {
        const meta = tokenRequestMeta.get(String(params.requestId));
        if (meta && transport && !transport.isClosed()) {
          tokenRequestMeta.delete(String(params.requestId));
          transport
            .send(
              "Network.getResponseBody",
              { requestId: String(params.requestId) },
              meta.sessionId || sessionId,
              3000,
            )
            .then((bodyRes) => {
              const raw = bodyRes?.base64Encoded
                ? Buffer.from(String(bodyRes.body || ""), "base64").toString(
                    "utf8",
                  )
                : String(bodyRes?.body || "");
              if (!raw.trim().startsWith("{")) return;
              const data = JSON.parse(raw);
              let tidFromUrl: string | undefined;
              const tm = /login\.microsoftonline\.com\/([^/?#]+)\//i.exec(
                meta.url,
              );
              if (tm?.[1] && GUID_RE.test(tm[1])) {
                tidFromUrl = tm[1];
              }
              if (typeof data.access_token === "string") {
                recordSydneyToken(data.access_token);
                const c = decodeJwtPayloadLoose(data.access_token);
                if (c?.tid && GUID_RE.test(c.tid)) tidFromUrl = c.tid;
              }
              if (typeof data.refresh_token === "string") {
                recordRefreshToken(
                  data.refresh_token,
                  meta.clientId,
                  tidFromUrl,
                );
              }
            })
            .catch(() => {});
        }
        return;
      }

      // 4. Intercept silent/interactive PKCE callback on /spalanding, /landingv2, or /oauth2/nativeclient
      if (method === "Fetch.requestPaused" && params?.requestId && sessionId) {
        const reqUrl = String(params?.request?.url || "");
        const parsed = parseNativeClientRedirectUrl(reqUrl);
        const isSpaCallback =
          reqUrl.startsWith("https://copilot.cloud.microsoft/spalanding") ||
          reqUrl.startsWith("https://m365.cloud.microsoft/spalanding");
        if ((parsed || isSpaCallback) && transport && !transport.isClosed()) {
          if (
            parsed?.code &&
            parsed.state &&
            silentPkceState &&
            timingSafeStringEqual(parsed.state, silentPkceState)
          ) {
            captured.pkceCode = parsed.code;
            captured.pkceVerifier = silentPkceVerifier;
            silentPkceFinished = true;
          } else if (parsed?.error) {
            captured.silentPkceDiagnostic = formatEntraOAuthError(parsed);
            if (options.headless) {
              silentPkceFinished = true;
            }
          }
          transport
            .send(
              "Fetch.fulfillRequest",
              {
                requestId: params.requestId,
                responseCode: 200,
                responseHeaders: [
                  { name: "Content-Type", value: "text/html; charset=utf-8" },
                ],
                body: Buffer.from(
                  "<html><body><p>Microsoft 365 Copilot sign-in captured. Completing token exchange...</p></body></html>",
                ).toString("base64"),
              },
              sessionId,
            )
            .catch(() => {});
          return;
        }
        if (transport && !transport.isClosed()) {
          transport
            .send(
              "Fetch.continueRequest",
              { requestId: params.requestId },
              sessionId,
            )
            .catch(() => {});
        }
      }
    });

    await transport
      .send("Target.setDiscoverTargets", { discover: true })
      .catch(() => {});
    await transport
      .send("Target.setAutoAttach", {
        autoAttach: true,
        waitForDebuggerOnStart: false,
        flatten: true,
      })
      .catch(() => {});

    const startTime = Date.now();
    const maxWaitMs = options.headless ? 22_000 : 5 * 60 * 1000;

    while (!cancelled && Date.now() - startTime < maxWaitMs) {
      const procExited = !proc || proc.killed || proc.exitCode !== null;
      if (
        transport.isClosed() ||
        (procExited && Date.now() - startTime > 3000)
      ) {
        break;
      }

      try {
        const targetRes = await transport
          .send("Target.getTargets", {})
          .catch(() => null);
        const targets: Array<{ targetId: string; type: string; url: string }> =
          Array.isArray(targetRes?.targetInfos) ? targetRes.targetInfos : [];

        for (const t of targets) {
          if (
            (t.type !== "page" && t.type !== "iframe") ||
            !t.targetId ||
            t.url.startsWith("edge://") ||
            t.url.startsWith("chrome://") ||
            t.url.startsWith("brave://") ||
            t.url.startsWith("devtools://") ||
            t.url.startsWith("chrome-extension://")
          ) {
            continue;
          }

          let sid = attachedSessions.get(t.targetId);
          if (!sid) {
            const attached = await transport
              .send("Target.attachToTarget", {
                targetId: t.targetId,
                flatten: true,
              })
              .catch(() => null);
            if (attached?.sessionId) {
              sid = String(attached.sessionId);
              attachedSessions.set(t.targetId, sid);
            }
          }
          if (!sid) continue;
          enableDomainsOnSession(sid, t.type);

          if (t.type !== "page") continue;

          let parsedUrl: URL | undefined;
          try {
            parsedUrl = new URL(t.url);
          } catch {
            continue;
          }
          const host = parsedUrl.hostname.toLowerCase();
          const pathLower = parsedUrl.pathname.toLowerCase();

          // Pre-fill separate M365 username once on Microsoft Entra login page
          if (host === "login.microsoftonline.com") {
            signedInWebSince = 0;
            if (userEmail && !options.headless) {
              await prefillEntraEmail(transport, sid, userEmail);
            }
            continue;
          }

          // Once on copilot.cloud.microsoft or m365.cloud.microsoft
          if (M365_WEB_CHAT_HOSTS.has(host)) {
            captured.webOrigin = parsedUrl.origin;

            // Check if page landed on /spalanding#code=... or #error=... from Web SPA Broker (brk-multihub)
            if (pathLower.startsWith("/spalanding") || pathLower.startsWith("/landingv2")) {
              const hrefRes = await transport
                .send(
                  "Runtime.evaluate",
                  { expression: "window.location.href", returnByValue: true },
                  sid,
                  3000,
                )
                .catch(() => null);
              const liveHref =
                typeof hrefRes?.result?.value === "string"
                  ? hrefRes.result.value
                  : t.url;
              const parsedRedirect = parseNativeClientRedirectUrl(liveHref);
              if (parsedRedirect?.code) {
                if (
                  !silentPkceState ||
                  !parsedRedirect.state ||
                  timingSafeStringEqual(parsedRedirect.state, silentPkceState)
                ) {
                  const brkLandingUri = `${parsedUrl.origin}/spalanding`;
                  captured.pkceCode = parsedRedirect.code;
                  captured.pkceVerifier = silentPkceVerifier;
                  captured.pkceRedirectUri = "brk-multihub://outlook.office.com";
                  captured.pkceBrkClientId = "4765445b-32c6-49b0-83e6-1d93765276ca";
                  captured.pkceBrkRedirectUri = brkLandingUri;

                  // Exchange authorization code directly inside the browser origin so Origin header & cookies match
                  if (silentPkceVerifier) {
                    const tidForToken = captured.tenantId && GUID_RE.test(captured.tenantId)
                      ? captured.tenantId
                      : "organizations";
                    const exchangeExpr = `(async function() {
                      try {
                        const form = new URLSearchParams({
                          client_id: "c0ab8ce9-e9a0-42e7-b064-33d422df41f1",
                          redirect_uri: "brk-multihub://outlook.office.com",
                          scope: "https://substrate.office.com/sydney/.default openid profile offline_access",
                          code: ${JSON.stringify(parsedRedirect.code)},
                          code_verifier: ${JSON.stringify(silentPkceVerifier)},
                          grant_type: "authorization_code",
                          client_info: "1",
                          brk_client_id: "4765445b-32c6-49b0-83e6-1d93765276ca",
                          brk_redirect_uri: ${JSON.stringify(brkLandingUri)}
                        });
                        const r = await fetch("https://login.microsoftonline.com/" + ${JSON.stringify(tidForToken)} + "/oauth2/v2.0/token", {
                          method: "POST",
                          headers: { "Content-Type": "application/x-www-form-urlencoded;charset=utf-8" },
                          body: form.toString()
                        });
                        if (!r.ok) return "";
                        const j = await r.json();
                        return JSON.stringify({
                          access_token: j.access_token || "",
                          refresh_token: j.refresh_token || ""
                        });
                      } catch {
                        return "";
                      }
                    })()`;
                    const exRes = await transport
                      .send(
                        "Runtime.evaluate",
                        {
                          expression: exchangeExpr,
                          awaitPromise: true,
                          returnByValue: true,
                        },
                        sid,
                        8000,
                      )
                      .catch(() => null);
                    if (typeof exRes?.result?.value === "string" && exRes.result.value) {
                      try {
                        const exJson = JSON.parse(exRes.result.value);
                        if (exJson.access_token) {
                          recordSydneyToken(exJson.access_token);
                        }
                        if (exJson.refresh_token) {
                          recordRefreshToken(
                            exJson.refresh_token,
                            "c0ab8ce9-e9a0-42e7-b064-33d422df41f1",
                            captured.tenantId,
                          );
                        }
                      } catch {
                        // ignore
                      }
                    }
                  }
                  silentPkceFinished = true;
                  break;
                }
              } else if (parsedRedirect?.error) {
                captured.silentPkceDiagnostic = formatEntraOAuthError(parsedRedirect);
                if (
                  !options.headless &&
                  !interactivePkceFallbackAttempted &&
                  options.silentPkceBuilder
                ) {
                  interactivePkceFallbackAttempted = true;
                  const tid = captured.tenantId || "organizations";
                  const pkceReq = options.silentPkceBuilder(tid, {
                    loginHint: captured.msalLoginHint || captured.userEmail || userEmail,
                    anchorMailbox: captured.accountId ? `Oid:${captured.accountId}` : undefined,
                    interactive: true,
                  });
                  silentPkceState = pkceReq.state;
                  silentPkceVerifier = pkceReq.codeVerifier;
                  await transport
                    .send("Page.navigate", { url: pkceReq.authorizeUrl }, sid)
                    .catch(() => {});
                  continue;
                }
                if (options.headless) {
                  silentPkceFinished = true;
                  break;
                }
              }
            }

            // If redirected to unauthenticated /home marketing page, trigger login or silent broker flow
            if (pathLower.startsWith("/home")) {
              signedInWebSince = 0;
              if (homePageSince === 0) {
                homePageSince = Date.now();
              } else if (Date.now() - homePageSince > 1800) {
                homePageSince = Date.now();
                if (!options.headless && options.silentPkceBuilder && !silentPkceAttempted) {
                  silentPkceAttempted = true;
                  const tid = captured.tenantId || "organizations";
                  const pkceReq = options.silentPkceBuilder(tid, {
                    loginHint: captured.msalLoginHint || captured.userEmail || userEmail,
                    anchorMailbox: captured.accountId ? `Oid:${captured.accountId}` : undefined,
                    interactive: false,
                  });
                  silentPkceState = pkceReq.state;
                  silentPkceVerifier = pkceReq.codeVerifier;
                  await transport
                    .send(
                      "Fetch.enable",
                      {
                        patterns: [
                          { urlPattern: "https://copilot.cloud.microsoft/spalanding*", requestStage: "Request" },
                          { urlPattern: "https://m365.cloud.microsoft/spalanding*", requestStage: "Request" },
                          { urlPattern: "https://login.microsoftonline.com/common/oauth2/nativeclient*", requestStage: "Request" },
                        ],
                      },
                      sid,
                    )
                    .catch(() => {});
                  await transport
                    .send("Page.navigate", { url: pkceReq.authorizeUrl }, sid)
                    .catch(() => {});
                } else if (!options.headless) {
                  await transport
                    .send("Page.navigate", { url: `${parsedUrl.origin}/login` }, sid)
                    .catch(() => {});
                }
              }
            } else {
              homePageSince = 0;
            }

            // A) Scan browser localStorage, sessionStorage & window.__m365BridgeCaptured for MSAL tokens & account info
            const storageScan = await transport
              .send(
                "Runtime.evaluate",
                {
                  expression: `
                    (function() {
                      const out = {
                        sydneyTokens: [],
                        refreshTokens: [],
                        hydrated: null,
                        msalAccount: null
                      };
                      const nowSec = Math.floor(Date.now() / 1000) + 60;
                      if (window.__m365BridgeCaptured) {
                        if (Array.isArray(window.__m365BridgeCaptured.sydneyTokens)) {
                          out.sydneyTokens.push(...window.__m365BridgeCaptured.sydneyTokens);
                        }
                        if (Array.isArray(window.__m365BridgeCaptured.refreshTokens)) {
                          out.refreshTokens.push(...window.__m365BridgeCaptured.refreshTokens);
                        }
                      }
                      const scanStore = (st) => {
                        if (!st) return;
                        const expiredKeys = [];
                        for (let i = 0; i < st.length; i++) {
                          const k = st.key(i);
                          if (!k) continue;
                          const v = st.getItem(k);
                          if (!v || v.length < 30 || v.length > 100000) continue;
                          if (v[0] === '{') {
                            try {
                              const obj = JSON.parse(v);
                              const ctype = String(obj.credentialType || '').toLowerCase();
                              if (ctype === 'accesstoken' && typeof obj.secret === 'string' && obj.secret.startsWith('eyJ')) {
                                if (obj.expiresOn && Number(obj.expiresOn) <= nowSec) {
                                  expiredKeys.push(k);
                                  continue;
                                }
                                const tgt = String(obj.target || '').toLowerCase();
                                if (tgt.includes('sydney') || tgt.includes('m365chat')) {
                                  out.sydneyTokens.push(obj.secret);
                                }
                              } else if (ctype === 'refreshtoken' && typeof obj.secret === 'string' && obj.secret.length > 30) {
                                if (obj.expiresOn && Number(obj.expiresOn) <= nowSec) {
                                  expiredKeys.push(k);
                                  continue;
                                }
                                out.refreshTokens.push({
                                  secret: obj.secret,
                                  clientId: obj.clientId || '',
                                  realm: obj.realm || '',
                                  expiresOn: obj.expiresOn || ''
                                });
                              } else if ((obj.authorityType === 'MSSTS' || (typeof obj.homeAccountId === 'string' && obj.homeAccountId.includes('.'))) && !out.msalAccount) {
                                out.msalAccount = {
                                  homeAccountId: obj.homeAccountId || '',
                                  localAccountId: obj.localAccountId || '',
                                  tenantId: obj.realm || obj.tenantId || '',
                                  username: obj.username || '',
                                  loginHint: obj.loginHint || ''
                                };
                              }
                            } catch {}
                          }
                        }
                        for (const ek of expiredKeys) {
                          try { st.removeItem(ek); } catch {}
                        }
                      };
                      try { scanStore(window.localStorage); } catch {}
                      try { scanStore(window.sessionStorage); } catch {}
                      try {
                        const r = window.__staticRouterHydrationData?.loaderData?.root;
                        if (r) out.hydrated = r;
                      } catch {}
                      return JSON.stringify(out);
                    })()
                  `,
                  returnByValue: true,
                },
                sid,
                4000,
              )
              .catch(() => null);

            if (typeof storageScan?.result?.value === "string") {
              try {
                const parsedScan = JSON.parse(storageScan.result.value);
                if (Array.isArray(parsedScan.sydneyTokens)) {
                  for (const tok of parsedScan.sydneyTokens) {
                    recordSydneyToken(tok);
                  }
                }
                if (Array.isArray(parsedScan.refreshTokens)) {
                  for (const rt of parsedScan.refreshTokens) {
                    recordRefreshToken(rt.secret, rt.clientId, rt.realm, rt.expiresOn);
                  }
                }
                if (parsedScan.msalAccount) {
                  const ma = parsedScan.msalAccount;
                  let oid = String(ma.localAccountId || "");
                  let tid = String(ma.tenantId || "");
                  if ((!oid || !tid) && typeof ma.homeAccountId === "string" && ma.homeAccountId.includes(".")) {
                    const [o, tPart] = ma.homeAccountId.split(".");
                    oid = oid || o;
                    tid = tid || tPart;
                  }
                  if (GUID_RE.test(oid) && GUID_RE.test(tid)) {
                    if (!captured.accountId) captured.accountId = `${oid}@${tid}`;
                    if (!captured.tenantId) captured.tenantId = tid;
                  }
                  if (typeof ma.username === "string" && ma.username && !captured.userEmail) {
                    captured.userEmail = ma.username;
                  }
                  if (typeof ma.loginHint === "string" && ma.loginHint) {
                    captured.msalLoginHint = ma.loginHint;
                  }
                }
                if (parsedScan.hydrated) {
                  const extInfo = extractLivePickerItemsFromObject(
                    parsedScan.hydrated,
                  );
                  if (extInfo.accountId) captured.accountId = extInfo.accountId;
                  if (extInfo.userEmail && !captured.userEmail) {
                    captured.userEmail = extInfo.userEmail;
                  }
                  if (extInfo.items.length > 0) {
                    captured.livePickerItems = extInfo.items;
                  }
                }
              } catch {
                // ignore parse error
              }
            }

            // B) Fetch live licensed model picker from RefreshNavPane / SSR bootstrap if not yet captured
            if (
              !pathLower.startsWith("/spalanding") &&
              !pathLower.startsWith("/home") &&
              (!captured.livePickerItems ||
                captured.livePickerItems.length === 0)
            ) {
              const pickerFetch = await transport
                .send(
                  "Runtime.evaluate",
                  {
                    expression: `
                      (async function() {
                        if (document.readyState !== 'complete') return "";
                        try {
                          const r = await fetch('/resources/app-shell-action', {
                            method: 'POST',
                            credentials: 'include',
                            headers: { 'Accept': 'application/json', 'Content-Type': 'application/json' },
                            body: JSON.stringify({ action: 'RefreshNavPane' })
                          });
                          if (r.ok) {
                            const txt = await r.text();
                            if (txt && txt.trim().startsWith('{')) {
                              return JSON.stringify({ kind: 'json', body: txt });
                            }
                          }
                        } catch {}
                        try {
                          const h = await fetch(location.origin + '/chat/', { credentials: 'include' });
                          if (h.ok) {
                            const html = await h.text();
                            if (html && html.includes('__staticRouterHydrationData')) {
                              return JSON.stringify({ kind: 'html', body: html.slice(0, 2000000) });
                            }
                          }
                        } catch {}
                        return "";
                      })()
                    `,
                    awaitPromise: true,
                    returnByValue: true,
                  },
                  sid,
                  8000,
                )
                .catch(() => null);

              if (typeof pickerFetch?.result?.value === "string" && pickerFetch.result.value) {
                try {
                  const env = JSON.parse(pickerFetch.result.value);
                  const extracted =
                    env.kind === "json"
                      ? extractLivePickerItemsFromObject(JSON.parse(env.body))
                      : extractLivePickerFromHtml(String(env.body || ""));
                  if (extracted.accountId) {
                    captured.accountId = extracted.accountId;
                    const parts = extracted.accountId.split("@");
                    if (parts[1] && GUID_RE.test(parts[1])) {
                      captured.tenantId = parts[1];
                    }
                  }
                  if (extracted.userEmail && !captured.userEmail) {
                    captured.userEmail = extracted.userEmail;
                  }
                  if (extracted.items.length > 0) {
                    captured.livePickerItems = extracted.items;
                  }
                } catch {
                  // ignore
                }
              }
            }

            // C) Capture secure web session cookies (`OhpAuth*`, `OhpToken`, `SSRUserType`)
            if (!captured.webCookies) {
              const cookieRes = await transport
                .send(
                  "Network.getCookies",
                  {
                    urls: [
                      "https://copilot.cloud.microsoft/",
                      "https://m365.cloud.microsoft/",
                    ],
                  },
                  sid,
                )
                .catch(() => null);
              const cookieList: any[] = Array.isArray(cookieRes?.cookies)
                ? cookieRes.cookies
                : [];
              const relevant = cookieList.filter(
                (c) =>
                  c?.secure === true &&
                  M365_WEB_COOKIE_ALLOW.test(String(c.name || "")),
              );
              if (relevant.some((c) => /^OhpAuth/i.test(String(c.name)))) {
                const seenNames = new Set<string>();
                captured.webCookies = relevant
                  .filter((c) => {
                    if (seenNames.has(c.name)) return false;
                    seenNames.add(c.name);
                    return true;
                  })
                  .map((c) => `${c.name}=${c.value}`)
                  .join("; ");
              }
            }

            if (
              !pathLower.startsWith("/home") &&
              !pathLower.startsWith("/login") &&
              (captured.webCookies || captured.accountId)
            ) {
              if (signedInWebSince === 0) {
                signedInWebSince = Date.now();
              }
            }

            const elapsedOnWeb = signedInWebSince > 0 ? Date.now() - signedInWebSince : 0;
            const hasUsableToken = Boolean(
              captured.sydneyAccessToken ||
                captured.refreshToken ||
                captured.pkceCode,
            );
            const hasPickerOrSettled =
              Boolean(captured.livePickerItems?.length) ||
              elapsedOnWeb > 6000 ||
              Boolean(options.headless);

            // If we have a usable token + live picker (or settled), close cleanly and return!
            if (hasUsableToken && hasPickerOrSettled && (elapsedOnWeb > 1200 || options.headless)) {
              await transport.send("Browser.close", {}).catch(() => {});
              killProc();
              return captured;
            }

            // D) Mint Sydney token via Web SPA Broker (`brk-multihub` -> `/spalanding`) inside the
            // authenticated browser session (bypasses `AADSTS530084` nativeclient Token Protection).
            const readyForBrokerPkce =
              options.headless
                ? Date.now() - startTime > 1200
                : elapsedOnWeb > 2200 && Boolean(captured.webCookies || captured.accountId);

            if (
              !hasUsableToken &&
              !silentPkceAttempted &&
              readyForBrokerPkce &&
              options.silentPkceBuilder
            ) {
              silentPkceAttempted = true;
              const tid = captured.tenantId || "organizations";
              const pkceReq = options.silentPkceBuilder(tid, {
                loginHint: captured.msalLoginHint || captured.userEmail || userEmail,
                anchorMailbox: captured.accountId ? `Oid:${captured.accountId}` : undefined,
                interactive: false,
              });
              silentPkceState = pkceReq.state;
              silentPkceVerifier = pkceReq.codeVerifier;

              await transport
                .send(
                  "Fetch.enable",
                  {
                    patterns: [
                      {
                        urlPattern: "https://copilot.cloud.microsoft/spalanding*",
                        requestStage: "Request",
                      },
                      {
                        urlPattern: "https://m365.cloud.microsoft/spalanding*",
                        requestStage: "Request",
                      },
                      {
                        urlPattern:
                          "https://login.microsoftonline.com/common/oauth2/nativeclient*",
                        requestStage: "Request",
                      },
                    ],
                  },
                  sid,
                )
                .catch(() => {});
              await transport
                .send("Page.navigate", { url: pkceReq.authorizeUrl }, sid)
                .catch(() => {});
            }
          }
        }
      } catch {
        if (procExited && Date.now() - startTime > 3000) {
          break;
        }
      }

      if (silentPkceFinished) {
        await transport.send("Browser.close", {}).catch(() => {});
        killProc();
        return captured;
      }

      await new Promise((r) => setTimeout(r, 850));
    }

    killProc();
    if (
      captured.sydneyAccessToken ||
      captured.refreshToken ||
      captured.pkceCode ||
      captured.livePickerItems?.length
    ) {
      return captured;
    }
    return undefined;
  })();

  return { promise, cancel: killProc };
}

async function prefillEntraEmail(
  transport: CdpPipeTransport,
  sessionId: string,
  userEmail: string,
): Promise<void> {
  const autoFillExpr = `
    (function() {
      if (window.__m365CopilotEmailAutoFilled) return;
      const email = ${JSON.stringify(userEmail)};
      const candidates = document.querySelectorAll('input[name="loginfmt"], input[type="email"]');
      for (const el of candidates) {
        if (!el || el.type === 'password' || el.offsetParent === null) continue;
        if (!el.value) {
          const nativeSetter = Object.getOwnPropertyDescriptor(window.HTMLInputElement.prototype, 'value')?.set;
          if (nativeSetter) {
            nativeSetter.call(el, email);
          } else {
            el.value = email;
          }
          el.dispatchEvent(new Event('input', { bubbles: true }));
          el.dispatchEvent(new Event('change', { bubbles: true }));
        }
        window.__m365CopilotEmailAutoFilled = true;
        break;
      }
    })()
  `;
  await transport
    .send("Runtime.evaluate", { expression: autoFillExpr }, sessionId)
    .catch(() => {});
}

/**
 * Direct PKCE fallback capture using `Fetch.enable` on `nativeclient` (prevents `/common/wrongplace` bounce),
 * timing-safe CSRF state check, and full `error_subcode` + `error_description` reporting.
 */
export function startM365PkceBrowserCapture(
  browserExe: string,
  authorizeUrl: string,
  expectedState: string,
  userEmail: string,
): M365PkceBrowserCaptureSession {
  let proc: ChildProcess | undefined;
  let transport: CdpPipeTransport | undefined;
  let cancelled = false;

  const killProc = () => {
    cancelled = true;
    if (transport) {
      try {
        transport.close();
      } catch {
        // ignore
      }
      transport = undefined;
    }
    if (proc) {
      try {
        proc.kill();
      } catch {
        // ignore
      }
      proc = undefined;
    }
  };

  const promise = (async (): Promise<{ code: string } | undefined> => {
    const profileDir = path.join(getExtensionHomeDir(), "browser-profile");
    fs.mkdirSync(profileDir, { recursive: true, mode: 0o700 });

    const args = buildM365ChromiumLaunchArgs(profileDir, "about:blank");
    proc = spawn(browserExe, args, {
      detached: false,
      stdio: ["ignore", "ignore", "ignore", "pipe", "pipe"],
    });

    const pipeWrite = proc.stdio[3] as Writable | null | undefined;
    const pipeRead = proc.stdio[4] as Readable | null | undefined;
    if (!pipeWrite || !pipeRead) {
      killProc();
      return undefined;
    }

    transport = new CdpPipeTransport(pipeWrite, pipeRead);
    const attachedSessions = new Map<string, string>();
    const enabledSessions = new Set<string>();

    let capturedCode: string | undefined;
    let capturedError: Error | undefined;
    let navigatedInitial = false;

    const inspectCandidateUrl = (candidateUrl?: string) => {
      if (!candidateUrl || capturedCode || capturedError) return;
      const parsed = parseNativeClientRedirectUrl(candidateUrl);
      if (!parsed) return;
      if (parsed.state && !timingSafeStringEqual(parsed.state, expectedState)) {
        return;
      }
      if (parsed.error) {
        capturedError = new Error(formatEntraOAuthError(parsed));
        return;
      }
      if (
        parsed.code &&
        parsed.state &&
        timingSafeStringEqual(parsed.state, expectedState)
      ) {
        capturedCode = parsed.code;
      }
    };

    const enableDomainsOnSession = (sessionId: string) => {
      if (!transport || transport.isClosed() || enabledSessions.has(sessionId)) {
        return;
      }
      enabledSessions.add(sessionId);
      transport.send("Network.enable", {}, sessionId).catch(() => {});
      transport.send("Page.enable", {}, sessionId).catch(() => {});
      transport
        .send(
          "Fetch.enable",
          {
            patterns: [
              {
                urlPattern: "https://copilot.cloud.microsoft/spalanding*",
                requestStage: "Request",
              },
              {
                urlPattern: "https://m365.cloud.microsoft/spalanding*",
                requestStage: "Request",
              },
              {
                urlPattern:
                  "https://login.microsoftonline.com/common/oauth2/nativeclient*",
                requestStage: "Request",
              },
            ],
          },
          sessionId,
        )
        .catch(() => {});
    };

    transport.onEvent((method, params, sessionId) => {
      if (method === "Target.attachedToTarget" && params?.sessionId) {
        const sid = String(params.sessionId);
        if (params?.targetInfo?.targetId) {
          attachedSessions.set(String(params.targetInfo.targetId), sid);
        }
        if (params?.targetInfo?.type === "page") {
          enableDomainsOnSession(sid);
        }
        return;
      }

      if (method === "Fetch.requestPaused" && params?.requestId && sessionId) {
        const reqUrl = String(params?.request?.url || "");
        inspectCandidateUrl(reqUrl);
        if (transport && !transport.isClosed()) {
          transport
            .send(
              "Fetch.fulfillRequest",
              {
                requestId: params.requestId,
                responseCode: 200,
                responseHeaders: [
                  { name: "Content-Type", value: "text/html; charset=utf-8" },
                ],
                body: Buffer.from(
                  "<p>Sign-in callback received. Return to VS Code.</p>",
                ).toString("base64"),
              },
              sessionId,
            )
            .catch(() => {});
        }
        return;
      }

      if (method === "Network.requestWillBeSent") {
        inspectCandidateUrl(params?.request?.url);
      }
    });

    await transport
      .send("Target.setDiscoverTargets", { discover: true })
      .catch(() => {});
    await transport
      .send("Target.setAutoAttach", {
        autoAttach: true,
        waitForDebuggerOnStart: false,
        flatten: true,
      })
      .catch(() => {});

    const startTime = Date.now();
    const maxWaitMs = 5 * 60 * 1000;

    while (!cancelled && Date.now() - startTime < maxWaitMs) {
      if (capturedError) {
        await transport.send("Browser.close", {}).catch(() => {});
        killProc();
        throw capturedError;
      }

      if (capturedCode) {
        await transport.send("Browser.close", {}).catch(() => {});
        killProc();
        return { code: capturedCode };
      }

      const procExited = !proc || proc.killed || proc.exitCode !== null;
      if (
        transport.isClosed() ||
        (procExited && Date.now() - startTime > 3000)
      ) {
        break;
      }

      try {
        const targetRes = await transport
          .send("Target.getTargets", {})
          .catch(() => null);
        const targets: Array<{ targetId: string; type: string; url: string }> =
          Array.isArray(targetRes?.targetInfos) ? targetRes.targetInfos : [];

        for (const t of targets) {
          if (
            t.type !== "page" ||
            !t.targetId ||
            t.url.startsWith("edge://") ||
            t.url.startsWith("chrome://") ||
            t.url.startsWith("brave://") ||
            t.url.startsWith("devtools://")
          ) {
            continue;
          }

          let sid = attachedSessions.get(t.targetId);
          if (!sid) {
            const attached = await transport
              .send("Target.attachToTarget", {
                targetId: t.targetId,
                flatten: true,
              })
              .catch(() => null);
            if (attached?.sessionId) {
              sid = String(attached.sessionId);
              attachedSessions.set(t.targetId, sid);
            }
          }
          if (!sid) continue;
          enableDomainsOnSession(sid);

          if (!navigatedInitial) {
            navigatedInitial = true;
            await transport
              .send("Page.navigate", { url: authorizeUrl }, sid)
              .catch(() => {});
          }

          if (
            t.url.startsWith("https://copilot.cloud.microsoft/spalanding") ||
            t.url.startsWith("https://m365.cloud.microsoft/spalanding")
          ) {
            const hrefRes = await transport
              .send(
                "Runtime.evaluate",
                { expression: "window.location.href", returnByValue: true },
                sid,
                2500,
              )
              .catch(() => null);
            if (typeof hrefRes?.result?.value === "string") {
              inspectCandidateUrl(hrefRes.result.value);
            }
          }

          if (
            userEmail &&
            t.url.toLowerCase().includes("login.microsoftonline.com")
          ) {
            await prefillEntraEmail(transport, sid, userEmail);
          }
        }
      } catch {
        if (procExited && Date.now() - startTime > 3000) {
          break;
        }
      }

      await new Promise((r) => setTimeout(r, 600));
    }

    killProc();
    return undefined;
  })();

  return { promise, cancel: killProc };
}
