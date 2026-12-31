import * as vscode from "vscode";
import * as crypto from "crypto";
import * as fs from "fs";
import * as path from "path";
import {
  findChromiumBrowserExecutable,
  parseNativeClientRedirectUrl,
  startM365WebSignInCapture,
  timingSafeStringEqual,
  M365LivePickerItem,
  M365WebSignInCaptureSession,
  M365PkceBrowserCaptureSession,
} from "./M365CdpClient";
import { M365Transport, isApprovedM365Host } from "../engine/M365Transport";
import { getExtensionHomeDir } from "../utils/idePaths";

export const AUTH_PROVIDER_ID = "m365-copilot-bridge";
export const AUTH_PROVIDER_LABEL = "Microsoft 365 Copilot";

/**
 * Microsoft first-party Office Web Copilot public client ID (`m365.cloud.microsoft`)
 * and M365 Portal SPA FOCI broker client ID (`4765445b-...`, same token family).
 */
export const M365_CLIENT_ID = "c0ab8ce9-e9a0-42e7-b064-33d422df41f1";
export const M365_PORTAL_SPA_CLIENT_ID = "4765445b-32c6-49b0-83e6-1d93765276ca";
export const M365_AUTHORITY_BASE = "https://login.microsoftonline.com/common";
export const M365_ORG_AUTHORITY_BASE =
  "https://login.microsoftonline.com/organizations";
export const M365_AUTHORIZE_ENDPOINT = `${M365_ORG_AUTHORITY_BASE}/oauth2/v2.0/authorize`;
export const M365_TOKEN_ENDPOINT = `${M365_AUTHORITY_BASE}/oauth2/v2.0/token`;
export const M365_REDIRECT_URI = `${M365_AUTHORITY_BASE}/oauth2/nativeclient`;
export const M365_BROKER_REDIRECT_URI = "brk-multihub://outlook.office.com";
export const M365_SPA_LANDING_REDIRECT_URI =
  "https://copilot.cloud.microsoft/spalanding";
export const M365_WEB_ORIGIN = "https://copilot.cloud.microsoft";

export const M365_SYDNEY_DEFAULT_SCOPES =
  "openid profile offline_access https://substrate.office.com/sydney/.default";
export const M365_SYDNEY_SCOPES =
  "openid profile offline_access https://substrate.office.com/sydney/M365Chat.Read https://substrate.office.com/sydney/sydney.readwrite";
export const M365_PICKER_SCOPES =
  "openid profile offline_access https://m365.cloud.microsoft/v2/M365Copilot.Read.All";

const ACCESS_TOKEN_SECRET = "m365CopilotBridge.accessToken";
const REFRESH_TOKEN_SECRET = "m365CopilotBridge.refreshToken";
const OAUTH_CLIENT_ID_SECRET = "m365CopilotBridge.oauthClientId";
const TENANT_ID_SECRET = "m365CopilotBridge.tenantId";
const WEB_COOKIES_SECRET = "m365CopilotBridge.webCookies";
const EXPIRES_AT_SECRET = "m365CopilotBridge.expiresAt";
const CHATHUB_PATH_SECRET = "m365CopilotBridge.chathubPath";
const USER_EMAIL_SECRET = "m365CopilotBridge.userEmail";

const GUID_RE =
  /^[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}$/i;

const WATCHED_SECRET_KEYS = new Set([
  ACCESS_TOKEN_SECRET,
  REFRESH_TOKEN_SECRET,
  OAUTH_CLIENT_ID_SECRET,
  TENANT_ID_SECRET,
  WEB_COOKIES_SECRET,
  EXPIRES_AT_SECRET,
  CHATHUB_PATH_SECRET,
  USER_EMAIL_SECRET,
]);

export interface M365JwtClaims {
  oid?: string;
  tid?: string;
  upn?: string;
  preferred_username?: string;
  email?: string;
  name?: string;
  exp?: number;
}

export interface ActiveM365Credentials {
  accessToken: string;
  oid: string;
  tid: string;
  chathubPath: string;
  userEmail?: string;
  hasRefreshToken: boolean;
}

export function decodeJwtClaims(token: string): M365JwtClaims {
  if (!token || typeof token !== "string") {
    return {};
  }
  const parts = token.split(".");
  if (parts.length < 2) {
    return {};
  }
  try {
    const base64 = parts[1].replace(/-/g, "+").replace(/_/g, "/");
    const padded = base64 + "=".repeat((4 - (base64.length % 4)) % 4);
    const decoded = Buffer.from(padded, "base64").toString("utf8");
    const obj = JSON.parse(decoded);
    return obj && typeof obj === "object" ? obj : {};
  } catch {
    return {};
  }
}

function base64UrlEncode(buf: Buffer): string {
  return buf
    .toString("base64")
    .replace(/\+/g, "-")
    .replace(/\//g, "_")
    .replace(/=+$/g, "");
}

export function generatePkcePair(): {
  codeVerifier: string;
  codeChallenge: string;
  state: string;
} {
  const codeVerifier = base64UrlEncode(crypto.randomBytes(32));
  const codeChallenge = base64UrlEncode(
    crypto.createHash("sha256").update(codeVerifier).digest(),
  );
  const state = crypto.randomBytes(20).toString("hex");
  return { codeVerifier, codeChallenge, state };
}

export function buildM365AuthorizeUrl(params: {
  codeChallenge: string;
  state: string;
  loginHint?: string;
  prompt?: "login" | "select_account" | "none";
  tenantId?: string;
  scope?: string;
  useWebBroker?: boolean;
  brkRedirectUri?: string;
  anchorMailbox?: string;
}): string {
  const authority =
    params.tenantId && GUID_RE.test(params.tenantId)
      ? `https://login.microsoftonline.com/${params.tenantId}/oauth2/v2.0/authorize`
      : M365_AUTHORIZE_ENDPOINT;

  const useWebBroker = params.useWebBroker !== false;
  if (useWebBroker) {
    const q = new URLSearchParams({
      client_id: M365_CLIENT_ID,
      scope: params.scope || M365_SYDNEY_DEFAULT_SCOPES,
      redirect_uri: M365_BROKER_REDIRECT_URI,
      "client-request-id": crypto.randomUUID(),
      response_mode: "fragment",
      client_info: "1",
      clidata: "1",
      nonce: crypto.randomUUID(),
      state: params.state,
      brk_client_id: M365_PORTAL_SPA_CLIENT_ID,
      brk_redirect_uri: params.brkRedirectUri || M365_SPA_LANDING_REDIRECT_URI,
      "x-client-SKU": "msal.js.browser",
      "x-client-VER": "5.9.1",
      response_type: "code",
      code_challenge: params.codeChallenge,
      code_challenge_method: "S256",
      prompt: params.prompt || "select_account",
    });
    if (params.loginHint && params.loginHint.trim()) {
      q.set("login_hint", params.loginHint.trim());
    }
    if (params.anchorMailbox && params.anchorMailbox.trim()) {
      q.set("X-AnchorMailbox", params.anchorMailbox.trim());
    }
    return `${authority}?${q.toString()}`;
  }

  const q = new URLSearchParams({
    client_id: M365_CLIENT_ID,
    response_type: "code",
    redirect_uri: M365_REDIRECT_URI,
    response_mode: "query",
    scope: params.scope || M365_SYDNEY_SCOPES,
    code_challenge: params.codeChallenge,
    code_challenge_method: "S256",
    state: params.state,
    prompt: params.prompt || "select_account",
  });
  if (params.loginHint && params.loginHint.trim()) {
    q.set("login_hint", params.loginHint.trim());
  }
  return `${authority}?${q.toString()}`;
}

function isValidAccountPair(chathubPath: string): boolean {
  const parts = chathubPath.split("@");
  return parts.length === 2 && GUID_RE.test(parts[0]) && GUID_RE.test(parts[1]);
}

/**
 * Parses manual credential inputs:
 * - Full `wss://substrate.office.com/m365Copilot/Chathub/<oid>@<tid>?...&access_token=<jwt>` URL
 * - `access_token=<jwt>; chathubPath=<oid>@<tid>`
 * - Raw JWT `eyJ...` (extracting `oid` + `tid` from claims)
 */
export function parseManualWebSocketCredential(input: string): {
  accessToken: string;
  chathubPath: string;
} | null {
  const trimmed = input.trim();
  if (!trimmed) return null;

  // Case 1: Full wss:// Chathub or StreamHub URL (must target an approved Microsoft host)
  if (/^wss:\/\//i.test(trimmed)) {
    try {
      if (!isApprovedM365Host(trimmed)) {
        return null;
      }
      const u = new URL(trimmed);
      const token = u.searchParams.get("access_token") || "";
      const pathMatch = /\/(?:Chathub|StreamHub)\/([^/?#]+)/i.exec(u.pathname);
      let chathubPath = pathMatch?.[1] ? decodeURIComponent(pathMatch[1]) : "";
      if (token.startsWith("eyJ")) {
        if (!chathubPath) {
          const claims = decodeJwtClaims(token);
          if (claims.oid && claims.tid) {
            chathubPath = `${claims.oid}@${claims.tid}`;
          }
        }
        if (isValidAccountPair(chathubPath)) {
          return { accessToken: token, chathubPath };
        }
      }
    } catch {
      return null;
    }
  }

  // Case 2: Semicolon-delimited `access_token=...; chathubPath=...`
  if (trimmed.includes("access_token=")) {
    let token = "";
    let chathubPath = "";
    for (const part of trimmed.split(/[;&\n]+/)) {
      const eq = part.indexOf("=");
      if (eq < 0) continue;
      const k = part.slice(0, eq).trim().toLowerCase();
      const v = part.slice(eq + 1).trim();
      if (k === "access_token") token = v;
      if (k === "chathubpath" || k === "chathub_path") chathubPath = v;
    }
    if (token.startsWith("eyJ")) {
      if (!chathubPath) {
        const claims = decodeJwtClaims(token);
        if (claims.oid && claims.tid) {
          chathubPath = `${claims.oid}@${claims.tid}`;
        }
      }
      if (isValidAccountPair(chathubPath)) {
        return { accessToken: token, chathubPath };
      }
    }
  }

  // Case 3: Bare Sydney JWT (`eyJ...`)
  if (trimmed.startsWith("eyJ") && trimmed.split(".").length === 3) {
    const claims = decodeJwtClaims(trimmed);
    if (claims.oid && claims.tid) {
      const pair = `${claims.oid}@${claims.tid}`;
      if (isValidAccountPair(pair)) {
        return {
          accessToken: trimmed,
          chathubPath: pair,
        };
      }
    }
  }

  return null;
}

/**
 * Authentication & Session Manager for Microsoft 365 Copilot Bridge.
 *
 * Isolates the user's M365 Copilot credentials completely from the Windows OS default account
 * (`prompt=login` + isolated `--remote-debugging-pipe` profile), stores tokens strictly in
 * OS-encrypted `vscode.SecretStorage`, and silently refreshes tokens across all VS Code windows.
 */
export class M365AuthManager
  implements vscode.AuthenticationProvider, vscode.Disposable
{
  private accessToken?: string;
  private refreshToken?: string;
  private oauthClientId?: string;
  private tenantId?: string;
  private webCookies?: string;
  private expiresAt: number = 0;
  private chathubPath?: string;
  private cachedUserEmail: string = "";
  private pickerTokenCache?: { token: string; expiresAt: number };
  private lastCapturedLivePickerItems?: M365LivePickerItem[];
  private hydratedFromSecrets = false;
  private headlessProfileBootstrapAttempted = false;

  private activeCapture?:
    | M365WebSignInCaptureSession
    | M365PkceBrowserCaptureSession;
  private refreshInFlight?: Promise<string | undefined>;
  private loginInFlight?: Promise<boolean>;
  private secretChangeDisposable?: vscode.Disposable;

  private readonly onDidChangeAuthEmitter = new vscode.EventEmitter<boolean>();
  public readonly onDidChangeAuth = this.onDidChangeAuthEmitter.event;

  private readonly onDidChangeSessionsEmitter =
    new vscode.EventEmitter<vscode.AuthenticationProviderAuthenticationSessionsChangeEvent>();
  public readonly onDidChangeSessions = this.onDidChangeSessionsEmitter.event;

  constructor(private readonly secretStorage: vscode.SecretStorage) {
    if (typeof secretStorage.onDidChange === "function") {
      this.secretChangeDisposable = secretStorage.onDidChange((e) => {
        if (WATCHED_SECRET_KEYS.has(e.key)) {
          void this.reloadFromSecretStorage();
        }
      });
    }
  }

  public registerProviders(context: vscode.ExtensionContext): void {
    if (
      typeof vscode.authentication?.registerAuthenticationProvider === "function"
    ) {
      context.subscriptions.push(
        vscode.authentication.registerAuthenticationProvider(
          AUTH_PROVIDER_ID,
          AUTH_PROVIDER_LABEL,
          this,
          { supportsMultipleAccounts: false },
        ),
      );
    }
  }

  private async ensureHydrated(): Promise<void> {
    if (this.hydratedFromSecrets) return;
    await this.reloadFromSecretStorage();
    this.hydratedFromSecrets = true;
  }

  private async reloadFromSecretStorage(): Promise<void> {
    const [tok, ref, cid, tid, webCk, expStr, pathVal, emailVal] =
      await Promise.all([
        this.secretStorage.get(ACCESS_TOKEN_SECRET),
        this.secretStorage.get(REFRESH_TOKEN_SECRET),
        this.secretStorage.get(OAUTH_CLIENT_ID_SECRET),
        this.secretStorage.get(TENANT_ID_SECRET),
        this.secretStorage.get(WEB_COOKIES_SECRET),
        this.secretStorage.get(EXPIRES_AT_SECRET),
        this.secretStorage.get(CHATHUB_PATH_SECRET),
        this.secretStorage.get(USER_EMAIL_SECRET),
      ]);

    this.accessToken = tok || undefined;
    this.refreshToken = ref || undefined;
    this.oauthClientId = cid || undefined;
    this.tenantId = tid || undefined;
    this.webCookies = webCk || undefined;
    this.expiresAt = expStr ? Number(expStr) || 0 : 0;
    this.chathubPath = pathVal || undefined;
    if (emailVal) {
      this.cachedUserEmail = emailVal;
    }
  }

  public async getWebSessionCookies(): Promise<string | undefined> {
    await this.ensureHydrated();
    return this.webCookies;
  }

  public consumeCapturedLivePickerItems(): M365LivePickerItem[] | undefined {
    const items = this.lastCapturedLivePickerItems;
    this.lastCapturedLivePickerItems = undefined;
    return items && items.length > 0 ? items : undefined;
  }

  public peekCapturedLivePickerItems(): M365LivePickerItem[] | undefined {
    return this.lastCapturedLivePickerItems &&
      this.lastCapturedLivePickerItems.length > 0
      ? [...this.lastCapturedLivePickerItems]
      : undefined;
  }

  public getUserEmail(): string {
    const cfg = vscode.workspace?.getConfiguration?.("m365CopilotBridge");
    const fromCfg = String(cfg?.get<string>("userEmail", "") || "").trim();
    return fromCfg || this.cachedUserEmail || "";
  }

  public getUserDisplayLabel(): string {
    const email = this.getUserEmail();
    if (email) return email;
    if (this.accessToken) {
      const claims = decodeJwtClaims(this.accessToken);
      const claimEmail =
        claims.upn || claims.preferred_username || claims.email || claims.name;
      if (claimEmail) return claimEmail;
    }
    return this.chathubPath || "Microsoft 365 Account";
  }

  public async ensureUserEmail(forcePrompt: boolean = false): Promise<string> {
    await this.ensureHydrated();
    const existing = this.getUserEmail();
    if (existing && !forcePrompt) {
      return existing;
    }

    if (typeof vscode.window?.showInputBox !== "function") {
      return existing;
    }

    const entered = await vscode.window.showInputBox({
      title: "Microsoft 365 Copilot Bridge — Separate Account Username",
      prompt:
        "Enter the Microsoft 365 email / UPN used in your M365 Copilot app (do NOT enter your password here; you will enter your password directly on Microsoft's sign-in screen)",
      placeHolder: "user@contoso.onmicrosoft.com",
      value: existing,
      ignoreFocusOut: true,
    });

    if (entered === undefined) {
      return existing;
    }

    const cleaned = entered.trim();
    this.cachedUserEmail = cleaned;
    await this.secretStorage.store(USER_EMAIL_SECRET, cleaned);
    try {
      await vscode.workspace
        .getConfiguration("m365CopilotBridge")
        .update("userEmail", cleaned, vscode.ConfigurationTarget.Global);
    } catch {
      // ignore config write error in headless test environments
    }
    return cleaned;
  }

  public async isAuthenticated(): Promise<boolean> {
    const creds = await this.getActiveCredentials();
    return Boolean(creds);
  }

  /**
   * Returns valid active M365 Copilot credentials, silently renewing the short-lived
   * Sydney JWT via `refresh_token` whenever within 3 minutes of expiry.
   */
  public async getActiveCredentials(
    forceRefresh: boolean = false,
  ): Promise<ActiveM365Credentials | undefined> {
    await this.ensureHydrated();

    const now = Date.now();
    const isValidAccess =
      Boolean(this.accessToken) &&
      (this.expiresAt === 0 || now + 180_000 < this.expiresAt);

    if (!forceRefresh && isValidAccess && this.accessToken) {
      return this.buildCredentialsObject(this.accessToken);
    }

    const canBootstrapFromProfile =
      !this.headlessProfileBootstrapAttempted &&
      !process.env.M365_COPILOT_UNIT_TEST &&
      fs.existsSync(path.join(getExtensionHomeDir(), "browser-profile"));

    if (
      this.refreshToken ||
      this.webCookies ||
      this.chathubPath ||
      canBootstrapFromProfile
    ) {
      const refreshed = await this.refreshAccessTokenSingleFlight(forceRefresh);
      if (refreshed) {
        return this.buildCredentialsObject(refreshed);
      }
    }

    return undefined;
  }

  private buildCredentialsObject(
    token: string,
  ): ActiveM365Credentials | undefined {
    const claims = decodeJwtClaims(token);
    let oid = claims.oid || "";
    let tid = claims.tid || "";

    if ((!oid || !tid) && this.chathubPath && this.chathubPath.includes("@")) {
      const [o, t] = this.chathubPath.split("@");
      oid = oid || o;
      tid = tid || t;
    }

    if (!oid || !tid || !GUID_RE.test(oid) || !GUID_RE.test(tid)) {
      return undefined;
    }

    const chathubPath = `${oid}@${tid}`;
    const userEmail =
      this.getUserEmail() ||
      claims.upn ||
      claims.preferred_username ||
      claims.email;

    return {
      accessToken: token,
      oid,
      tid,
      chathubPath,
      userEmail,
      hasRefreshToken: Boolean(this.refreshToken || this.webCookies),
    };
  }

  private async refreshAccessTokenSingleFlight(
    forceRefresh: boolean = false,
  ): Promise<string | undefined> {
    if (this.refreshInFlight) {
      return this.refreshInFlight;
    }
    this.refreshInFlight = (async () => {
      // Cross-window safety: reload SecretStorage first in case another VS Code window already rotated tokens
      await this.reloadFromSecretStorage();
      if (
        !forceRefresh &&
        this.accessToken &&
        this.expiresAt > 0 &&
        Date.now() + 180_000 < this.expiresAt
      ) {
        return this.accessToken;
      }

      if (this.refreshToken) {
        const fromRt = await this.performRefreshTokenGrant(
          M365_SYDNEY_SCOPES,
          true,
        );
        if (fromRt) {
          return fromRt;
        }
      }

      // If OAuth refresh_token expired (SPA 24h lifetime) or tenant only permitted web-session sign-in,
      // silently renew via headless isolated Chromium using Web SPA Broker (`brk-multihub`) + PRT/session cookies
      const hasProfileOnDisk =
        !this.headlessProfileBootstrapAttempted &&
        !process.env.M365_COPILOT_UNIT_TEST &&
        fs.existsSync(path.join(getExtensionHomeDir(), "browser-profile"));
      if (
        (this.webCookies ||
          this.refreshToken ||
          this.chathubPath ||
          hasProfileOnDisk) &&
        !process.env.M365_COPILOT_UNIT_TEST
      ) {
        const wasUnauthenticated = !this.accessToken;
        this.headlessProfileBootstrapAttempted = true;
        const browserExe = findChromiumBrowserExecutable();
        if (browserExe) {
          const emailHint = this.getUserEmail();
          const defaultAnchor = this.chathubPath
            ? `Oid:${this.chathubPath}`
            : undefined;
          const session = startM365WebSignInCapture(browserExe, emailHint, {
            headless: true,
            silentPkceBuilder: (
              tenantId: string,
              hints?: {
                loginHint?: string;
                anchorMailbox?: string;
                interactive?: boolean;
              },
            ) => {
              const pkce = generatePkcePair();
              return {
                authorizeUrl: buildM365AuthorizeUrl({
                  codeChallenge: pkce.codeChallenge,
                  state: pkce.state,
                  loginHint: hints?.loginHint || emailHint,
                  anchorMailbox: hints?.anchorMailbox || defaultAnchor,
                  prompt: "none",
                  tenantId: this.tenantId || tenantId,
                  scope: M365_SYDNEY_DEFAULT_SCOPES,
                  useWebBroker: true,
                }),
                state: pkce.state,
                codeVerifier: pkce.codeVerifier,
              };
            },
          });
          const result = await session.promise.catch(() => undefined);
          if (
            result?.sydneyAccessToken ||
            result?.refreshToken ||
            result?.pkceCode
          ) {
            await this.applyCapturedWebSignIn(result, wasUnauthenticated);
            return this.accessToken;
          }
        }
      }

      return undefined;
    })().finally(() => {
      this.refreshInFlight = undefined;
    });
    return this.refreshInFlight;
  }

  /**
   * Acquires a token for `https://m365.cloud.microsoft/v2/M365Copilot.Read.All` using the stored
   * `refresh_token` so `RefreshNavPane` can discover the exact live models enabled on the user's tenant.
   */
  public async getPickerDiscoveryToken(): Promise<string | undefined> {
    await this.ensureHydrated();
    if (!this.refreshToken) {
      return undefined;
    }
    const now = Date.now();
    if (
      this.pickerTokenCache &&
      now + 120_000 < this.pickerTokenCache.expiresAt
    ) {
      return this.pickerTokenCache.token;
    }
    return this.performRefreshTokenGrant(M365_PICKER_SCOPES, false);
  }

  private getTokenEndpointCandidates(): string[] {
    const out: string[] = [];
    if (this.tenantId && GUID_RE.test(this.tenantId)) {
      out.push(
        `https://login.microsoftonline.com/${this.tenantId}/oauth2/v2.0/token`,
      );
    }
    out.push(M365_TOKEN_ENDPOINT);
    return out;
  }

  private async performRefreshTokenGrant(
    scopes: string,
    persistAsPrimarySydneyToken: boolean,
  ): Promise<string | undefined> {
    if (!this.refreshToken) {
      return undefined;
    }

    const scopeVariants =
      persistAsPrimarySydneyToken && scopes === M365_SYDNEY_SCOPES
        ? [M365_SYDNEY_DEFAULT_SCOPES, M365_SYDNEY_SCOPES]
        : [scopes];
    const endpoints = this.getTokenEndpointCandidates();
    const anchorOid = this.chathubPath?.split("@")[0];

    const strategies: Array<{
      clientId: string;
      origin?: string;
      useWebBroker: boolean;
      brkRedirectUri?: string;
    }> = [
      {
        clientId: M365_CLIENT_ID,
        origin: M365_WEB_ORIGIN,
        useWebBroker: true,
        brkRedirectUri: M365_SPA_LANDING_REDIRECT_URI,
      },
      {
        clientId: M365_CLIENT_ID,
        origin: "https://m365.cloud.microsoft",
        useWebBroker: true,
        brkRedirectUri: "https://m365.cloud.microsoft/spalanding",
      },
      {
        clientId: M365_CLIENT_ID,
        useWebBroker: false,
      },
      ...(this.oauthClientId && this.oauthClientId !== M365_CLIENT_ID
        ? [
            {
              clientId: this.oauthClientId,
              origin: M365_WEB_ORIGIN,
              useWebBroker: false,
            },
            {
              clientId: this.oauthClientId,
              origin: "https://m365.cloud.microsoft",
              useWebBroker: false,
            },
          ]
        : []),
    ];

    for (const strat of strategies) {
      for (const scopeStr of scopeVariants) {
        const formParams: Record<string, string> = {
          client_id: strat.clientId,
          grant_type: "refresh_token",
          refresh_token: this.refreshToken,
          scope: scopeStr,
        };
        if (strat.useWebBroker) {
          formParams.redirect_uri = M365_BROKER_REDIRECT_URI;
          formParams.client_info = "1";
          formParams.brk_client_id = M365_PORTAL_SPA_CLIENT_ID;
          formParams.brk_redirect_uri =
            strat.brkRedirectUri || M365_SPA_LANDING_REDIRECT_URI;
        }
        const form = new URLSearchParams(formParams);

        const headers: Record<string, string> = {
          "Content-Type": "application/x-www-form-urlencoded",
          Accept: "application/json",
          ...(anchorOid && GUID_RE.test(anchorOid)
            ? { "X-AnchorMailbox": `Oid:${anchorOid}` }
            : {}),
          ...(strat.origin ? { Origin: strat.origin } : {}),
        };

        try {
          const res = await M365Transport.request(endpoints[0], {
            method: "POST",
            headers,
            body: form.toString(),
            allowRedirects: false,
            timeoutMs: 20000,
          });

          if (!res.ok) {
            continue;
          }

          const data = await res.json<{
            access_token?: string;
            refresh_token?: string;
            expires_in?: number;
          }>();

          if (!data?.access_token) {
            continue;
          }

          const claims = decodeJwtClaims(data.access_token);
          const expiresAt =
            typeof claims.exp === "number" && claims.exp > 0
              ? claims.exp * 1000
              : Date.now() + (Number(data.expires_in) || 3600) * 1000;

          if (data.refresh_token) {
            this.refreshToken = data.refresh_token;
            await this.secretStorage.store(
              REFRESH_TOKEN_SECRET,
              data.refresh_token,
            );
          }

          if (persistAsPrimarySydneyToken) {
            await this.saveIssuedTokens(
              data.access_token,
              this.refreshToken,
              expiresAt,
              false,
            );
          } else {
            this.pickerTokenCache = {
              token: data.access_token,
              expiresAt,
            };
          }

          return data.access_token;
        } catch {
          // try next variant
        }
      }
    }

    return undefined;
  }

  public async exchangeAuthorizationCode(
    code: string,
    codeVerifier: string,
    options?: {
      redirectUri?: string;
      brkClientId?: string;
      brkRedirectUri?: string;
      origin?: string;
      tenantId?: string;
    },
  ): Promise<boolean> {
    const tokenEndpoint =
      options?.tenantId && GUID_RE.test(options.tenantId)
        ? `https://login.microsoftonline.com/${options.tenantId}/oauth2/v2.0/token`
        : this.tenantId && GUID_RE.test(this.tenantId)
          ? `https://login.microsoftonline.com/${this.tenantId}/oauth2/v2.0/token`
          : M365_TOKEN_ENDPOINT;

    const attempts: Array<{
      form: URLSearchParams;
      headers: Record<string, string>;
    }> = [
      {
        form: new URLSearchParams({
          client_id: M365_CLIENT_ID,
          grant_type: "authorization_code",
          code,
          redirect_uri: options?.redirectUri || M365_BROKER_REDIRECT_URI,
          code_verifier: codeVerifier,
          scope: M365_SYDNEY_DEFAULT_SCOPES,
          client_info: "1",
          brk_client_id: options?.brkClientId || M365_PORTAL_SPA_CLIENT_ID,
          brk_redirect_uri:
            options?.brkRedirectUri || M365_SPA_LANDING_REDIRECT_URI,
        }),
        headers: {
          "Content-Type": "application/x-www-form-urlencoded",
          Accept: "application/json",
          Origin: options?.origin || M365_WEB_ORIGIN,
        },
      },
      {
        form: new URLSearchParams({
          client_id: M365_CLIENT_ID,
          grant_type: "authorization_code",
          code,
          redirect_uri: M365_REDIRECT_URI,
          code_verifier: codeVerifier,
          scope: M365_SYDNEY_SCOPES,
        }),
        headers: {
          "Content-Type": "application/x-www-form-urlencoded",
          Accept: "application/json",
        },
      },
    ];

    let lastErrText = "";
    let lastStatus = 0;
    let data:
      | {
          access_token?: string;
          refresh_token?: string;
          expires_in?: number;
        }
      | undefined;

    for (const attempt of attempts) {
      const res = await M365Transport.request(tokenEndpoint, {
        method: "POST",
        headers: attempt.headers,
        body: attempt.form.toString(),
        allowRedirects: false,
        timeoutMs: 25000,
      });
      lastStatus = res.status;
      if (!res.ok) {
        lastErrText = await res.text().catch(() => "");
        continue;
      }
      data = await res.json<{
        access_token?: string;
        refresh_token?: string;
        expires_in?: number;
      }>();
      if (data?.access_token) {
        break;
      }
    }

    if (!data?.access_token) {
      throw new Error(
        `Entra token exchange failed (HTTP ${lastStatus}): ${lastErrText.slice(0, 300)}`,
      );
    }

    const claims = decodeJwtClaims(data.access_token);
    if (!claims.oid || !claims.tid) {
      throw new Error(
        "Microsoft account token is missing work/school tenant claims (oid/tid). Ensure you signed in with a Work or School Microsoft 365 account.",
      );
    }

    const expiresAt =
      typeof claims.exp === "number" && claims.exp > 0
        ? claims.exp * 1000
        : Date.now() + (Number(data.expires_in) || 3600) * 1000;
    await this.saveIssuedTokens(
      data.access_token,
      data.refresh_token || this.refreshToken,
      expiresAt,
      true,
    );
    return true;
  }

  private async saveIssuedTokens(
    accessToken: string,
    refreshToken: string | undefined,
    expiresAt: number,
    emitEvents: boolean,
  ): Promise<void> {
    const claims = decodeJwtClaims(accessToken);
    const chathubPath =
      claims.oid && claims.tid
        ? `${claims.oid}@${claims.tid}`
        : this.chathubPath || "";

    const discoveredEmail =
      claims.upn || claims.preferred_username || claims.email || "";

    this.accessToken = accessToken;
    this.expiresAt = expiresAt;
    if (chathubPath) {
      this.chathubPath = chathubPath;
    }
    if (claims.tid && GUID_RE.test(claims.tid)) {
      this.tenantId = claims.tid;
    }
    if (refreshToken) {
      this.refreshToken = refreshToken;
    }
    if (discoveredEmail && !this.cachedUserEmail) {
      this.cachedUserEmail = discoveredEmail;
    }

    const writes: Thenable<void>[] = [
      this.secretStorage.store(ACCESS_TOKEN_SECRET, accessToken),
      this.secretStorage.store(EXPIRES_AT_SECRET, String(expiresAt)),
    ];
    if (chathubPath) {
      writes.push(this.secretStorage.store(CHATHUB_PATH_SECRET, chathubPath));
    }
    if (this.tenantId) {
      writes.push(this.secretStorage.store(TENANT_ID_SECRET, this.tenantId));
    }
    if (this.oauthClientId) {
      writes.push(
        this.secretStorage.store(OAUTH_CLIENT_ID_SECRET, this.oauthClientId),
      );
    }
    if (this.webCookies) {
      writes.push(this.secretStorage.store(WEB_COOKIES_SECRET, this.webCookies));
    }
    if (refreshToken) {
      writes.push(this.secretStorage.store(REFRESH_TOKEN_SECRET, refreshToken));
    }
    if (discoveredEmail && !this.getUserEmail()) {
      writes.push(this.secretStorage.store(USER_EMAIL_SECRET, discoveredEmail));
    }
    await Promise.all(writes);

    if (emitEvents) {
      this.onDidChangeAuthEmitter.fire(true);
      const session = this.buildVsCodeAuthSession();
      if (session) {
        this.onDidChangeSessionsEmitter.fire({
          added: [session],
          removed: [],
          changed: [],
        });
      }
    }
  }

  private async applyCapturedWebSignIn(
    captured: import("./M365CdpClient").M365WebSignInResult,
    emitEvents: boolean,
  ): Promise<boolean> {
    if (captured.webCookies) {
      this.webCookies = captured.webCookies;
      await this.secretStorage.store(WEB_COOKIES_SECRET, captured.webCookies);
    }
    if (captured.oauthClientId) {
      this.oauthClientId = captured.oauthClientId;
      await this.secretStorage.store(
        OAUTH_CLIENT_ID_SECRET,
        captured.oauthClientId,
      );
    }
    if (captured.tenantId && GUID_RE.test(captured.tenantId)) {
      this.tenantId = captured.tenantId;
      await this.secretStorage.store(TENANT_ID_SECRET, captured.tenantId);
    }
    if (captured.accountId && isValidAccountPair(captured.accountId)) {
      this.chathubPath = captured.accountId;
      await this.secretStorage.store(CHATHUB_PATH_SECRET, captured.accountId);
    }
    if (captured.userEmail && !this.getUserEmail()) {
      this.cachedUserEmail = captured.userEmail;
      await this.secretStorage.store(USER_EMAIL_SECRET, captured.userEmail);
    }
    if (captured.livePickerItems && captured.livePickerItems.length > 0) {
      this.lastCapturedLivePickerItems = captured.livePickerItems;
    }

    // Path 1: Direct Sydney JWT captured from web app MSAL / WebSocket / in-browser Web Broker exchange
    if (captured.sydneyAccessToken) {
      const claims = decodeJwtClaims(captured.sydneyAccessToken);
      const expMs =
        typeof claims.exp === "number" && claims.exp > 0
          ? claims.exp * 1000
          : Date.now() + 60 * 60 * 1000;
      await this.saveIssuedTokens(
        captured.sydneyAccessToken,
        captured.refreshToken || this.refreshToken,
        expMs,
        emitEvents,
      );
      return true;
    }

    // Path 2: Silent PKCE authorization code captured inside the authenticated web session
    if (captured.pkceCode && captured.pkceVerifier) {
      try {
        await this.exchangeAuthorizationCode(
          captured.pkceCode,
          captured.pkceVerifier,
          {
            redirectUri: captured.pkceRedirectUri,
            brkClientId: captured.pkceBrkClientId,
            brkRedirectUri: captured.pkceBrkRedirectUri,
            origin: captured.webOrigin,
            tenantId: captured.tenantId,
          },
        );
        return true;
      } catch {
        // fall through to captured refresh token
      }
    }

    // Path 3: FOCI refresh token captured from Entra /oauth2/v2.0/token response -> mint Sydney JWT
    if (captured.refreshToken) {
      this.refreshToken = captured.refreshToken;
      await this.secretStorage.store(
        REFRESH_TOKEN_SECRET,
        captured.refreshToken,
      );
      const minted = await this.performRefreshTokenGrant(
        M365_SYDNEY_SCOPES,
        true,
      );
      if (minted) {
        if (emitEvents) {
          this.onDidChangeAuthEmitter.fire(true);
          const session = this.buildVsCodeAuthSession();
          if (session) {
            this.onDidChangeSessionsEmitter.fire({
              added: [session],
              removed: [],
              changed: [],
            });
          }
        }
        return true;
      }
    }

    return false;
  }

  /**
   * Launches the real Microsoft 365 Copilot web app (`https://copilot.cloud.microsoft/chat/`)
   * inside an isolated Chromium profile (`--remote-debugging-pipe`, Windows SSO disabled) so
   * the user can sign in cleanly with their separate M365 username, password, and MFA without
   * hitting `nativeclient` `access_denied`, while automatically capturing their live licensed
   * model picker and Sydney credentials.
   */
  public async login(): Promise<boolean> {
    if (this.loginInFlight) {
      return this.loginInFlight;
    }
    this.loginInFlight = this.performInteractiveLogin().finally(() => {
      this.loginInFlight = undefined;
    });
    return this.loginInFlight;
  }

  private async performInteractiveLogin(): Promise<boolean> {
    const emailHint = await this.ensureUserEmail(false);
    const browserExe = findChromiumBrowserExecutable();

    if (!browserExe) {
      const choice = await vscode.window.showWarningMessage(
        "No local Chrome, Brave, or Edge browser was found for isolated Microsoft 365 sign-on. Use manual callback URL / token sign-in instead?",
        "Manual Sign-In",
        "Cancel",
      );
      if (choice === "Manual Sign-In") {
        return this.manualCredentialEntry();
      }
      return false;
    }

    try {
      const captured = await vscode.window.withProgress(
        {
          location: vscode.ProgressLocation.Notification,
          title: `Microsoft 365 Copilot: Sign in with your M365 account${emailHint ? ` (${emailHint})` : ""} in the browser window — wait until the Copilot chat box loads...`,
          cancellable: true,
        },
        async (_progress, cancelToken) => {
          const session = startM365WebSignInCapture(browserExe, emailHint, {
            silentPkceBuilder: (
              tenantId: string,
              hints?: {
                loginHint?: string;
                anchorMailbox?: string;
                interactive?: boolean;
              },
            ) => {
              const pkce = generatePkcePair();
              return {
                authorizeUrl: buildM365AuthorizeUrl({
                  codeChallenge: pkce.codeChallenge,
                  state: pkce.state,
                  loginHint: hints?.loginHint || emailHint,
                  anchorMailbox: hints?.anchorMailbox,
                  prompt: hints?.interactive ? "select_account" : "none",
                  tenantId,
                  scope: M365_SYDNEY_DEFAULT_SCOPES,
                  useWebBroker: true,
                }),
                state: pkce.state,
                codeVerifier: pkce.codeVerifier,
              };
            },
          });
          this.activeCapture = session;
          const sub = cancelToken.onCancellationRequested(() => {
            session.cancel();
          });
          try {
            return await session.promise;
          } finally {
            sub.dispose();
            this.activeCapture = undefined;
          }
        },
      );

      if (!captured) {
        return false;
      }

      const applied = await this.applyCapturedWebSignIn(captured, true);
      if (!applied) {
        const diag = captured.silentPkceDiagnostic
          ? ` (${captured.silentPkceDiagnostic})`
          : "";
        const pick = await vscode.window.showWarningMessage(
          `Signed in to Microsoft 365 Copilot web, but your tenant did not expose a ChatHub token automatically${diag}. Send one short message inside the Copilot chat window or paste the Chathub WebSocket URL manually?`,
          "Paste WebSocket URL / Token",
          "Cancel",
        );
        if (pick === "Paste WebSocket URL / Token") {
          return this.manualCredentialEntry();
        }
        return false;
      }

      return true;
    } catch (err: any) {
      vscode.window.showErrorMessage(
        `Microsoft 365 Copilot sign-in failed: ${err.message}`,
      );
      return false;
    }
  }

  /**
   * Manual credential entry supporting:
   * 1. Guided PKCE browser URL -> paste `https://login.microsoftonline.com/common/oauth2/nativeclient?code=...`
   * 2. Paste a Microsoft OAuth `refresh_token`
   * 3. Paste a DevTools WebSocket URL (`wss://substrate.office.com/m365Copilot/Chathub/...`) or `access_token=...; chathubPath=...`
   */
  public async manualCredentialEntry(): Promise<boolean> {
    const modePick = await vscode.window.showQuickPick(
      [
        {
          id: "guided-pkce",
          label: "$(globe) Guided Browser PKCE Sign-In (Copy Login URL -> Paste Callback URL)",
          detail:
            "Generates a PKCE login URL you can open in any private browser window, then exchanges the nativeclient callback URL for a long-lived refresh token",
        },
        {
          id: "paste-token",
          label: "$(key) Paste Refresh Token or WebSocket URL / Access Token",
          detail:
            "Accepts a Microsoft refresh_token, a wss://substrate.office.com/.../Chathub/... URL, or access_token=<jwt>; chathubPath=<oid>@<tid>",
        },
      ],
      {
        title: "Microsoft 365 Copilot Bridge — Manual Authentication",
        placeHolder: "Choose how you want to authenticate your separate M365 account",
      },
    );

    if (!modePick) return false;

    if (modePick.id === "guided-pkce") {
      const pkce = generatePkcePair();
      const authUrl = buildM365AuthorizeUrl({
        codeChallenge: pkce.codeChallenge,
        state: pkce.state,
        loginHint: this.getUserEmail(),
        prompt: "login",
      });
      await vscode.env.clipboard.writeText(authUrl);
      vscode.window.showInformationMessage(
        "Copied Microsoft 365 PKCE Login URL to clipboard! Open it in an InPrivate/Incognito tab with DevTools Network (Preserve log) open, sign in, and copy the Request URL of `https://login.microsoftonline.com/common/oauth2/nativeclient?code=...`.",
      );

      const pastedCallback = await vscode.window.showInputBox({
        title: "Paste Microsoft nativeclient Callback URL",
        prompt:
          "Paste the full https://login.microsoftonline.com/common/oauth2/nativeclient?code=... URL from DevTools Network",
        placeHolder:
          "https://login.microsoftonline.com/common/oauth2/nativeclient?code=0.AX...&state=...",
        ignoreFocusOut: true,
        password: true,
      });

      if (!pastedCallback) return false;
      const parsed = parseNativeClientRedirectUrl(pastedCallback.trim());
      if (
        !parsed?.code ||
        !parsed.state ||
        !timingSafeStringEqual(parsed.state, pkce.state)
      ) {
        vscode.window.showErrorMessage(
          "Invalid callback URL or mismatched PKCE state. Ensure you copied the nativeclient Request URL from this sign-in attempt.",
        );
        return false;
      }

      return this.exchangeAuthorizationCode(parsed.code, pkce.codeVerifier);
    }

    const rawInput = await vscode.window.showInputBox({
      title: "Paste M365 Refresh Token or WebSocket Credential",
      prompt:
        "Paste an Entra refresh_token, a full wss://substrate.office.com/m365Copilot/Chathub/... URL, or access_token=<jwt>; chathubPath=<oid>@<tid>",
      ignoreFocusOut: true,
      password: true,
    });

    if (!rawInput || !rawInput.trim()) {
      return false;
    }

    const trimmed = rawInput.trim();
    const wsCred = parseManualWebSocketCredential(trimmed);
    if (wsCred) {
      const claims = decodeJwtClaims(wsCred.accessToken);
      const expMs = claims.exp ? claims.exp * 1000 : Date.now() + 60 * 60 * 1000;
      this.chathubPath = wsCred.chathubPath;
      await this.saveIssuedTokens(wsCred.accessToken, undefined, expMs, true);
      return true;
    }

    // Treat as Entra OAuth refresh_token
    this.refreshToken = trimmed;
    await this.secretStorage.store(REFRESH_TOKEN_SECRET, trimmed);
    const minted = await this.performRefreshTokenGrant(M365_SYDNEY_SCOPES, true);
    if (!minted) {
      this.refreshToken = undefined;
      await this.secretStorage.delete(REFRESH_TOKEN_SECRET);
      vscode.window.showErrorMessage(
        "Could not exchange the provided value as a valid Microsoft 365 Copilot refresh token or WebSocket JWT.",
      );
      return false;
    }
    this.onDidChangeAuthEmitter.fire(true);
    return true;
  }

  public async logout(): Promise<void> {
    this.activeCapture?.cancel();
    const priorSession = this.buildVsCodeAuthSession();

    this.accessToken = undefined;
    this.refreshToken = undefined;
    this.oauthClientId = undefined;
    this.tenantId = undefined;
    this.webCookies = undefined;
    this.expiresAt = 0;
    this.chathubPath = undefined;
    this.pickerTokenCache = undefined;
    this.lastCapturedLivePickerItems = undefined;

    await Promise.all([
      this.secretStorage.delete(ACCESS_TOKEN_SECRET),
      this.secretStorage.delete(REFRESH_TOKEN_SECRET),
      this.secretStorage.delete(OAUTH_CLIENT_ID_SECRET),
      this.secretStorage.delete(TENANT_ID_SECRET),
      this.secretStorage.delete(WEB_COOKIES_SECRET),
      this.secretStorage.delete(EXPIRES_AT_SECRET),
      this.secretStorage.delete(CHATHUB_PATH_SECRET),
    ]);

    // Clear isolated Chromium profile so next login starts completely fresh for another M365 account
    try {
      const profileDir = path.join(getExtensionHomeDir(), "browser-profile");
      if (fs.existsSync(profileDir)) {
        fs.rmSync(profileDir, { recursive: true, force: true });
      }
    } catch {
      // ignore locked browser profile files
    }

    this.onDidChangeAuthEmitter.fire(false);
    if (priorSession) {
      this.onDidChangeSessionsEmitter.fire({
        added: [],
        removed: [priorSession],
        changed: [],
      });
    }
    vscode.window.showInformationMessage(
      "Signed out of Microsoft 365 Copilot Bridge.",
    );
  }

  // =========================================================================
  // vscode.AuthenticationProvider Implementation
  // =========================================================================

  private buildVsCodeAuthSession(): vscode.AuthenticationSession | undefined {
    if (!this.accessToken) return undefined;
    const label = this.getUserDisplayLabel();
    const claims = decodeJwtClaims(this.accessToken);
    return {
      id: "m365-copilot-primary",
      accessToken: this.accessToken,
      account: {
        id: claims.oid || this.chathubPath || label,
        label,
      },
      scopes: ["M365Chat.Read", "sydney.readwrite"],
    };
  }

  public async getSessions(
    _scopes?: readonly string[],
  ): Promise<vscode.AuthenticationSession[]> {
    const creds = await this.getActiveCredentials();
    if (!creds) return [];
    const session = this.buildVsCodeAuthSession();
    return session ? [session] : [];
  }

  public async createSession(
    _scopes: readonly string[],
  ): Promise<vscode.AuthenticationSession> {
    const ok = await this.login();
    if (!ok) {
      throw new Error("Microsoft 365 Copilot sign-in was cancelled or failed.");
    }
    const session = this.buildVsCodeAuthSession();
    if (!session) {
      throw new Error("Failed to establish Microsoft 365 Copilot session.");
    }
    return session;
  }

  public async removeSession(_sessionId: string): Promise<void> {
    await this.logout();
  }

  public dispose(): void {
    this.activeCapture?.cancel();
    this.secretChangeDisposable?.dispose();
    this.onDidChangeAuthEmitter.dispose();
    this.onDidChangeSessionsEmitter.dispose();
  }
}
