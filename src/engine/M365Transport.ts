import * as vscode from "vscode";
import * as https from "https";
import * as tls from "tls";
import * as crypto from "crypto";
import * as fs from "fs";
import { EventEmitter } from "events";
import type { Duplex } from "stream";

export interface TransportHeaders {
  get(name: string): string | null;
  getSetCookie(): string[];
  raw(): Record<string, string | string[] | undefined>;
}

export interface TransportResponse {
  readonly status: number;
  readonly ok: boolean;
  readonly headers: TransportHeaders;
  text(): Promise<string>;
  json<T = any>(): Promise<T>;
}

export interface TransportRequestOptions {
  method?: string;
  headers?: Record<string, string>;
  body?: string | Buffer;
  signal?: AbortSignal;
  timeoutMs?: number;
  allowRedirects?: boolean;
}

const TLS_CERT_ERROR_CODES = new Set([
  "UNABLE_TO_GET_ISSUER_CERT",
  "UNABLE_TO_GET_ISSUER_CERT_LOCALLY",
  "SELF_SIGNED_CERT_IN_CHAIN",
  "DEPTH_ZERO_SELF_SIGNED_CERT",
  "CERT_UNTRUSTED",
  "UNABLE_TO_VERIFY_LEAF_SIGNATURE",
]);

const WS_MAGIC_GUID = "258EAFA5-E914-47DA-95CA-C5AB0DC85B11";
const MAX_WS_FRAME_BYTES = 32 * 1024 * 1024;

/**
 * Strictly validates that `candidateUrl` uses `https:` or `wss:` and points exclusively
 * to approved Microsoft 365 / Entra ID hosts:
 * - `login.microsoftonline.com` (OAuth 2.0 + PKCE authentication & silent refresh)
 * - `substrate.office.com` & `substrate.svc.cloud.microsoft` (M365 Copilot ChatHub & StreamHub)
 * - `m365.cloud.microsoft`, `copilot.cloud.microsoft`, `www.microsoft365.com` (M365 Copilot app shell / model picker)
 * - `graph.microsoft.com` (Microsoft Graph Copilot APIs)
 */
export function isApprovedM365Host(candidateUrl: string): boolean {
  try {
    const parsed = new URL(candidateUrl);
    if (parsed.protocol !== "https:" && parsed.protocol !== "wss:") {
      return false;
    }
    const host = parsed.hostname.toLowerCase();
    return (
      host === "login.microsoftonline.com" ||
      host === "substrate.office.com" ||
      host.endsWith(".substrate.office.com") ||
      host === "substrate.svc.cloud.microsoft" ||
      host === "m365.cloud.microsoft" ||
      host === "copilot.cloud.microsoft" ||
      host === "www.microsoft365.com" ||
      host === "graph.microsoft.com"
    );
  } catch {
    return false;
  }
}

export class M365WsUpgradeError extends Error {
  constructor(
    message: string,
    public readonly statusCode: number,
    public readonly retryAfter?: string,
    public readonly responseBody?: string,
  ) {
    super(message);
    this.name = "M365WsUpgradeError";
  }
}

export interface IM365WebSocket {
  readonly readyState: number;
  send(data: string): void;
  close(code?: number, reason?: string): void;
  terminate(): void;
  on(event: "open", listener: () => void): this;
  on(event: "message", listener: (text: string) => void): this;
  on(event: "error", listener: (err: Error) => void): this;
  on(event: "close", listener: (code: number, reason: string) => void): this;
}

export const WS_STATE = {
  CONNECTING: 0,
  OPEN: 1,
  CLOSING: 2,
  CLOSED: 3,
} as const;

/**
 * Zero-dependency RFC 6455 TLS WebSocket client built directly on Node's `https.request`
 * (`Upgrade: websocket`). Supports custom `Origin`, `User-Agent`, `X-RoutingParameter-SessionKey`,
 * multi-frame fragmentation, Ping/Pong keep-alives, HTTP 401/403/429 upgrade diagnostics,
 * and scoped corporate SSL-inspecting proxy CA certificates.
 */
export class M365WebSocket extends EventEmitter implements IM365WebSocket {
  public readyState: number = WS_STATE.CONNECTING;
  private req?: ReturnType<typeof https.request>;
  private socket?: Duplex;
  private recvBuffer: Buffer = Buffer.alloc(0);
  private fragmentChunks: Buffer[] = [];
  private fragmentOpcode: number = 0;

  constructor(
    wsUrl: string,
    headers: Record<string, string>,
    agent: https.Agent,
    connectTimeoutMs: number = 25000,
  ) {
    super();

    if (!isApprovedM365Host(wsUrl)) {
      queueMicrotask(() => {
        this.readyState = WS_STATE.CLOSED;
        this.emit(
          "error",
          new Error(
            `[M365WebSocket] Blocked WebSocket connection to unapproved host: ${wsUrl}`,
          ),
        );
      });
      return;
    }

    const parsed = new URL(wsUrl);
    const safeRedactedUrl = `${parsed.protocol}//${parsed.host}${parsed.pathname}`;
    if (parsed.protocol !== "wss:") {
      queueMicrotask(() => {
        this.readyState = WS_STATE.CLOSED;
        this.emit(
          "error",
          new Error(
            `[M365WebSocket] Only wss:// is permitted: ${safeRedactedUrl}`,
          ),
        );
      });
      return;
    }

    const wsKey = crypto.randomBytes(16).toString("base64");
    const expectedAccept = crypto
      .createHash("sha1")
      .update(wsKey + WS_MAGIC_GUID)
      .digest("base64");

    const reqHeaders: Record<string, string> = {
      ...headers,
      Host: parsed.host,
      Upgrade: "websocket",
      Connection: "Upgrade",
      "Sec-WebSocket-Key": wsKey,
      "Sec-WebSocket-Version": "13",
    };

    const connectTimer = setTimeout(() => {
      if (this.readyState === WS_STATE.CONNECTING) {
        this.failAndClose(
          new Error(
            `WebSocket handshake timed out after ${connectTimeoutMs}ms`,
          ),
        );
      }
    }, connectTimeoutMs);
    connectTimer.unref?.();

    const httpsUrl = new URL(wsUrl);
    httpsUrl.protocol = "https:";

    this.req = https.request(httpsUrl, {
      method: "GET",
      headers: reqHeaders,
      agent,
    });

    this.req.on("upgrade", (res, socket, head) => {
      clearTimeout(connectTimer);
      if (this.readyState !== WS_STATE.CONNECTING) {
        socket.destroy();
        return;
      }

      const acceptHeader = String(
        res.headers["sec-websocket-accept"] || "",
      ).trim();
      if (acceptHeader !== expectedAccept) {
        socket.destroy();
        this.readyState = WS_STATE.CLOSED;
        this.emit(
          "error",
          new Error("Invalid Sec-WebSocket-Accept header during WSS upgrade"),
        );
        return;
      }

      this.socket = socket;
      if (typeof (socket as any).setNoDelay === "function") {
        (socket as any).setNoDelay(true);
      }

      socket.on("data", (chunk: Buffer) => this.onSocketData(chunk));
      socket.on("error", (err: Error) => {
        if (this.readyState !== WS_STATE.CLOSED) {
          this.readyState = WS_STATE.CLOSED;
          this.emit("error", err);
          this.emit("close", 1006, err.message);
        }
      });
      socket.on("close", () => {
        if (this.readyState !== WS_STATE.CLOSED) {
          this.readyState = WS_STATE.CLOSED;
          this.emit("close", 1000, "");
        }
      });
      socket.on("end", () => {
        if (this.readyState !== WS_STATE.CLOSED) {
          this.readyState = WS_STATE.CLOSED;
          this.emit("close", 1000, "");
        }
      });

      this.readyState = WS_STATE.OPEN;
      this.emit("open");

      if (head && head.length > 0) {
        this.onSocketData(head);
      }
    });

    this.req.on("response", (res) => {
      clearTimeout(connectTimer);
      const status = res.statusCode || 0;
      const retryAfter =
        typeof res.headers["retry-after"] === "string"
          ? res.headers["retry-after"]
          : undefined;
      const chunks: Buffer[] = [];
      let total = 0;
      res.on("data", (c: Buffer) => {
        if (total < 4096) {
          chunks.push(c);
          total += c.length;
        }
      });
      res.on("end", () => {
        const bodyPreview = Buffer.concat(chunks)
          .toString("utf8")
          .slice(0, 500);
        this.readyState = WS_STATE.CLOSED;
        this.emit(
          "error",
          new M365WsUpgradeError(
            `M365 Copilot WebSocket upgrade rejected with HTTP ${status}${bodyPreview ? `: ${bodyPreview}` : ""}`,
            status,
            retryAfter,
            bodyPreview,
          ),
        );
        this.emit("close", 1002, `HTTP ${status}`);
      });
    });

    this.req.on("error", (err: Error) => {
      clearTimeout(connectTimer);
      if (this.readyState !== WS_STATE.CLOSED) {
        this.readyState = WS_STATE.CLOSED;
        this.emit("error", err);
        this.emit("close", 1006, err.message);
      }
    });

    this.req.end();
  }

  public send(data: string): void {
    if (this.readyState !== WS_STATE.OPEN || !this.socket) {
      return;
    }
    const payload = Buffer.from(data, "utf8");
    this.writeMaskedFrame(0x01, payload);
  }

  public close(code: number = 1000, reason: string = ""): void {
    if (
      this.readyState === WS_STATE.CLOSING ||
      this.readyState === WS_STATE.CLOSED
    ) {
      return;
    }
    if (this.readyState === WS_STATE.CONNECTING) {
      this.terminate();
      return;
    }
    this.readyState = WS_STATE.CLOSING;
    let reasonBuf = Buffer.from(reason, "utf8");
    if (reasonBuf.length > 123) {
      reasonBuf = reasonBuf.subarray(0, 123);
    }
    const closePayload = Buffer.alloc(2 + reasonBuf.length);
    closePayload.writeUInt16BE(code, 0);
    reasonBuf.copy(closePayload, 2);
    try {
      this.writeMaskedFrame(0x08, closePayload);
    } catch {
      // ignore write error during close
    }
    const sock = this.socket;
    const closeTimer = setTimeout(() => {
      try {
        sock?.destroy();
      } catch {
        // ignore
      }
    }, 1500);
    closeTimer.unref?.();
  }

  public terminate(): void {
    this.readyState = WS_STATE.CLOSED;
    try {
      this.req?.destroy();
    } catch {
      // ignore
    }
    try {
      this.socket?.destroy();
    } catch {
      // ignore
    }
    this.emit("close", 1006, "terminated");
  }

  private failAndClose(err: Error): void {
    if (this.readyState === WS_STATE.CLOSED) return;
    this.readyState = WS_STATE.CLOSED;
    try {
      this.req?.destroy();
    } catch {
      // ignore
    }
    try {
      this.socket?.destroy();
    } catch {
      // ignore
    }
    this.emit("error", err);
    this.emit("close", 1006, err.message);
  }

  private writeMaskedFrame(opcode: number, payload: Buffer): void {
    if (!this.socket || this.socket.destroyed) return;
    const len = payload.length;
    let header: Buffer;
    if (len < 126) {
      header = Buffer.alloc(2);
      header[0] = 0x80 | (opcode & 0x0f);
      header[1] = 0x80 | len;
    } else if (len < 65536) {
      header = Buffer.alloc(4);
      header[0] = 0x80 | (opcode & 0x0f);
      header[1] = 0x80 | 126;
      header.writeUInt16BE(len, 2);
    } else {
      header = Buffer.alloc(10);
      header[0] = 0x80 | (opcode & 0x0f);
      header[1] = 0x80 | 127;
      header.writeBigUInt64BE(BigInt(len), 2);
    }

    const maskKey = crypto.randomBytes(4);
    const masked = Buffer.allocUnsafe(len);
    for (let i = 0; i < len; i++) {
      masked[i] = payload[i] ^ maskKey[i & 3];
    }

    this.socket.write(Buffer.concat([header, maskKey, masked]));
  }

  private onSocketData(chunk: Buffer): void {
    this.recvBuffer =
      this.recvBuffer.length > 0
        ? Buffer.concat([this.recvBuffer, chunk])
        : chunk;

    while (this.recvBuffer.length >= 2) {
      const b0 = this.recvBuffer[0];
      const b1 = this.recvBuffer[1];
      const fin = (b0 & 0x80) !== 0;
      const opcode = b0 & 0x0f;
      const isMasked = (b1 & 0x80) !== 0;
      let payloadLen = b1 & 0x7f;
      let offset = 2;

      if (payloadLen === 126) {
        if (this.recvBuffer.length < 4) return;
        payloadLen = this.recvBuffer.readUInt16BE(2);
        offset = 4;
      } else if (payloadLen === 127) {
        if (this.recvBuffer.length < 10) return;
        const bigLen = this.recvBuffer.readBigUInt64BE(2);
        if (bigLen > BigInt(MAX_WS_FRAME_BYTES)) {
          this.failAndClose(new Error("WebSocket frame exceeds 32MB safety cap"));
          return;
        }
        payloadLen = Number(bigLen);
        offset = 10;
      }

      if (payloadLen > MAX_WS_FRAME_BYTES) {
        this.failAndClose(new Error("WebSocket frame exceeds 32MB safety cap"));
        return;
      }

      const maskBytes = isMasked ? 4 : 0;
      const totalFrameLen = offset + maskBytes + payloadLen;
      if (this.recvBuffer.length < totalFrameLen) {
        return;
      }

      let payload = this.recvBuffer.subarray(
        offset + maskBytes,
        totalFrameLen,
      );
      if (isMasked) {
        const maskKey = this.recvBuffer.subarray(offset, offset + 4);
        const unmasked = Buffer.allocUnsafe(payloadLen);
        for (let i = 0; i < payloadLen; i++) {
          unmasked[i] = payload[i] ^ maskKey[i & 3];
        }
        payload = unmasked;
      } else {
        payload = Buffer.from(payload);
      }

      this.recvBuffer = this.recvBuffer.subarray(totalFrameLen);

      // Control opcodes (0x08 Close, 0x09 Ping, 0x0A Pong)
      if (opcode === 0x08) {
        const closeCode = payload.length >= 2 ? payload.readUInt16BE(0) : 1000;
        const closeReason =
          payload.length > 2 ? payload.subarray(2).toString("utf8") : "";
        if (this.readyState === WS_STATE.OPEN) {
          this.readyState = WS_STATE.CLOSING;
          try {
            const reply = Buffer.alloc(2);
            reply.writeUInt16BE(closeCode, 0);
            this.writeMaskedFrame(0x08, reply);
          } catch {
            // ignore
          }
        }
        this.readyState = WS_STATE.CLOSED;
        try {
          this.socket?.end();
        } catch {
          // ignore
        }
        this.emit("close", closeCode, closeReason);
        return;
      }

      if (opcode === 0x09) {
        if (this.readyState === WS_STATE.OPEN) {
          try {
            this.writeMaskedFrame(0x0a, payload);
          } catch {
            // ignore
          }
        }
        continue;
      }

      if (opcode === 0x0a) {
        continue;
      }

      // Data opcodes (0x01 text, 0x02 binary, 0x00 continuation)
      if (opcode === 0x01 || opcode === 0x02) {
        if (fin) {
          this.emit("message", payload.toString("utf8"));
        } else {
          this.fragmentOpcode = opcode;
          this.fragmentChunks = [payload];
        }
      } else if (opcode === 0x00 && this.fragmentOpcode !== 0) {
        this.fragmentChunks.push(payload);
        if (fin) {
          const full = Buffer.concat(this.fragmentChunks).toString("utf8");
          this.fragmentChunks = [];
          this.fragmentOpcode = 0;
          this.emit("message", full);
        }
      }
    }
  }
}

/**
 * Strict Microsoft 365 HTTPS & WSS transport with application-scoped egress enforcement
 * and optional corporate proxy TLS certificate support.
 */
export class M365Transport {
  private static strictKeepAliveAgent?: https.Agent;
  private static strictFreshAgent?: https.Agent;
  private static proxyKeepAliveAgent?: https.Agent;
  private static proxyFreshAgent?: https.Agent;
  private static extraCaPems: string[] = [];
  private static loadedStaticCaFiles = false;
  private static promptedProxyCertThisSession = false;

  private static testHttpHandler?: (
    url: string,
    options: TransportRequestOptions,
  ) => Promise<TransportResponse>;

  private static testWsFactory?: (
    url: string,
    headers: Record<string, string>,
  ) => IM365WebSocket;

  public static setTestInterceptor(
    handler?: (
      url: string,
      options: TransportRequestOptions,
    ) => Promise<TransportResponse>,
  ): void {
    this.testHttpHandler = handler;
  }

  public static setTestWebSocketFactory(
    factory?: (url: string, headers: Record<string, string>) => IM365WebSocket,
  ): void {
    this.testWsFactory = factory;
  }

  public static resetAgents(): void {
    this.strictKeepAliveAgent?.destroy();
    this.strictFreshAgent?.destroy();
    this.proxyKeepAliveAgent?.destroy();
    this.proxyFreshAgent?.destroy();
    this.strictKeepAliveAgent = undefined;
    this.strictFreshAgent = undefined;
    this.proxyKeepAliveAgent = undefined;
    this.proxyFreshAgent = undefined;
  }

  private static ensureStaticCaBundlesLoaded(): void {
    if (this.loadedStaticCaFiles) return;
    this.loadedStaticCaFiles = true;

    const candidateFiles = [
      process.env.NODE_EXTRA_CA_CERTS,
      process.env.SSL_CERT_FILE,
      process.platform === "darwin" ? "/etc/ssl/cert.pem" : undefined,
      process.platform === "linux"
        ? "/etc/ssl/certs/ca-certificates.crt"
        : undefined,
      process.platform === "linux"
        ? "/etc/pki/tls/certs/ca-bundle.crt"
        : undefined,
    ].filter((p): p is string => Boolean(p && p.trim()));

    for (const certPath of candidateFiles) {
      try {
        if (fs.existsSync(certPath)) {
          const pem = fs.readFileSync(certPath, "utf8");
          if (pem.includes("BEGIN CERTIFICATE")) {
            this.extraCaPems.push(pem);
          }
        }
      } catch {
        // ignore
      }
    }

    // Load native OS CA store when running on Node 22.12+ (`tls.getCACertificates`)
    try {
      const getCaFn = (tls as any).getCACertificates;
      if (typeof getCaFn === "function") {
        const sysCerts: string[] = getCaFn("system");
        if (Array.isArray(sysCerts) && sysCerts.length > 0) {
          this.extraCaPems.push(...sysCerts);
        }
      }
    } catch {
      // ignore if unsupported in runtime
    }
  }

  public static isCorporateProxyCertAllowed(targetUrl: string): boolean {
    if (!isApprovedM365Host(targetUrl)) {
      return false;
    }
    try {
      // Never disable TLS verification for Microsoft Entra ID OAuth token exchanges
      const host = new URL(targetUrl).hostname.toLowerCase();
      if (host === "login.microsoftonline.com") {
        return false;
      }
      const cfg = vscode.workspace?.getConfiguration?.("m365CopilotBridge");
      return Boolean(
        cfg?.get<boolean>("network.allowCorporateProxyCerts", false),
      );
    } catch {
      return false;
    }
  }

  public static getHttpsAgent(
    targetUrl: string,
    forceFreshSocket: boolean = false,
  ): https.Agent {
    this.ensureStaticCaBundlesLoaded();

    if (this.isCorporateProxyCertAllowed(targetUrl)) {
      if (forceFreshSocket) {
        if (!this.proxyFreshAgent) {
          this.proxyFreshAgent = new https.Agent({
            keepAlive: false,
            rejectUnauthorized: true,
            ca: [...tls.rootCertificates, ...this.extraCaPems],
          });
        }
        return this.proxyFreshAgent;
      }
      if (!this.proxyKeepAliveAgent) {
        this.proxyKeepAliveAgent = new https.Agent({
          keepAlive: true,
          keepAliveMsecs: 15000,
          maxSockets: 16,
          rejectUnauthorized: true,
          ca: [...tls.rootCertificates, ...this.extraCaPems],
        });
      }
      return this.proxyKeepAliveAgent;
    }

    const caList =
      this.extraCaPems.length > 0
        ? [...tls.rootCertificates, ...this.extraCaPems]
        : undefined;

    if (forceFreshSocket) {
      if (!this.strictFreshAgent) {
        this.strictFreshAgent = new https.Agent({
          keepAlive: false,
          rejectUnauthorized: true,
          ...(caList ? { ca: caList } : {}),
        });
      }
      return this.strictFreshAgent;
    }

    if (!this.strictKeepAliveAgent) {
      this.strictKeepAliveAgent = new https.Agent({
        keepAlive: true,
        keepAliveMsecs: 15000,
        maxSockets: 16,
        rejectUnauthorized: true,
        ...(caList ? { ca: caList } : {}),
      });
    }
    return this.strictKeepAliveAgent;
  }

  public static isTlsCertError(err: any): boolean {
    const code = String(err?.code || err?.cause?.code || "");
    if (TLS_CERT_ERROR_CODES.has(code)) {
      return true;
    }
    const msg = String(err?.message || "").toLowerCase();
    return (
      msg.includes("unable to get local issuer certificate") ||
      msg.includes("self-signed certificate") ||
      msg.includes("self signed certificate") ||
      msg.includes("unable to verify the first certificate")
    );
  }

  public static createWebSocket(
    wsUrl: string,
    headers: Record<string, string>,
  ): IM365WebSocket {
    if (!isApprovedM365Host(wsUrl)) {
      let safeDisplay = "<invalid-url>";
      try {
        const u = new URL(wsUrl);
        safeDisplay = `${u.protocol}//${u.host}${u.pathname}`;
      } catch {
        // ignore
      }
      throw new Error(
        `[M365Transport] Blocked WebSocket connection to unapproved host: ${safeDisplay}`,
      );
    }
    if (this.testWsFactory) {
      return this.testWsFactory(wsUrl, headers);
    }
    return new M365WebSocket(
      wsUrl,
      headers,
      this.getHttpsAgent(wsUrl, true),
    );
  }

  public static async request(
    url: string,
    options: TransportRequestOptions = {},
  ): Promise<TransportResponse> {
    if (!isApprovedM365Host(url)) {
      throw new Error(
        `[M365Transport] Blocked outbound request to unapproved host: ${url}. Only approved Microsoft 365 hosts are permitted.`,
      );
    }

    if (this.testHttpHandler) {
      return this.testHttpHandler(url, options);
    }

    try {
      return await this.performHttpsRequest(url, options);
    } catch (err: any) {
      if (
        this.isTlsCertError(err) &&
        !this.isCorporateProxyCertAllowed(url) &&
        !this.promptedProxyCertThisSession &&
        typeof vscode.window?.showWarningMessage === "function" &&
        !process.env.M365_COPILOT_UNIT_TEST
      ) {
        this.promptedProxyCertThisSession = true;
        const action = await vscode.window.showWarningMessage(
          "Microsoft 365 Copilot Bridge could not verify the Microsoft 365 certificate (likely a corporate SSL-inspecting proxy). Trust your OS certificate store for Microsoft 365 endpoints? Certificate verification stays on.",
          "Trust OS Certificates",
          "Cancel",
        );
        if (action === "Trust OS Certificates") {
          await vscode.workspace
            .getConfiguration("m365CopilotBridge")
            .update(
              "network.allowCorporateProxyCerts",
              true,
              vscode.ConfigurationTarget.Global,
            );
          this.resetAgents();
          try {
            return await this.performHttpsRequest(url, options);
          } catch (retryErr: any) {
            if (this.isTlsCertError(retryErr)) {
              throw new Error(
                `${retryErr?.message || retryErr}. Install your corporate root CA in the OS certificate store or set NODE_EXTRA_CA_CERTS to its PEM file, then reload VS Code.`,
              );
            }
            throw retryErr;
          }
        }
      }
      throw err;
    }
  }

  private static performHttpsRequest(
    rawUrl: string,
    options: TransportRequestOptions,
    redirectDepth: number = 0,
  ): Promise<TransportResponse> {
    return new Promise<TransportResponse>((resolve, reject) => {
      if (options.signal?.aborted) {
        const abortErr = new Error("The operation was aborted.");
        abortErr.name = "AbortError";
        reject(abortErr);
        return;
      }

      let parsed: URL;
      try {
        parsed = new URL(rawUrl);
      } catch (e) {
        reject(e);
        return;
      }

      if (!isApprovedM365Host(rawUrl) || parsed.protocol !== "https:") {
        reject(
          new Error(
            `[M365Transport] Blocked redirect or request to non-Microsoft URL: ${rawUrl}`,
          ),
        );
        return;
      }

      const reqHeaders: Record<string, string> = {
        ...(options.headers || {}),
      };
      const bodyBuf =
        options.body !== undefined
          ? Buffer.isBuffer(options.body)
            ? options.body
            : Buffer.from(options.body, "utf8")
          : undefined;

      if (
        bodyBuf &&
        !Object.keys(reqHeaders).some(
          (k) => k.toLowerCase() === "content-length",
        )
      ) {
        reqHeaders["Content-Length"] = String(bodyBuf.byteLength);
      }

      const req = https.request(
        parsed,
        {
          method: options.method || "GET",
          headers: reqHeaders,
          agent: this.getHttpsAgent(rawUrl, false),
        },
        (res) => {
          const status = res.statusCode || 0;

          if (
            options.allowRedirects !== false &&
            [301, 302, 303, 307, 308].includes(status) &&
            res.headers.location &&
            redirectDepth < 3
          ) {
            const nextUrl = new URL(res.headers.location, parsed).toString();
            if (isApprovedM365Host(nextUrl)) {
              res.resume();
              this.performHttpsRequest(
                nextUrl,
                {
                  ...options,
                  method: status === 303 ? "GET" : options.method,
                  body: status === 303 ? undefined : options.body,
                },
                redirectDepth + 1,
              ).then(resolve, reject);
              return;
            }
          }

          if (timeoutTimer) {
            clearTimeout(timeoutTimer);
            timeoutTimer = undefined;
          }

          const rawHeaders = res.headers;
          const headersWrapper: TransportHeaders = {
            get(name: string): string | null {
              const val = rawHeaders[name.toLowerCase()];
              if (Array.isArray(val)) return val.join(", ");
              return typeof val === "string" ? val : null;
            },
            getSetCookie(): string[] {
              const sc = rawHeaders["set-cookie"];
              if (Array.isArray(sc)) return sc;
              if (typeof sc === "string") return [sc];
              return [];
            },
            raw() {
              return rawHeaders;
            },
          };

          let bodyConsumed = false;
          const readFullBuffer = (): Promise<Buffer> => {
            if (bodyConsumed) {
              return Promise.reject(new Error("Response body already consumed"));
            }
            bodyConsumed = true;
            return new Promise<Buffer>((resBuf, rejBuf) => {
              const chunks: Buffer[] = [];
              res.on("data", (c: Buffer) => chunks.push(c));
              res.on("end", () => resBuf(Buffer.concat(chunks)));
              res.on("error", (e) => rejBuf(e));
            });
          };

          resolve({
            status,
            ok: status >= 200 && status < 300,
            headers: headersWrapper,
            async text(): Promise<string> {
              const buf = await readFullBuffer();
              return buf.toString("utf8");
            },
            async json<T = any>(): Promise<T> {
              const buf = await readFullBuffer();
              return JSON.parse(buf.toString("utf8")) as T;
            },
          });
        },
      );

      let timeoutTimer: NodeJS.Timeout | undefined;
      if (options.timeoutMs && options.timeoutMs > 0) {
        timeoutTimer = setTimeout(() => {
          req.destroy(
            new Error(`Request timed out after ${options.timeoutMs}ms`),
          );
        }, options.timeoutMs);
      }

      const onAbort = () => {
        if (timeoutTimer) clearTimeout(timeoutTimer);
        const abortErr = new Error("The operation was aborted.");
        abortErr.name = "AbortError";
        req.destroy(abortErr);
        reject(abortErr);
      };

      if (options.signal) {
        options.signal.addEventListener("abort", onAbort, { once: true });
      }

      req.on("error", (err) => {
        if (timeoutTimer) clearTimeout(timeoutTimer);
        if (options.signal) {
          options.signal.removeEventListener("abort", onAbort);
        }
        reject(err);
      });

      req.on("close", () => {
        if (options.signal) {
          options.signal.removeEventListener("abort", onAbort);
        }
      });

      if (bodyBuf) {
        req.write(bodyBuf);
      }
      req.end();
    });
  }
}
