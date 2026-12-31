import * as crypto from "crypto";
import * as fs from "fs";
import type * as http from "http";
import * as path from "path";

export const BRIDGE_SECRET_FILE = "bridge-secret";
const SECRET_PATTERN = /^[A-Za-z0-9_-]{43}$/;
const PATH_TOKEN_PATTERN = /^\/v1\/([A-Za-z0-9_-]{43})(?:\/|$)/;
const CHALLENGE_PATTERN = /^[A-Za-z0-9_-]{16,128}$/;

/** Restricts a path to its owner on POSIX; Windows has no chmod semantics (the profile ACL applies). */
function tightenPermissions(target: string, mode: number): void {
  if (process.platform === "win32") return;
  try {
    fs.chmodSync(target, mode);
  } catch {
    // best effort: never block start-up on a permission tweak
  }
}

/**
 * Returns the per-install loopback bridge secret shared by every VS Code window, creating it
 * atomically (temp file in the same directory + exclusive hard link) with owner-only permissions
 * on POSIX. Windows relies on the user-profile ACL because mode bits are ignored there.
 */
export function loadOrCreateBridgeSecret(homeDir: string): string {
  const filePath = path.join(homeDir, BRIDGE_SECRET_FILE);
  fs.mkdirSync(homeDir, { recursive: true, mode: 0o700 });
  tightenPermissions(homeDir, 0o700);

  for (let attempt = 0; attempt < 3; attempt++) {
    try {
      const existing = fs.readFileSync(filePath, "utf8").trim();
      if (SECRET_PATTERN.test(existing)) {
        tightenPermissions(filePath, 0o600);
        return existing;
      }
      fs.rmSync(filePath, { force: true });
    } catch (err: any) {
      if (err?.code !== "ENOENT") throw err;
    }

    const secret = crypto.randomBytes(32).toString("base64url");
    const tmpPath = `${filePath}.${process.pid}.${crypto.randomBytes(6).toString("hex")}.tmp`;
    fs.writeFileSync(tmpPath, secret, { encoding: "utf8", mode: 0o600 });
    try {
      fs.linkSync(tmpPath, filePath);
      return secret;
    } catch (err: any) {
      if (err?.code !== "EEXIST") {
        // Filesystems without hard links: publish the complete temp file with a rename instead.
        try {
          if (!fs.existsSync(filePath)) {
            fs.renameSync(tmpPath, filePath);
            return secret;
          }
        } catch (fallbackErr: any) {
          if (fallbackErr?.code !== "EEXIST") throw fallbackErr;
        }
      }
      // Another window created it first; loop and read theirs.
    } finally {
      fs.rmSync(tmpPath, { force: true });
    }
  }
  throw new Error("Unable to create local bridge secret");
}

/**
 * Accepts the secret as `Authorization: Bearer <secret>` (how VS Code sends the `Authorization` request header that
 * is written to each model in `chatLanguageModels.json`) or, for configs written by older releases, as the first
 * path segment (`/v1/<secret>/...`). The path form is deprecated: it is accepted for one more release but never
 * written.
 */
export function bridgeTokenMatches(
  req: { url?: string; headers?: http.IncomingHttpHeaders },
  secret: string,
): boolean {
  const candidates: string[] = [];
  const pathMatch = PATH_TOKEN_PATTERN.exec(req.url || "");
  if (pathMatch) candidates.push(pathMatch[1]);
  const bearer = /^Bearer\s+(\S+)$/i.exec(
    String(req.headers?.authorization || "").trim(),
  );
  if (bearer) candidates.push(bearer[1]);

  const expected = Buffer.from(secret, "utf8");
  return candidates.some((token) => {
    const presented = Buffer.from(token, "utf8");
    return (
      presented.length === expected.length &&
      crypto.timingSafeEqual(presented, expected)
    );
  });
}

/** True for a well-formed random challenge (URL-safe base64, 16-128 chars). */
export function isValidBridgeChallenge(challenge: unknown): challenge is string {
  return typeof challenge === "string" && CHALLENGE_PATTERN.test(challenge);
}

/** HMAC-SHA256 (hex) of `challenge` keyed by the bridge secret: proves knowledge of the secret without revealing it. */
export function computeBridgeProof(secret: string, challenge: string): string {
  return crypto.createHmac("sha256", secret).update(challenge).digest("hex");
}

/** Constant-time check of a peer's proof for a challenge this process generated. */
export function verifyBridgeProof(
  secret: string,
  challenge: string,
  proof: unknown,
): boolean {
  if (typeof proof !== "string" || !/^[a-f0-9]{64}$/i.test(proof)) {
    return false;
  }
  const expected = Buffer.from(computeBridgeProof(secret, challenge), "hex");
  const presented = Buffer.from(proof, "hex");
  return (
    presented.length === expected.length &&
    crypto.timingSafeEqual(presented, expected)
  );
}
