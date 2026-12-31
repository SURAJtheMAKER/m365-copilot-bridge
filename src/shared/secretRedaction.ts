const REDACTED = "[REDACTED]";

const SECRET_WORDS = new Set([
  "password",
  "passwd",
  "pwd",
  "passphrase",
  "secret",
  "credential",
  "credentials",
  "apikey",
  "authorization",
]);
const KEY_QUALIFIERS = new Set([
  "api",
  "access",
  "private",
  "secret",
  "signing",
  "encryption",
  "auth",
]);

/** `DB_PASSWORD`, `refreshToken`, `aws_secret_access_key` -> true; `max_tokens`, `passenger`, `author` -> false. */
function isSecretKeyName(key: string): boolean {
  const words = key
    .replace(/([a-z0-9])([A-Z])/g, "$1 $2")
    .toLowerCase()
    .split(/[^a-z0-9]+/)
    .filter(Boolean);
  if (words.length === 0) {
    return false;
  }
  if (words.some((w) => SECRET_WORDS.has(w))) {
    return true;
  }
  if (words[words.length - 1] === "token") {
    return true;
  }
  return words.some(
    (w, i) => i + 1 < words.length && words[i + 1] === "key" && KEY_QUALIFIERS.has(w),
  );
}

// Linear scan: an unterminated BEGIN line hides everything after it instead of backtracking.
function redactPrivateKeyBlocks(text: string): string {
  const beginRe = /-----BEGIN [A-Z0-9 ]*PRIVATE KEY(?: BLOCK)?-----/g;
  let out = "";
  let pos = 0;
  let match: RegExpExecArray | null;
  while ((match = beginRe.exec(text)) !== null) {
    out += text.slice(pos, match.index);
    const endIdx = text.indexOf("-----END ", match.index + match[0].length);
    let blockEnd = text.length;
    if (endIdx !== -1) {
      const endLineEnd = text.indexOf("-----", endIdx + "-----END ".length);
      blockEnd = endLineEnd === -1 ? text.length : endLineEnd + "-----".length;
    }
    out += "[REDACTED PRIVATE KEY]";
    pos = blockEnd;
    beginRe.lastIndex = blockEnd;
  }
  return out + text.slice(pos);
}

/**
 * Masks obvious credentials before text leaves the machine: private key blocks, AWS access key ids,
 * JWT/Bearer/Basic tokens, common vendor tokens and `password=`/`api_key:`-style assignments.
 */
export function redactSecrets(text: string): string {
  if (!text) {
    return text;
  }
  return redactPrivateKeyBlocks(text)
    .replace(
      /\b(?:AKIA|ASIA|AGPA|AIDA|AROA|AIPA|ANPA|ANVA)[A-Z0-9]{16}\b/g,
      "[REDACTED AWS KEY ID]",
    )
    .replace(
      /\beyJ[A-Za-z0-9_-]{8,}\.[A-Za-z0-9_-]{8,}\.[A-Za-z0-9_-]{8,}/g,
      "[REDACTED JWT]",
    )
    .replace(
      /\b(?:gh[pousr]_[A-Za-z0-9]{30,}|github_pat_[A-Za-z0-9_]{40,}|sk-[A-Za-z0-9_-]{20,}|xox[abprs]-[A-Za-z0-9-]{10,})/g,
      "[REDACTED TOKEN]",
    )
    .replace(/\b(Bearer|Basic)\s+[A-Za-z0-9._~+/-]{16,}=*/gi, `$1 ${REDACTED}`)
    .replace(
      /([A-Za-z0-9_.-]{2,64})(["']?\s*[:=]\s*)("[^"\n]*"|'[^'\n]*'|[^\s"',;]{4,})/g,
      (whole, key: string, sep: string, value: string) =>
        !value.startsWith("[REDACTED") && isSecretKeyName(key)
          ? `${key}${sep}${REDACTED}`
          : whole,
    );
}
