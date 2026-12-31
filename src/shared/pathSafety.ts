import * as fs from "fs";
import * as path from "path";
import * as vscode from "vscode";

/**
 * Filesystem guard for paths chosen by a model. The extension host must never dereference such a
 * path (stat, read, realpath) unless it provably lives inside an open workspace folder, because the
 * model's choice has not been confirmed by the user yet and a UNC/device path can leak NTLM
 * credentials or hang the host.
 */

const SENSITIVE_DIR_SEGMENTS = new Set([".ssh", ".aws", ".gnupg", ".kube"]);
const SENSITIVE_BASENAMES: readonly RegExp[] = [
  /^id_(?:rsa|dsa|ecdsa|ed25519)/i,
  /\.(?:pem|key|pfx|p12)$/i,
  /^\.env/i,
  /^\.(?:npmrc|netrc|pgpass|git-credentials)$/i,
];
const WINDOWS_DEVICE_NAME = /^(?:con|prn|aux|nul|com[1-9]|lpt[1-9])(?:\.[^\\/]*)?$/i;
const MAX_ANCESTOR_WALK = 64;

/** True for UNC (`\\host\share`, `//host/share`), Windows device (`\\.\`, `\\?\`, `NUL`, `COM1`) and stream-style paths. */
export function isUncOrDevicePath(candidate: string): boolean {
  if (typeof candidate !== "string" || candidate.includes("\0")) {
    return true;
  }
  if (/^[\\/]{2}/.test(candidate)) {
    return true;
  }
  if (process.platform === "win32") {
    if (candidate.replace(/^[A-Za-z]:/, "").includes(":")) {
      return true;
    }
    if (candidate.split(/[\\/]+/).some((seg) => WINDOWS_DEVICE_NAME.test(seg))) {
      return true;
    }
  }
  return false;
}

/** True for credential/key material locations (`.ssh`, `.aws`, `id_rsa*`, `*.pem`, `.env*`, `.git/config`, ...). */
export function isSensitivePath(candidate: string): boolean {
  const segments = String(candidate)
    .split(/[\\/]+/)
    .filter(Boolean)
    .map((s) => s.toLowerCase());
  if (segments.length === 0) {
    return false;
  }
  if (segments.some((s) => SENSITIVE_DIR_SEGMENTS.has(s))) {
    return true;
  }
  const base = segments[segments.length - 1];
  const parent = segments.length > 1 ? segments[segments.length - 2] : "";
  if (base === "config" && segments.includes(".git")) {
    return true;
  }
  if (base === "config.json" && parent === ".docker") {
    return true;
  }
  return SENSITIVE_BASENAMES.some((re) => re.test(base));
}

function isWithin(root: string, target: string): boolean {
  const rel = path.relative(root, target);
  return (
    rel === "" ||
    (rel !== ".." && !rel.startsWith(`..${path.sep}`) && !path.isAbsolute(rel))
  );
}

// Windows 8.3 aliases always carry `~<digit>` in the short base name (GIT~1, PROGRA~1.EXE).
const WINDOWS_SHORT_NAME_RE = /~\d/;

function tryRealpath(p: string): string | undefined {
  try {
    // The native implementation also expands Windows 8.3 short names (GIT~1 -> .git); fs.realpathSync keeps them as typed,
    // which would let the sensitive-path check be sidestepped through an alias.
    return fs.realpathSync.native(p);
  } catch (err: any) {
    // When the native resolver fails for a reason other than a missing path, the fallback below cannot expand an alias,
    // so a path that looks like one is refused instead of being checked under its short name.
    if (
      process.platform === "win32" &&
      err?.code !== "ENOENT" &&
      WINDOWS_SHORT_NAME_RE.test(p)
    ) {
      return undefined;
    }
    try {
      return fs.realpathSync(p);
    } catch {
      return undefined;
    }
  }
}

/** Resolves symlinks of the deepest existing ancestor and re-appends the missing tail. */
function realpathAllowingMissingTail(
  absPath: string,
  mustExist: boolean,
): string | undefined {
  const direct = tryRealpath(absPath);
  if (direct || mustExist) {
    return direct;
  }
  const tail: string[] = [];
  let current = absPath;
  for (let i = 0; i < MAX_ANCESTOR_WALK; i++) {
    const parent = path.dirname(current);
    if (parent === current) {
      return undefined;
    }
    tail.unshift(path.basename(current));
    current = parent;
    const realParent = tryRealpath(current);
    if (realParent) {
      return path.join(realParent, ...tail);
    }
  }
  return undefined;
}

function getWorkspaceFolderPaths(): string[] {
  const folders = vscode.workspace?.workspaceFolders;
  if (!Array.isArray(folders)) {
    return [];
  }
  return folders
    .map((f) => f?.uri?.fsPath)
    .filter((p): p is string => typeof p === "string" && p.length > 0);
}

/**
 * Returns the real path of `candidate` when it is inside an open workspace folder, is not a
 * UNC/device path and is not a sensitive location; otherwise `undefined`. The filesystem is only
 * touched after a lexical containment check passed. With `mustExist`, a missing target yields `undefined`.
 */
export function resolveWorkspaceContainedPath(
  candidate: string,
  options: { mustExist?: boolean } = {},
): string | undefined {
  if (typeof candidate !== "string" || !candidate.trim()) {
    return undefined;
  }
  if (isUncOrDevicePath(candidate)) {
    return undefined;
  }
  let abs: string;
  try {
    abs = path.resolve(candidate);
  } catch {
    return undefined;
  }
  if (isUncOrDevicePath(abs) || isSensitivePath(abs)) {
    return undefined;
  }

  const lexicalRoots: string[] = [];
  const realRoots: string[] = [];
  for (const root of getWorkspaceFolderPaths()) {
    const resolvedRoot = path.resolve(root);
    lexicalRoots.push(resolvedRoot);
    const realRoot = tryRealpath(resolvedRoot);
    if (realRoot) {
      lexicalRoots.push(realRoot);
      realRoots.push(realRoot);
    }
  }
  if (!lexicalRoots.some((root) => isWithin(root, abs))) {
    return undefined;
  }

  const real = realpathAllowingMissingTail(abs, options.mustExist === true);
  // Not rejected for being UNC: the native realpath resolves mapped network drives (Z:\ -> \\server\share), and
  // the containment check below already limits the result to the (equally resolved) workspace folders.
  if (!real || isSensitivePath(real)) {
    return undefined;
  }
  return realRoots.some((root) => isWithin(root, real)) ? real : undefined;
}
