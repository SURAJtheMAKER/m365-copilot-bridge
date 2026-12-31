import * as crypto from "crypto";
import * as fs from "fs";
import * as path from "path";

// On Windows a just-written file can be held for a few milliseconds by a scanner or indexer, which makes
// the rename over it fail with EPERM/EBUSY/EACCES; these clear up on their own, so the rename is retried briefly.
const RETRYABLE_RENAME_CODES = new Set(["EPERM", "EBUSY", "EACCES"]);
const RENAME_RETRY_DELAYS_MS = [5, 10, 20, 40, 80, 160];

function sleepSync(ms: number): void {
  Atomics.wait(new Int32Array(new SharedArrayBuffer(4)), 0, 0, ms);
}

function renameWithRetry(from: string, to: string): void {
  for (let attempt = 0; ; attempt++) {
    try {
      fs.renameSync(from, to);
      return;
    } catch (err: any) {
      if (
        attempt >= RENAME_RETRY_DELAYS_MS.length ||
        !RETRYABLE_RENAME_CODES.has(err?.code)
      ) {
        throw err;
      }
      sleepSync(RENAME_RETRY_DELAYS_MS[attempt]);
    }
  }
}

// A temp file that a crash left behind holds a full copy of the data (here: the bridge secret). Only files that match this
// writer's own naming and are older than any write could take are swept, so another window's write in progress is safe.
const STALE_TEMP_AGE_MS = 10 * 60 * 1000;
const TEMP_SUFFIX_RE = /^\d+\.[0-9a-f]{12}\.tmp$/;
const MAX_SYMLINK_HOPS = 8;

/** Follows symlinks so the data is written to the file behind the link and the link itself survives. */
function resolveWriteTarget(targetPath: string): string {
  let current = targetPath;
  for (let hop = 0; hop < MAX_SYMLINK_HOPS; hop++) {
    try {
      if (!fs.lstatSync(current).isSymbolicLink()) {
        return current;
      }
      current = path.resolve(path.dirname(current), fs.readlinkSync(current));
    } catch {
      return current;
    }
  }
  return current;
}

function sweepStaleTempFiles(targetPath: string): void {
  const dir = path.dirname(targetPath);
  const prefix = `.${path.basename(targetPath)}.`;
  const cutoff = Date.now() - STALE_TEMP_AGE_MS;
  try {
    for (const name of fs.readdirSync(dir)) {
      if (!name.startsWith(prefix) || !TEMP_SUFFIX_RE.test(name.slice(prefix.length))) {
        continue;
      }
      const file = path.join(dir, name);
      if (fs.lstatSync(file).mtimeMs < cutoff) {
        fs.rmSync(file, { force: true });
      }
    }
  } catch {
    // best effort: a locked or vanished file is handled by the next write
  }
}

/**
 * Writes `data` to `targetPath` atomically: a sibling temp file is written first (owner-only mode on
 * POSIX; Windows relies on the user-profile ACL) and then renamed over the target, so readers never
 * observe a partial file and a failed write never destroys the previous content. A symlinked target is
 * written through (the link is kept) and temp files left behind by a crashed writer are removed.
 */
export function writeFileAtomicSync(
  requestedPath: string,
  data: string,
  mode: number = 0o600,
): void {
  const targetPath = resolveWriteTarget(requestedPath);
  sweepStaleTempFiles(targetPath);
  const tmpPath = path.join(
    path.dirname(targetPath),
    `.${path.basename(targetPath)}.${process.pid}.${crypto.randomBytes(6).toString("hex")}.tmp`,
  );
  try {
    fs.writeFileSync(tmpPath, data, { encoding: "utf8", mode, flag: "wx" });
    renameWithRetry(tmpPath, targetPath);
  } catch (err) {
    try {
      fs.rmSync(tmpPath, { force: true });
    } catch {
      // best effort cleanup
    }
    throw err;
  }
}
