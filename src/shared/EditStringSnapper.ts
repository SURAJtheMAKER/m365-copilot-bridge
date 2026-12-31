import * as vscode from "vscode";
import * as fs from "fs";
import * as path from "path";
import { resolveWorkspaceContainedPath } from "./pathSafety";

const MAX_DISK_READ_BYTES = 5 * 1024 * 1024;

const MARKER_PHRASE_RES = [
  /existing\s+code/iy,
  /rest\s+of\s+code/iy,
  /unchanged\s+code/iy,
];

function skipWhitespace(text: string, from: number): number {
  let i = from;
  while (i < text.length && /\s/.test(text[i])) i++;
  return i;
}

/**
 * True for `// ...existing code...`-style placeholder lines. Linear-time equivalent of
 * `/^\s*(?:\/\/|#|\/\*+|<!--)\s*\.\.\.\s*(?:existing\s+code|rest\s+of\s+code|unchanged\s+code)?\s*\.\.\.(?:\s*\*+\/|\s*-->)?\s*$/i`,
 * whose adjacent `\s*` groups backtrack quadratically on long whitespace runs in model-supplied snippets.
 */
export function isEllipsisMarkerLine(line: string): boolean {
  let i = skipWhitespace(line, 0);
  if (line.startsWith("//", i)) {
    i += 2;
  } else if (line[i] === "#") {
    i += 1;
  } else if (line.startsWith("<!--", i)) {
    i += 4;
  } else if (line.startsWith("/*", i)) {
    i += 2;
    while (line[i] === "*") i++;
  } else {
    return false;
  }

  i = skipWhitespace(line, i);
  if (!line.startsWith("...", i)) return false;
  i = skipWhitespace(line, i + 3);
  for (const phrase of MARKER_PHRASE_RES) {
    phrase.lastIndex = i;
    if (phrase.test(line)) {
      i = skipWhitespace(line, phrase.lastIndex);
      break;
    }
  }
  if (!line.startsWith("...", i)) return false;

  i = skipWhitespace(line, i + 3);
  if (line[i] === "*") {
    while (line[i] === "*") i++;
    if (line[i] !== "/") return false;
    i = skipWhitespace(line, i + 1);
  } else if (line.startsWith("-->", i)) {
    i = skipWhitespace(line, i + 3);
  }
  return i === line.length;
}

/**
 * Reads the latest content of `filePath` from an open VS Code `TextDocument` buffer if available,
 * falling back to reading from disk (capped at 5 MB) ONLY when the file's real path is inside an open
 * workspace folder and is not a UNC/device path or a sensitive location (keys, `.env*`, `.git/config`, ...).
 * Any other path yields `undefined` so callers simply skip snapping.
 */
export function readActiveOrDiskFileContent(
  filePath: string,
): string | undefined {
  if (!filePath) return undefined;
  try {
    const resolved = path.resolve(filePath).toLowerCase();
    const openDoc = vscode.workspace?.textDocuments?.find(
      (d) => d.uri?.fsPath && path.resolve(d.uri.fsPath).toLowerCase() === resolved,
    );
    if (openDoc && typeof openDoc.getText === "function") {
      return openDoc.getText();
    }
  } catch {
    // fall back to fs below
  }
  try {
    const safePath = resolveWorkspaceContainedPath(filePath, { mustExist: true });
    if (!safePath) return undefined;
    const stat = fs.statSync(safePath);
    if (!stat.isFile() || stat.size > MAX_DISK_READ_BYTES) {
      return undefined;
    }
    return fs.readFileSync(safePath, "utf8");
  } catch {
    return undefined;
  }
}

/**
 * Strips accidental `12: ` or `12. ` line-number prefixes (copied from `read_file`/`view` output,
 * including mixed-prefix `newStr` blocks where copied context lines have prefixes and added lines do not),
 * and snaps `oldStr` + `newStr` to the exact line endings (`\r\n` vs `\n`) and indentation of `filePath`.
 */
export function snapEditStringsToFileOnDisk(
  filePath: string,
  oldStr: string,
  newStr: string,
): { oldStr: string; newStr: string } {
  const lineNumRe = /^\s*(\d+)(?::|\.)\s?/;
  const oldRawLines = oldStr.split(/\r?\n/);
  let minStrippedNum = Infinity;
  let maxStrippedNum = -1;

  const oldHasAllNumbered =
    oldRawLines.length >= 2 &&
    oldRawLines.every((l) => !l.trim() || lineNumRe.test(l));

  let cleanOld = oldStr;
  if (oldHasAllNumbered) {
    cleanOld = oldRawLines
      .map((l) => {
        const m = lineNumRe.exec(l);
        if (m) {
          const n = parseInt(m[1], 10);
          if (n < minStrippedNum) minStrippedNum = n;
          if (n > maxStrippedNum) maxStrippedNum = n;
        }
        return l.replace(lineNumRe, "");
      })
      .join("\n");
  }

  const newRawLines = newStr.split(/\r?\n/);
  const newHasAllNumbered =
    newRawLines.length >= 2 &&
    newRawLines.every((l) => !l.trim() || lineNumRe.test(l));

  let cleanNew = newStr;
  if (newHasAllNumbered) {
    cleanNew = newRawLines.map((l) => l.replace(lineNumRe, "")).join("\n");
  } else if (oldHasAllNumbered && maxStrippedNum >= minStrippedNum) {
    cleanNew = newRawLines
      .map((l) => {
        const m = lineNumRe.exec(l);
        if (m) {
          const n = parseInt(m[1], 10);
          if (n >= Math.max(1, minStrippedNum - 5) && n <= maxStrippedNum + 50) {
            return l.replace(lineNumRe, "");
          }
        }
        return l;
      })
      .join("\n");
  }

  if (!filePath || !cleanOld) {
    return { oldStr: cleanOld, newStr: cleanNew };
  }

  const diskContent = readActiveOrDiskFileContent(filePath);
  if (!diskContent) {
    return { oldStr: cleanOld, newStr: cleanNew };
  }

  const lineBreak = diskContent.includes("\r\n") ? "\r\n" : "\n";

  try {
    if (diskContent.includes(cleanOld)) {
      const matchedEol = cleanOld.includes("\r\n") ? "\r\n" : lineBreak;
      return {
        oldStr: cleanOld,
        newStr: cleanNew.replace(/\r?\n/g, matchedEol),
      };
    }

    const crlfCandidate = cleanOld.replace(/\r?\n/g, "\r\n");
    if (diskContent.includes(crlfCandidate)) {
      return {
        oldStr: crlfCandidate,
        newStr: cleanNew.replace(/\r?\n/g, "\r\n"),
      };
    }
    const lfCandidate = cleanOld.replace(/\r?\n/g, "\n");
    if (diskContent.includes(lfCandidate)) {
      return {
        oldStr: lfCandidate,
        newStr: cleanNew.replace(/\r?\n/g, "\n"),
      };
    }

    const hasTrailingOldEol = /\r?\n$/.test(cleanOld);
    const hasTrailingNewEol = /\r?\n$/.test(cleanNew);
    const strippedOld = hasTrailingOldEol
      ? cleanOld.replace(/\r?\n$/, "")
      : cleanOld;
    const strippedNew = hasTrailingNewEol
      ? cleanNew.replace(/\r?\n$/, "")
      : cleanNew;

    const diskLines = diskContent.split(/\r?\n/);
    const targetLines = strippedOld.split(/\r?\n/);
    if (targetLines.length > 0 && targetLines.length <= diskLines.length) {
      const trimRight = (s: string) => s.trimEnd();
      for (let i = 0; i <= diskLines.length - targetLines.length; i++) {
        let matchesRTrim = true;
        for (let j = 0; j < targetLines.length; j++) {
          if (trimRight(diskLines[i + j]) !== trimRight(targetLines[j])) {
            matchesRTrim = false;
            break;
          }
        }
        if (matchesRTrim) {
          const baseSnappedOld = diskLines
            .slice(i, i + targetLines.length)
            .join(lineBreak);
          const canKeepTrailingEol =
            hasTrailingOldEol &&
            diskContent.includes(baseSnappedOld + lineBreak);
          return {
            oldStr: canKeepTrailingEol
              ? baseSnappedOld + lineBreak
              : baseSnappedOld,
            newStr:
              strippedNew.replace(/\r?\n/g, lineBreak) +
              (canKeepTrailingEol && hasTrailingNewEol ? lineBreak : ""),
          };
        }
      }

      const nonEmptyTargets = targetLines.filter((l) => l.trim().length > 0);
      if (nonEmptyTargets.length >= 2) {
        for (let i = 0; i <= diskLines.length - targetLines.length; i++) {
          let matchesTrim = true;
          for (let j = 0; j < targetLines.length; j++) {
            if (diskLines[i + j].trim() !== targetLines[j].trim()) {
              matchesTrim = false;
              break;
            }
          }
          if (matchesTrim) {
            const matchedSlice = diskLines.slice(i, i + targetLines.length);
            const indentMap = new Map<string, string>();
            for (let j = 0; j < targetLines.length; j++) {
              if (!targetLines[j].trim()) continue;
              const tInd = targetLines[j].match(/^[ \t]*/)?.[0] ?? "";
              const dInd = matchedSlice[j].match(/^[ \t]*/)?.[0] ?? "";
              if (!indentMap.has(tInd)) {
                indentMap.set(tInd, dInd);
              }
            }

            const firstNonEmptyIdx = targetLines.findIndex(
              (l) => l.trim().length > 0,
            );
            const baseDiskIndent =
              firstNonEmptyIdx !== -1
                ? (matchedSlice[firstNonEmptyIdx].match(/^[ \t]*/)?.[0] ?? "")
                : "";
            const baseTargetIndent =
              firstNonEmptyIdx !== -1
                ? (targetLines[firstNonEmptyIdx].match(/^[ \t]*/)?.[0] ?? "")
                : "";

            const adjustedNew = strippedNew
              .split(/\r?\n/)
              .map((nl) => {
                if (!nl.trim()) return "";
                const nlIndent = nl.match(/^[ \t]*/)?.[0] ?? "";
                if (indentMap.has(nlIndent)) {
                  return indentMap.get(nlIndent)! + nl.trimStart();
                }
                if (baseDiskIndent !== baseTargetIndent) {
                  if (
                    baseTargetIndent.length > 0 &&
                    nl.startsWith(baseTargetIndent)
                  ) {
                    return baseDiskIndent + nl.slice(baseTargetIndent.length);
                  }
                  if (baseTargetIndent.length === 0) {
                    return baseDiskIndent + nl;
                  }
                }
                return nl;
              })
              .join(lineBreak);

            const baseSnappedOld = matchedSlice.join(lineBreak);
            const canKeepTrailingEol =
              hasTrailingOldEol &&
              diskContent.includes(baseSnappedOld + lineBreak);

            return {
              oldStr: canKeepTrailingEol
                ? baseSnappedOld + lineBreak
                : baseSnappedOld,
              newStr:
                adjustedNew +
                (canKeepTrailingEol && hasTrailingNewEol ? lineBreak : ""),
            };
          }
        }
      }
    }
  } catch {
    // ignore disk read error
  }

  return {
    oldStr: cleanOld,
    newStr: cleanNew.replace(/\r?\n/g, lineBreak),
  };
}

/**
 * Converts an `insert_edit_into_file` (`// ...existing code...`) snippet into an exact
 * `{ oldStr, newStr }` replacement pair anchored against the target file's existing lines,
 * preserving all omitted regions between hunks so partial snippets never overwrite whole files.
 */
export function convertInsertEditToOldNew(
  filePath: string,
  code: string,
): { oldStr: string; newStr: string } | undefined {
  const diskContent = readActiveOrDiskFileContent(filePath);
  if (!diskContent || !code) {
    return undefined;
  }

  const lineBreak = diskContent.includes("\r\n") ? "\r\n" : "\n";
  const diskLines = diskContent.split(/\r?\n/);
  const codeLines = code.split(/\r?\n/);

  const hasMarkers = codeLines.some(isEllipsisMarkerLine);
  if (!hasMarkers) {
    const nonEmpty = codeLines
      .map((l, idx) => ({ text: l.trim(), idx }))
      .filter((x) => x.text.length > 0);
    if (nonEmpty.length >= 2 && codeLines.length < diskLines.length) {
      const firstAnchor = nonEmpty[0].text;
      const lastAnchor = nonEmpty[nonEmpty.length - 1].text;
      const startIdx = diskLines.findIndex((dl) => dl.trim() === firstAnchor);
      if (startIdx !== -1) {
        let endIdx = -1;
        for (
          let k = startIdx + 1;
          k < Math.min(diskLines.length, startIdx + codeLines.length + 30);
          k++
        ) {
          if (diskLines[k].trim() === lastAnchor) {
            endIdx = k;
            break;
          }
        }
        if (endIdx !== -1) {
          return snapEditStringsToFileOnDisk(
            filePath,
            diskLines.slice(startIdx, endIdx + 1).join(lineBreak),
            codeLines
              .slice(nonEmpty[0].idx, nonEmpty[nonEmpty.length - 1].idx + 1)
              .join(lineBreak),
          );
        }
      }
    }
    // No anchors matched: never fall back to replacing the whole file with an unmatched snippet.
    return undefined;
  }

  const hunks: string[][] = [];
  let currentHunk: string[] = [];
  for (const line of codeLines) {
    if (isEllipsisMarkerLine(line)) {
      if (currentHunk.some((l) => l.trim().length > 0)) {
        hunks.push(currentHunk);
      }
      currentHunk = [];
    } else {
      currentHunk.push(line);
    }
  }
  if (currentHunk.some((l) => l.trim().length > 0)) {
    hunks.push(currentHunk);
  }

  if (hunks.length === 0) {
    return undefined;
  }

  const findAnchorLine = (
    needle: string,
    searchFrom: number,
    preferCheckNext?: string,
  ): number => {
    const trimmedNeedle = needle.trim();
    if (!trimmedNeedle) return -1;
    if (preferCheckNext) {
      const trimmedNext = preferCheckNext.trim();
      for (let i = searchFrom; i < diskLines.length - 1; i++) {
        if (
          diskLines[i].trim() === trimmedNeedle &&
          diskLines[i + 1].trim() === trimmedNext
        ) {
          return i;
        }
      }
    }
    for (let i = searchFrom; i < diskLines.length; i++) {
      if (diskLines[i].trim() === trimmedNeedle) {
        return i;
      }
    }
    return -1;
  };

  const resolvedHunks: {
    diskStart: number;
    diskEnd: number;
    replacementLines: string[];
  }[] = [];
  let searchCursor = 0;

  for (const hunk of hunks) {
    const firstNonEmptyIdx = hunk.findIndex((l) => l.trim().length > 0);
    let lastNonEmptyIdx = -1;
    for (let idx = hunk.length - 1; idx >= 0; idx--) {
      if (hunk[idx].trim().length > 0) {
        lastNonEmptyIdx = idx;
        break;
      }
    }
    if (firstNonEmptyIdx === -1 || lastNonEmptyIdx === -1) continue;
    const trimmedHunk = hunk.slice(firstNonEmptyIdx, lastNonEmptyIdx + 1);

    const secondLine = trimmedHunk.length > 1 ? trimmedHunk[1] : undefined;
    const startMatch = findAnchorLine(
      trimmedHunk[0],
      searchCursor,
      secondLine,
    );
    if (startMatch === -1) {
      return undefined;
    }

    let endMatch = startMatch;
    if (trimmedHunk.length > 1) {
      const lastLine = trimmedHunk[trimmedHunk.length - 1];
      for (
        let i = startMatch + 1;
        i < Math.min(diskLines.length, startMatch + trimmedHunk.length + 40);
        i++
      ) {
        if (diskLines[i].trim() === lastLine.trim()) {
          endMatch = i;
          break;
        }
      }
    }

    const diskIndent = diskLines[startMatch].match(/^[ \t]*/)?.[0] ?? "";
    const hunkIndent = trimmedHunk[0].match(/^[ \t]*/)?.[0] ?? "";
    const alignedReplacement =
      diskIndent !== hunkIndent
        ? trimmedHunk.map((hl) => {
            if (!hl.trim()) return "";
            if (hunkIndent.length > 0 && hl.startsWith(hunkIndent)) {
              return diskIndent + hl.slice(hunkIndent.length);
            }
            if (hunkIndent.length === 0) {
              return diskIndent + hl;
            }
            return hl;
          })
        : trimmedHunk;

    resolvedHunks.push({
      diskStart: startMatch,
      diskEnd: endMatch,
      replacementLines: alignedReplacement,
    });
    searchCursor = endMatch + 1;
  }

  if (resolvedHunks.length === 0) {
    return undefined;
  }

  const overallStart = resolvedHunks[0].diskStart;
  const overallEnd = resolvedHunks[resolvedHunks.length - 1].diskEnd;
  const reconstructed: string[] = [];

  for (let hIdx = 0; hIdx < resolvedHunks.length; hIdx++) {
    const curr = resolvedHunks[hIdx];
    if (hIdx > 0) {
      const prev = resolvedHunks[hIdx - 1];
      if (curr.diskStart > prev.diskEnd + 1) {
        reconstructed.push(
          ...diskLines.slice(prev.diskEnd + 1, curr.diskStart),
        );
      }
    }
    reconstructed.push(...curr.replacementLines);
  }

  return {
    oldStr: diskLines.slice(overallStart, overallEnd + 1).join(lineBreak),
    newStr: reconstructed.join(lineBreak),
  };
}
