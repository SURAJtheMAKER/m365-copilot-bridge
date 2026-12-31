import * as fs from "fs";
import * as path from "path";
import { fileURLToPath } from "url";
import { ToolDefinition, repairJsonStringLiterals } from "./toolTypes";
import { resolveActiveWorkspaceRoot } from "./workspaceRoot";
import {
  convertInsertEditToOldNew,
  snapEditStringsToFileOnDisk,
} from "./EditStringSnapper";
import { resolveWorkspaceContainedPath } from "./pathSafety";

interface CachedLineCount {
  mtimeMs: number;
  size: number;
  totalLines: number;
}

const lineCountCache = new Map<string, CachedLineCount>();

function getCachedFileLineCount(
  absPath: string,
  stat: fs.Stats,
): number | undefined {
  if (stat.size > 512 * 1024) {
    return undefined;
  }
  const key =
    process.platform === "win32" ? absPath.toLowerCase() : absPath;
  const cached = lineCountCache.get(key);
  if (
    cached &&
    cached.mtimeMs === stat.mtimeMs &&
    cached.size === stat.size
  ) {
    return cached.totalLines;
  }
  try {
    const buf = fs.readFileSync(absPath);
    let lines = 1;
    for (let i = 0; i < buf.length; i++) {
      if (buf[i] === 0x0a) lines++;
    }
    if (lineCountCache.size >= 400) {
      const firstKey = lineCountCache.keys().next().value;
      if (firstKey) lineCountCache.delete(firstKey);
    }
    lineCountCache.set(key, {
      mtimeMs: stat.mtimeMs,
      size: stat.size,
      totalLines: lines,
    });
    return lines;
  } catch {
    return undefined;
  }
}

/**
 * Resolves a model-emitted tool name against the exact tool names provided in `availableTools`
 * (handling `copilot_` prefixes, bidirectional VS Code <-> `copilot-runtime.exe` tool aliases,
 * automatic directory path detection for `read_file` -> `list_dir`, and empty-file `edit` -> `create`).
 */
export function resolveRequestedToolName(
  emittedName: string,
  availableTools?: ToolDefinition[],
  rawArgs?: Record<string, any>,
  workspaceRootOverride?: string,
): string {
  if (!availableTools || availableTools.length === 0) {
    return emittedName;
  }

  const lower = emittedName.toLowerCase();
  const wsRoot = workspaceRootOverride || resolveActiveWorkspaceRoot();

  if (
    (lower === "read_file" ||
      lower === "copilot_readfile" ||
      lower === "readfile") &&
    rawArgs &&
    typeof rawArgs === "object"
  ) {
    const rawPath = String(
      rawArgs.filePath || rawArgs.path || rawArgs.dirPath || "",
    ).trim();
    if (rawPath) {
      const absPath =
        path.isAbsolute(rawPath) || !wsRoot
          ? rawPath
          : path.join(wsRoot, rawPath);
      try {
        // Model-chosen paths are only probed when they are provably inside the workspace.
        const safePath = resolveWorkspaceContainedPath(absPath, {
          mustExist: true,
        });
        if (safePath && fs.statSync(safePath).isDirectory()) {
          for (const dirCandidate of [
            "list_dir",
            "copilot_listDirectory",
            "listDirectory",
            "view",
          ]) {
            const foundDirTool = availableTools.find(
              (t) => t.name.toLowerCase() === dirCandidate.toLowerCase(),
            );
            if (foundDirTool) {
              return foundDirTool.name;
            }
          }
        }
      } catch {
        // ignore stat error
      }
    }
  }

  if (
    (lower === "edit" ||
      lower === "edit_file" ||
      lower === "replace_string_in_file" ||
      lower === "copilot_replacestring") &&
    rawArgs &&
    typeof rawArgs === "object"
  ) {
    const rawPath = String(rawArgs.filePath || rawArgs.path || "").trim();
    const oldVal = String(rawArgs.oldString ?? rawArgs.old_str ?? "");
    if (rawPath && !oldVal) {
      const absPath =
        path.isAbsolute(rawPath) || !wsRoot
          ? rawPath
          : path.join(wsRoot, rawPath);
      const safePath = resolveWorkspaceContainedPath(absPath);
      if (safePath && !fs.existsSync(safePath)) {
        for (const createCandidate of [
          "create",
          "create_file",
          "copilot_createFile",
        ]) {
          const foundCreate = availableTools.find(
            (t) => t.name.toLowerCase() === createCandidate.toLowerCase(),
          );
          if (foundCreate) {
            return foundCreate.name;
          }
        }
      }
    }
  }

  if (availableTools.some((t) => t.name === emittedName)) {
    return emittedName;
  }

  const ciMatch = availableTools.find((t) => t.name.toLowerCase() === lower);
  if (ciMatch) {
    return ciMatch.name;
  }

  const aliasPairs: Record<string, string[]> = {
    read_file: ["copilot_readFile", "readFile", "view"],
    copilot_readfile: ["read_file", "copilot_readFile", "view"],
    view: ["read_file", "copilot_readFile", "readFile"],
    replace_string_in_file: [
      "copilot_replaceString",
      "replaceString",
      "edit",
      "edit_file",
    ],
    copilot_replacestring: [
      "replace_string_in_file",
      "copilot_replaceString",
      "edit",
    ],
    edit: [
      "replace_string_in_file",
      "copilot_replaceString",
      "insert_edit_into_file",
    ],
    edit_file: [
      "replace_string_in_file",
      "copilot_replaceString",
      "edit",
      "insert_edit_into_file",
    ],
    multi_replace_string_in_file: [
      "copilot_multiReplaceString",
      "multiReplaceString",
    ],
    insert_edit_into_file: [
      "copilot_insertEdit",
      "insertEdit",
      "replace_string_in_file",
      "edit",
    ],
    copilot_insertedit: [
      "insert_edit_into_file",
      "copilot_insertEdit",
      "edit",
    ],
    apply_patch: ["copilot_applyPatch", "applyPatch"],
    copilot_applypatch: ["apply_patch", "copilot_applyPatch"],
    create_file: ["copilot_createFile", "createFile", "create"],
    copilot_createfile: ["create_file", "copilot_createFile", "create"],
    create: ["create_file", "copilot_createFile", "createFile"],
    create_directory: ["copilot_createDirectory", "createDirectory"],
    file_search: ["copilot_findFiles", "findFiles", "glob"],
    copilot_findfiles: ["file_search", "copilot_findFiles", "glob"],
    glob: ["file_search", "copilot_findFiles", "findFiles"],
    grep_search: ["copilot_findTextInFiles", "findTextInFiles", "grep", "rg"],
    copilot_findtextinfiles: [
      "grep_search",
      "copilot_findTextInFiles",
      "grep",
      "rg",
    ],
    grep: ["grep_search", "copilot_findTextInFiles", "rg"],
    rg: ["grep", "grep_search", "copilot_findTextInFiles"],
    semantic_search: [
      "copilot_searchCodebase",
      "searchCodebase",
      "grep_search",
      "grep",
    ],
    list_dir: ["copilot_listDirectory", "listDirectory", "view"],
    copilot_listdirectory: ["list_dir", "copilot_listDirectory", "view"],
    get_errors: ["copilot_getErrors", "getErrors"],
    get_changed_files: ["copilot_getChangedFiles", "getChangedFiles"],
    run_in_terminal: [
      "copilot_runInTerminal",
      "runInTerminal",
      "powershell",
      "bash",
    ],
    copilot_runinterminal: [
      "run_in_terminal",
      "copilot_runInTerminal",
      "powershell",
      "bash",
    ],
    powershell: ["run_in_terminal", "copilot_runInTerminal", "bash"],
    bash: ["powershell", "run_in_terminal", "copilot_runInTerminal"],
    runsubagent: ["runSubagent", "task", "execution_subagent"],
    task: ["runSubagent", "task"],
    vscode_askquestions: ["vscode_askQuestions", "ask_user"],
    ask_user: ["vscode_askQuestions", "ask_user"],
    manage_todo_list: ["manage_todo_list", "todo", "todos"],
    todo: ["manage_todo_list", "todos"],
    todos: ["manage_todo_list", "todo"],
  };

  const candidates = aliasPairs[lower] || [];
  for (const candidate of candidates) {
    const found = availableTools.find(
      (t) => t.name.toLowerCase() === candidate.toLowerCase(),
    );
    if (found) {
      return found.name;
    }
  }

  const norm = (s: string) =>
    s.toLowerCase().replace(/^copilot_/, "").replace(/[_-]/g, "");
  const targetNorm = norm(emittedName);
  const fuzzy = availableTools.find((t) => norm(t.name) === targetNorm);
  return fuzzy ? fuzzy.name : emittedName;
}

/**
 * Normalizes model-generated tool arguments so they satisfy GitHub Copilot Chat's and `copilot-runtime.exe`'s strict JSON schemas.
 */
export function normalizeToolArguments(
  toolName: string,
  rawArgs: any,
  workspaceRootOverride?: string,
  toolSchema?: Record<string, any>,
): Record<string, any> {
  let args: Record<string, any> = {};
  if (typeof rawArgs === "string") {
    try {
      args = JSON.parse(repairJsonStringLiterals(rawArgs));
    } catch {
      args = {};
    }
  } else if (rawArgs && typeof rawArgs === "object") {
    args = { ...rawArgs };
  }

  const lower = toolName.toLowerCase();
  const wsRoot = workspaceRootOverride || resolveActiveWorkspaceRoot();

  const toAbsolutePath = (p: string): string => {
    if (!p) return p;
    let cleaned = p;
    if (/^file:\/\//i.test(cleaned)) {
      try {
        cleaned = fileURLToPath(cleaned);
      } catch {
        // Invalid percent-encoding (for example `100%.txt`) must not abort the whole tool-call batch: keep the raw text.
        const raw = cleaned.replace(/^file:\/\/\/?/i, "");
        try {
          cleaned = decodeURIComponent(raw);
        } catch {
          cleaned = raw;
        }
      }
    }
    if (path.isAbsolute(cleaned) || cleaned.includes("://") || !wsRoot) {
      return cleaned;
    }
    return path.join(wsRoot, cleaned);
  };

  if (lower === "view") {
    if (!args.path) {
      const candidate =
        args.filePath ||
        args.file ||
        args.dirPath ||
        args.directory ||
        args.uri;
      if (typeof candidate === "string") {
        args.path = candidate;
      }
    }
    delete args.filePath;
    delete args.file;
    delete args.dirPath;

    if (typeof args.path === "string") {
      args.path = toAbsolutePath(args.path);
      if (
        !Array.isArray(args.view_range) &&
        typeof args.startLine === "number" &&
        typeof args.endLine === "number"
      ) {
        args.view_range = [
          Math.max(1, args.startLine),
          Math.max(args.startLine, args.endLine),
        ];
      }
      delete args.startLine;
      delete args.endLine;

      try {
        const safeViewPath = resolveWorkspaceContainedPath(args.path, {
          mustExist: true,
        });
        if (safeViewPath) {
          const stat = fs.statSync(safeViewPath);
          if (stat.isDirectory() || stat.size === 0) {
            delete args.view_range;
          } else if (stat.isFile()) {
            if (!Array.isArray(args.view_range) && stat.size > 28000) {
              args.view_range = [1, 450];
            }
            if (Array.isArray(args.view_range)) {
              const totalLines = getCachedFileLineCount(safeViewPath, stat);
              if (totalLines !== undefined) {
                if (totalLines === 0) {
                  delete args.view_range;
                } else {
                  const start = Math.min(
                    Math.max(1, Number(args.view_range[0]) || 1),
                    totalLines,
                  );
                  const rawEnd = Number(args.view_range[1]);
                  if (rawEnd === -1) {
                    if (start === 1 && stat.size <= 28000) {
                      delete args.view_range;
                    } else {
                      args.view_range = [start, -1];
                    }
                  } else {
                    const end = Math.min(
                      Math.max(start, rawEnd || start),
                      totalLines,
                    );
                    if (start === 1 && end >= totalLines && stat.size <= 28000) {
                      delete args.view_range;
                    } else {
                      args.view_range = [start, end];
                    }
                  }
                }
              }
            }
          }
        }
      } catch {
        // ignore stat error
      }
    }
  } else if (lower === "edit") {
    if (!args.path && typeof args.filePath === "string") {
      args.path = args.filePath;
      delete args.filePath;
    }
    if (typeof args.path === "string") {
      args.path = toAbsolutePath(args.path);
    }
    if (args.old_str === undefined && typeof args.oldString === "string") {
      args.old_str = args.oldString;
      delete args.oldString;
    }
    if (args.new_str === undefined && typeof args.newString === "string") {
      args.new_str = args.newString;
      delete args.newString;
    }
    if (
      args.old_str === undefined &&
      args.new_str === undefined &&
      typeof args.code === "string" &&
      typeof args.path === "string"
    ) {
      const converted = convertInsertEditToOldNew(args.path, args.code);
      if (converted) {
        args.old_str = converted.oldStr;
        args.new_str = converted.newStr;
        delete args.code;
        delete args.explanation;
      }
    }
    if (
      typeof args.path === "string" &&
      typeof args.old_str === "string" &&
      typeof args.new_str === "string"
    ) {
      const snapped = snapEditStringsToFileOnDisk(
        args.path,
        args.old_str,
        args.new_str,
      );
      args.old_str = snapped.oldStr;
      args.new_str = snapped.newStr;
    }
  } else if (lower === "create") {
    if (!args.path && typeof args.filePath === "string") {
      args.path = args.filePath;
      delete args.filePath;
    }
    if (typeof args.path === "string") {
      args.path = toAbsolutePath(args.path);
    }
    if (args.file_text === undefined && typeof args.content === "string") {
      args.file_text = args.content;
      delete args.content;
    }
    if (args.file_text === undefined && typeof args.new_str === "string") {
      args.file_text = args.new_str;
      delete args.new_str;
      delete args.old_str;
    }
  } else if (
    lower === "read_file" ||
    lower === "copilot_readfile" ||
    lower === "replace_string_in_file" ||
    lower === "copilot_replacestring" ||
    lower === "multi_replace_string_in_file" ||
    lower === "copilot_multireplacestring" ||
    lower === "insert_edit_into_file" ||
    lower === "copilot_insertedit" ||
    lower === "create_file" ||
    lower === "copilot_createfile"
  ) {
    if (!args.filePath && typeof args.path === "string") {
      args.filePath = args.path;
      delete args.path;
    }
    if (typeof args.filePath === "string") {
      args.filePath = toAbsolutePath(args.filePath);
    }
    if (lower === "read_file" || lower === "copilot_readfile") {
      if (Array.isArray(args.view_range) && args.view_range.length >= 2) {
        args.startLine = Number(args.view_range[0]) || 1;
        args.endLine = Number(args.view_range[1]) || args.startLine + 249;
        delete args.view_range;
      }
      if (typeof args.startLine !== "number") {
        args.startLine = 1;
      }
      if (typeof args.endLine !== "number") {
        args.endLine = Math.max(args.startLine + 249, 250);
      }
    }
    if (
      lower === "replace_string_in_file" ||
      lower === "copilot_replacestring"
    ) {
      if (args.oldString === undefined && typeof args.old_str === "string") {
        args.oldString = args.old_str;
        delete args.old_str;
      }
      if (args.newString === undefined && typeof args.new_str === "string") {
        args.newString = args.new_str;
        delete args.new_str;
      }
      if (
        args.oldString === undefined &&
        args.newString === undefined &&
        typeof args.code === "string" &&
        typeof args.filePath === "string"
      ) {
        const converted = convertInsertEditToOldNew(args.filePath, args.code);
        if (converted) {
          args.oldString = converted.oldStr;
          args.newString = converted.newStr;
          delete args.code;
          delete args.explanation;
        }
      }
      if (
        typeof args.filePath === "string" &&
        typeof args.oldString === "string" &&
        typeof args.newString === "string"
      ) {
        const snapped = snapEditStringsToFileOnDisk(
          args.filePath,
          args.oldString,
          args.newString,
        );
        args.oldString = snapped.oldStr;
        args.newString = snapped.newStr;
      }
    }
    if (
      (lower === "multi_replace_string_in_file" ||
        lower === "copilot_multireplacestring") &&
      Array.isArray(args.replacements)
    ) {
      args.replacements = args.replacements.map((rep: any) => {
        if (!rep || typeof rep !== "object") return rep;
        const rCopy = { ...rep };
        if (!rCopy.filePath && typeof rCopy.path === "string") {
          rCopy.filePath = rCopy.path;
          delete rCopy.path;
        }
        if (!rCopy.filePath && typeof args.filePath === "string") {
          rCopy.filePath = args.filePath;
        }
        if (typeof rCopy.filePath === "string") {
          rCopy.filePath = toAbsolutePath(rCopy.filePath);
        }
        if (rCopy.oldString === undefined && typeof rCopy.old_str === "string") {
          rCopy.oldString = rCopy.old_str;
          delete rCopy.old_str;
        }
        if (rCopy.newString === undefined && typeof rCopy.new_str === "string") {
          rCopy.newString = rCopy.new_str;
          delete rCopy.new_str;
        }
        if (
          typeof rCopy.filePath === "string" &&
          typeof rCopy.oldString === "string" &&
          typeof rCopy.newString === "string"
        ) {
          const snapped = snapEditStringsToFileOnDisk(
            rCopy.filePath,
            rCopy.oldString,
            rCopy.newString,
          );
          rCopy.oldString = snapped.oldStr;
          rCopy.newString = snapped.newStr;
        }
        return rCopy;
      });
      if (typeof args.explanation !== "string") {
        args.explanation = "Apply multiple replacements";
      }
    }
    if (lower === "create_file" || lower === "copilot_createfile") {
      if (args.content === undefined && typeof args.file_text === "string") {
        args.content = args.file_text;
        delete args.file_text;
      }
      if (args.content === undefined && typeof args.newString === "string") {
        args.content = args.newString;
        delete args.newString;
        delete args.oldString;
      }
    }
    if (
      (lower === "insert_edit_into_file" || lower === "copilot_insertedit") &&
      typeof args.explanation !== "string"
    ) {
      args.explanation = "Update file";
    }
  } else if (lower === "list_dir" || lower === "copilot_listdirectory") {
    if (!args.path && typeof args.filePath === "string") {
      args.path = args.filePath;
      delete args.filePath;
    }
    if (!args.path && typeof args.dirPath === "string") {
      args.path = args.dirPath;
      delete args.dirPath;
    }
    if (typeof args.path === "string") {
      args.path = toAbsolutePath(args.path);
    }
    delete args.startLine;
    delete args.endLine;
    delete args.view_range;
  } else if (
    lower === "create_directory" ||
    lower === "copilot_createdirectory"
  ) {
    if (!args.dirPath && typeof args.path === "string") {
      args.dirPath = args.path;
      delete args.path;
    }
    if (typeof args.dirPath === "string") {
      args.dirPath = toAbsolutePath(args.dirPath);
    }
  } else if (
    lower === "grep_search" ||
    lower === "copilot_findtextinfiles"
  ) {
    if (!args.query && typeof args.pattern === "string") {
      args.query = args.pattern;
      delete args.pattern;
    }
    if (!args.includePattern && typeof args.glob === "string") {
      args.includePattern = args.glob;
      delete args.glob;
    }
    if (typeof args.isRegexp !== "boolean") {
      args.isRegexp = false;
    }
  } else if (lower === "grep" || lower === "rg") {
    if (!args.pattern && typeof args.query === "string") {
      args.pattern = args.query;
      delete args.query;
    }
    if (!args.glob && typeof args.includePattern === "string") {
      args.glob = args.includePattern;
      delete args.includePattern;
    }
    const schemaProps = toolSchema?.properties;
    const expectsPaths = Boolean(
      (schemaProps?.paths && !schemaProps?.path) ||
        (!schemaProps && args.paths !== undefined && args.path === undefined),
    );
    if (expectsPaths) {
      if (args.paths === undefined && typeof args.path === "string") {
        args.paths = args.path;
        delete args.path;
      }
      if (typeof args.paths === "string") {
        args.paths = toAbsolutePath(args.paths);
      } else if (Array.isArray(args.paths)) {
        args.paths = args.paths.map((p: any) =>
          typeof p === "string" ? toAbsolutePath(p) : p,
        );
      }
    } else {
      if (!args.path && args.paths !== undefined) {
        args.path = Array.isArray(args.paths) ? args.paths[0] : args.paths;
        delete args.paths;
      }
      if (typeof args.path === "string") {
        args.path = toAbsolutePath(args.path);
      }
    }
    delete args.isRegexp;
  } else if (lower === "file_search" || lower === "copilot_findfiles") {
    if (!args.query && typeof args.pattern === "string") {
      args.query = args.pattern;
      delete args.pattern;
    }
    if (
      typeof args.query === "string" &&
      args.query &&
      !args.query.includes("/") &&
      !args.query.includes("*")
    ) {
      args.query = `**/*${args.query}*`;
    }
  } else if (lower === "glob") {
    if (!args.pattern && typeof args.query === "string") {
      args.pattern = args.query;
      delete args.query;
    }
    const schemaProps = toolSchema?.properties;
    const expectsPaths = Boolean(
      (schemaProps?.paths && !schemaProps?.path) ||
        (!schemaProps && args.paths !== undefined && args.path === undefined),
    );
    if (expectsPaths) {
      if (args.paths === undefined && typeof args.path === "string") {
        args.paths = args.path;
        delete args.path;
      }
      if (typeof args.paths === "string") {
        args.paths = toAbsolutePath(args.paths);
      } else if (Array.isArray(args.paths)) {
        args.paths = args.paths.map((p: any) =>
          typeof p === "string" ? toAbsolutePath(p) : p,
        );
      }
    } else {
      if (!args.path && args.paths !== undefined) {
        args.path = Array.isArray(args.paths) ? args.paths[0] : args.paths;
        delete args.paths;
      }
      if (typeof args.path === "string") {
        args.path = toAbsolutePath(args.path);
      }
    }
  } else if (
    lower === "run_in_terminal" ||
    lower === "copilot_runinterminal"
  ) {
    if (!args.command && typeof args.cmd === "string") {
      args.command = args.cmd;
      delete args.cmd;
    }
    if (typeof args.explanation !== "string" || !args.explanation) {
      args.explanation =
        typeof args.description === "string" && args.description
          ? args.description
          : "Execute command in terminal";
    }
    if (typeof args.goal !== "string" || !args.goal) {
      args.goal = args.explanation;
    }
    if (args.mode !== "sync" && args.mode !== "async") {
      args.mode = args.isBackground ? "async" : "sync";
    }
  } else if (lower === "powershell" || lower === "bash") {
    if (!args.command && typeof args.cmd === "string") {
      args.command = args.cmd;
      delete args.cmd;
    }
    if (typeof args.description !== "string" || !args.description) {
      args.description =
        typeof args.explanation === "string" && args.explanation
          ? args.explanation
          : "Run shell command";
    }
  } else if (lower === "runsubagent" || lower === "task") {
    // Strip external cloud model overrides so subagents stay on the bridged provider
    delete args.model;

    if (!args.prompt && typeof args.query === "string") {
      args.prompt = args.query;
    }
    if (typeof args.description !== "string" || !args.description) {
      args.description = "Run subagent task";
    }

    if (lower !== "runsubagent") {
      if (!args.name) {
        args.name = "subagent";
      }
      const allowedAgentTypes: string[] | undefined = Array.isArray(
        toolSchema?.properties?.agent_type?.enum,
      )
        ? toolSchema!.properties.agent_type.enum.filter(
            (v: any): v is string => typeof v === "string" && v.length > 0,
          )
        : undefined;
      const requestedType =
        typeof args.agent_type === "string" ? args.agent_type.trim() : "";
      if (!requestedType) {
        args.agent_type = "general-purpose";
      } else if (allowedAgentTypes && allowedAgentTypes.length > 0) {
        const matchedType = allowedAgentTypes.find(
          (v) => v === requestedType || v.toLowerCase() === requestedType.toLowerCase(),
        );
        args.agent_type = matchedType || "general-purpose";
      } else {
        args.agent_type = requestedType;
      }
    }
  } else if (lower === "apply_patch" || lower === "copilot_applypatch") {
    if (!args.input && typeof args.patch === "string") {
      args.input = args.patch;
      delete args.patch;
    }
    if (typeof args.explanation !== "string") {
      args.explanation = "Apply patch";
    }
  }

  return args;
}
