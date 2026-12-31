export interface ToolDefinition {
  name: string;
  description: string;
  inputSchema?: Record<string, any>;
  source?: "builtin" | "vscode-lm" | "mcp" | "agent" | "skill";
  isReadOnly?: boolean;
}

/**
 * Escapes literal control characters (`\n`, `\r`, `\t`) inside JSON string literals
 * and strips trailing commas before `}` or `]` so model-emitted tool arguments parse with `JSON.parse`.
 */
export function repairJsonStringLiterals(raw: string): string {
  let out = "";
  let inStr = false;
  let esc = false;
  for (let i = 0; i < raw.length; i++) {
    const ch = raw[i];
    if (inStr) {
      if (esc) {
        esc = false;
        out += ch;
      } else if (ch === "\\") {
        esc = true;
        out += ch;
      } else if (ch === '"') {
        inStr = false;
        out += ch;
      } else if (ch === "\n") {
        out += "\\n";
      } else if (ch === "\r") {
        out += "\\r";
      } else if (ch === "\t") {
        out += "\\t";
      } else {
        out += ch;
      }
    } else {
      if (ch === '"') {
        inStr = true;
      }
      out += ch;
    }
  }
  return out.replace(/,\s*([}\]])/g, "$1");
}
