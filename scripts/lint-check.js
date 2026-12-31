/**
 * Static Security & Architectural Linter for Microsoft 365 Copilot Bridge.
 *
 * Verifies across `src/` and `package.json`:
 * 1. ZERO global `NODE_TLS_REJECT_UNAUTHORIZED` mutations
 * 2. ZERO `--remote-allow-origins=*` or TCP `--remote-debugging-port` flags (must use `--remote-debugging-pipe`)
 * 3. ZERO plaintext token writes to disk (strictly `vscode.SecretStorage`)
 * 4. ZERO custom sidebar Webviews (`registerWebviewViewProvider`, `createWebviewPanel`) — native GitHub Copilot Chat only
 */
const fs = require("fs");
const path = require("path");

const repoRoot = path.resolve(__dirname, "..");
const srcDir = path.join(repoRoot, "src");

function collectTsFiles(dir) {
  const out = [];
  for (const entry of fs.readdirSync(dir, { withFileTypes: true })) {
    const full = path.join(dir, entry.name);
    if (entry.isDirectory()) {
      out.push(...collectTsFiles(full));
    } else if (entry.isFile() && entry.name.endsWith(".ts")) {
      out.push(full);
    }
  }
  return out;
}

const errors = [];
const tsFiles = collectTsFiles(srcDir);

for (const file of tsFiles) {
  const rel = path.relative(repoRoot, file).replace(/\\/g, "/");
  const content = fs.readFileSync(file, "utf8");
  const codeOnly = content
    .replace(/\/\*[\s\S]*?\*\//g, "")
    .replace(/^\s*\/\/.*$/gm, "");

  if (/NODE_TLS_REJECT_UNAUTHORIZED\s*=/.test(codeOnly)) {
    errors.push(`${rel}: Forbidden global NODE_TLS_REJECT_UNAUTHORIZED assignment`);
  }
  if (/--remote-allow-origins=\*/.test(codeOnly)) {
    errors.push(`${rel}: Forbidden wildcard --remote-allow-origins=* flag`);
  }
  if (/--remote-debugging-port\b/.test(codeOnly)) {
    errors.push(`${rel}: Forbidden TCP --remote-debugging-port flag (must use --remote-debugging-pipe)`);
  }
  if (/rejectUnauthorized\s*:\s*false/.test(codeOnly)) {
    errors.push(`${rel}: Forbidden rejectUnauthorized: false (trust corporate CAs instead of disabling verification)`);
  }
  if (/writeFileSync\([\s\S]{0,120}(?:token|secret|msal-cache)\.json/i.test(codeOnly)) {
    errors.push(`${rel}: Forbidden plaintext token disk write (use vscode.SecretStorage only)`);
  }
  if (/\b(?:createWebviewPanel|registerWebviewViewProvider)\b/.test(codeOnly)) {
    errors.push(`${rel}: Forbidden custom Webview registration (native GitHub Copilot Chat only)`);
  }
}

const pkgJson = JSON.parse(
  fs.readFileSync(path.join(repoRoot, "package.json"), "utf8"),
);
if (pkgJson.contributes?.views || pkgJson.contributes?.viewsContainers) {
  errors.push("package.json: Unexpected custom sidebar views contributed");
}

if (errors.length > 0) {
  console.error(
    "[lint] Failed with security/architecture violations:\n- " +
      errors.join("\n- "),
  );
  process.exit(1);
}

console.log(
  `[lint] Passed all security & native GitHub Copilot Chat invariants across ${tsFiles.length} TypeScript source files.`,
);
