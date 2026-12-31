const fs = require("fs");
const path = require("path");
const { execFileSync } = require("child_process");

const projectDir = path.resolve(__dirname, "..");
const candidates = [
  path.join(projectDir, "node_modules", "typescript", "bin", "tsc"),
  path.join(projectDir, "..", "node_modules", "typescript", "bin", "tsc"),
];

const tscBin = candidates.find((c) => fs.existsSync(c));
if (!tscBin) {
  console.error("[tsc] Could not locate TypeScript compiler binary.");
  process.exit(1);
}

execFileSync(process.execPath, [tscBin, "--noEmit", "-p", path.join(projectDir, "tsconfig.json")], {
  cwd: projectDir,
  stdio: "inherit",
});
