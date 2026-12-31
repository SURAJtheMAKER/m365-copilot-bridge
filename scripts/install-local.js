const fs = require("fs");
const path = require("path");
const os = require("os");

const repoRoot = path.resolve(__dirname, "..");
const pkg = JSON.parse(
  fs.readFileSync(path.join(repoRoot, "package.json"), "utf8"),
);
const extId = `${pkg.publisher}.${pkg.name}`;
const folderName = `${extId}-${pkg.version}`;
const extRoot = path.join(os.homedir(), ".vscode", "extensions");
const targetDir = path.join(extRoot, folderName);

fs.mkdirSync(extRoot, { recursive: true });

for (const entry of fs.readdirSync(extRoot)) {
  if (entry.startsWith(`${extId}-`) && entry !== folderName) {
    try {
      fs.rmSync(path.join(extRoot, entry), { recursive: true, force: true });
    } catch {
      // ignore locked folder
    }
  }
}

fs.mkdirSync(path.join(targetDir, "out"), { recursive: true });
fs.mkdirSync(path.join(targetDir, "images"), { recursive: true });

fs.copyFileSync(
  path.join(repoRoot, "package.json"),
  path.join(targetDir, "package.json"),
);
fs.copyFileSync(
  path.join(repoRoot, "README.md"),
  path.join(targetDir, "README.md"),
);
fs.cpSync(path.join(repoRoot, "out"), path.join(targetDir, "out"), {
  recursive: true,
});
fs.cpSync(path.join(repoRoot, "images"), path.join(targetDir, "images"), {
  recursive: true,
});

const extJsonPath = path.join(extRoot, "extensions.json");
if (fs.existsSync(extJsonPath)) {
  const list = JSON.parse(fs.readFileSync(extJsonPath, "utf8"));
  const filtered = list.filter(
    (e) => e.identifier && e.identifier.id !== extId,
  );
  const forwardPath = targetDir.replace(/\\/g, "/");
  const isWinDrive = /^[A-Za-z]:/.test(forwardPath);
  filtered.push({
    identifier: { id: extId },
    version: pkg.version,
    location: {
      $mid: 1,
      fsPath: targetDir,
      _sep: process.platform === "win32" ? 1 : 0,
      external: isWinDrive
        ? "file:///" +
          forwardPath.replace(
            /^([A-Za-z]):/,
            (_, d) => d.toLowerCase() + "%3A",
          )
        : "file://" + forwardPath,
      path: isWinDrive ? "/" + forwardPath : forwardPath,
      scheme: "file",
    },
    relativeLocation: folderName,
    metadata: {
      installedTimestamp: Date.now(),
      pinned: false,
      source: "vsix",
    },
  });
  fs.writeFileSync(extJsonPath, JSON.stringify(filtered));
}

console.log(
  `[install-local] Installed ${pkg.displayName} v${pkg.version} to ${targetDir}`,
);
