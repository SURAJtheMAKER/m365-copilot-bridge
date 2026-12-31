const esbuild = require("esbuild");

const isWatch = process.argv.includes("--watch");
const isProduction = process.argv.includes("--production");
const shouldInstallLocal = process.argv.includes("--install-local");

/** @type {import('esbuild').BuildOptions} */
const extensionConfig = {
  entryPoints: ["./src/extension.ts"],
  bundle: true,
  outfile: "./out/extension.js",
  external: ["vscode"],
  format: "cjs",
  platform: "node",
  target: "node18",
  sourcemap: !isProduction,
  minify: isProduction,
};

async function build() {
  try {
    if (isWatch) {
      const extCtx = await esbuild.context(extensionConfig);
      await extCtx.watch();
      console.log("[watch] Build started — watching for changes...");
    } else {
      await esbuild.build(extensionConfig);
      console.log(
        `[build] Microsoft 365 Copilot Bridge built successfully (${isProduction ? "production minified" : "development"}).`,
      );
      if (shouldInstallLocal) {
        require("./scripts/install-local.js");
      }
    }
  } catch (err) {
    console.error("Build failed:", err);
    process.exit(1);
  }
}

build();
