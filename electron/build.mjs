// Bundles the Electron main process (ESM) and the preloads (CJS, required by sandboxed preloads).
// Main is fully self-contained (agent/lib + exceljs + xlsx inlined) so the packaged app
// needs no node_modules: just dist/ and the eve server output in .output/.
import { rm } from "node:fs/promises";
import { build, context } from "esbuild";

const watch = process.argv.includes("--watch");

// Minified (names kept for readable errors; sourcemaps map stack traces back): main.mjs is parsed on every launch.
const common = {
  bundle: true,
  platform: "node",
  target: "node24",
  external: ["electron"],
  sourcemap: true,
  minify: !watch,
  keepNames: true,
  legalComments: "none",
  logLevel: "info",
};
const configs = [
  {
    ...common,
    // Main and the drafts worker in one split build: code they share (exceljs, xlsx, agent/lib) is one
    // chunk instead of two copies, and dynamic import()s (AI SDK providers, "测试连接") stay lazy chunks
    // that are only parsed when used.
    entryPoints: ["electron/main.ts", "electron/drafts-worker.ts"],
    format: "esm",
    splitting: true,
    outdir: "dist/electron",
    outExtension: { ".js": ".mjs" },
    chunkNames: "chunks/[name]-[hash]",
    // CJS dependencies (exceljs) call require() for node builtins (the banner goes into every chunk).
    banner: { js: 'import { createRequire as __cr } from "node:module"; const require = __cr(import.meta.url);' },
  },
  { ...common, entryPoints: ["electron/preload.ts"], format: "cjs", outfile: "dist/electron/preload.cjs" },
  // The hidden PDF print window's preload: only preview + printReady.
  { ...common, entryPoints: ["electron/print-preload.ts"], format: "cjs", outfile: "dist/electron/print-preload.cjs" },
];

if (watch) {
  for (const c of configs) await (await context(c)).watch();
} else {
  // Chunk names carry content hashes: drop the previous build's so stale ones aren't packaged.
  await rm("dist/electron/chunks", { recursive: true, force: true });
  await Promise.all(configs.map((c) => build(c)));
}
