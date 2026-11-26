// Bundles the Electron main process (ESM) and preload (CJS, required by sandboxed preloads).
// Main is fully self-contained (agent/lib + exceljs + xlsx inlined) so the packaged app
// needs no node_modules: just dist/ and the eve server output in .output/.
import { build, context } from "esbuild";

const watch = process.argv.includes("--watch");
const common = { bundle: true, platform: "node", target: "node24", external: ["electron"], sourcemap: true, logLevel: "info" };
const configs = [
  {
    ...common,
    entryPoints: ["electron/main.ts"],
    format: "esm",
    outfile: "dist/electron/main.mjs",
    // CJS dependencies (exceljs) call require() for node builtins.
    banner: { js: 'import { createRequire as __cr } from "node:module"; const require = __cr(import.meta.url);' },
  },
  {
    ...common,
    entryPoints: ["electron/drafts-worker.ts"],
    format: "esm",
    outfile: "dist/electron/drafts-worker.mjs",
    banner: { js: 'import { createRequire as __cr } from "node:module"; const require = __cr(import.meta.url);' },
  },
  { ...common, entryPoints: ["electron/preload.ts"], format: "cjs", outfile: "dist/electron/preload.cjs" },
];

if (watch) {
  for (const c of configs) await (await context(c)).watch();
} else {
  await Promise.all(configs.map((c) => build(c)));
}
