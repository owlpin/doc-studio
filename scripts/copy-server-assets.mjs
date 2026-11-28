// Copies files the eve server resolves at runtime, which the build's file tracing can't see,
// into .output/server/node_modules. Runs after `eve build`.
import { copyFile, mkdir } from "node:fs/promises";
import { createRequire } from "node:module";
import path from "node:path";

const root = path.resolve(import.meta.dirname, "..");
const require = createRequire(path.join(root, "package.json"));
const files = [
  // agent/lib/chart-image.ts (chart pictures in Word reports); @resvg/resvg-wasm is an external dependency in agent.ts.
  ["@resvg/resvg-wasm", "index_bg.wasm"],
];
for (const [pkg, file] of files) {
  const src = require.resolve(`${pkg}/${file}`);
  const dest = path.join(root, ".output", "server", "node_modules", pkg, file);
  await mkdir(path.dirname(dest), { recursive: true });
  await copyFile(src, dest);
  console.log(`copied ${pkg}/${file}`);
}
