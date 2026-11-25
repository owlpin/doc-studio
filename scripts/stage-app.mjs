// Stages the packaged app: build/app/{package.json, dist/, .output/} with no dependencies.
import { cp, mkdir, readFile, rm, writeFile } from "node:fs/promises";

const root = new URL("..", import.meta.url);
const out = new URL("build/app/", root);
await rm(out, { recursive: true, force: true });
await mkdir(out, { recursive: true });

const pkg = JSON.parse(await readFile(new URL("package.json", root), "utf8"));
await writeFile(
  new URL("package.json", out),
  JSON.stringify(
    { name: pkg.name, productName: pkg.productName, version: pkg.version, description: pkg.description, author: pkg.author, type: "module", main: "dist/electron/main.mjs" },
    null,
    2,
  ),
);
const skip = (src) => !src.endsWith(".map");
await cp(new URL("dist/", root), new URL("dist/", out), { recursive: true, filter: (s) => skip(s) && !/[\\/]dist[\\/]scripts([\\/]|$)/.test(s) });
await cp(new URL(".output/", root), new URL(".output/", out), { recursive: true, filter: skip });
// Distributor-preset model settings (see config/README.md). Validated so a typo fails the build.
// DOC_STUDIO_NO_DEFAULTS=1 (public releases): ship no presets, so no API key leaves this machine.
const defaults = new URL("config/defaults.json", root);
try {
  if (process.env.DOC_STUDIO_NO_DEFAULTS === "1") throw Object.assign(new Error("skipped"), { code: "SKIP" });
  const json = JSON.parse(await readFile(defaults, "utf8"));
  const { PRESETS } = await import("../agent/lib/model-presets.ts");
  const ids = new Set(PRESETS.map((p) => p.id));
  for (const id of [json.activeProvider, ...Object.keys(json.providers ?? {})].filter(Boolean)) {
    if (!ids.has(id)) throw new Error(`unknown provider "${id}" (valid: ${[...ids].join(", ")})`);
  }
  await writeFile(new URL("defaults.json", out), JSON.stringify(json, null, 2));
  const id = json.activeProvider ?? "(none)";
  const hasKey = Object.values(json.providers ?? {}).some((p) => p?.apiKey);
  console.log(`bundled config/defaults.json (provider: ${id}${hasKey ? ", includes an API key — readable by anyone with the app" : ""})`);
} catch (error) {
  if (error.code === "SKIP") console.log("DOC_STUDIO_NO_DEFAULTS=1: config/defaults.json not bundled");
  else if (error.code !== "ENOENT") throw new Error(`config/defaults.json is invalid: ${error.message}`);
  else console.log("no config/defaults.json: the app ships without preset model settings");
}

console.log("staged", out.pathname);
