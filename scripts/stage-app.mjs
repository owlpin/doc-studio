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
console.log("staged", out.pathname);
