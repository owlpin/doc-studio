// Recomputes an electron-builder update feed (latest.yml) after its installers were signed: signing rewrites the
// file, so the sha512 and size electron-builder wrote no longer match and electron-updater would refuse the update.
// The installers' .blockmap files are stale too and are deleted (clients then download the whole installer).
//
//   node scripts/refresh-update-feed.mjs release/latest.yml
import { createHash } from "node:crypto";
import { readdirSync, readFileSync, rmSync, statSync, writeFileSync } from "node:fs";
import path from "node:path";

const feed = process.argv[2];
if (!feed) throw new Error("usage: node scripts/refresh-update-feed.mjs <latest.yml>");
const dir = path.dirname(feed);
let yml = readFileSync(feed, "utf8");

const unquote = (s) => s.trim().replace(/^(['"])(.*)\1$/, "$2");
/** release/ file for a feed url (electron-builder may turn spaces into "-" in urls). */
const local = readdirSync(dir);
const fileFor = (url) => {
  const name = local.find((f) => f === url || f.replaceAll(" ", "-") === url);
  return name && path.join(dir, name);
};
const sha512 = (file) => createHash("sha512").update(readFileSync(file)).digest("base64");

const hashes = new Map();
yml = yml.replace(/^(\s*-\s*url:\s*)(.+)\n(\s*)sha512:\s*\S+\n(\s*)size:\s*\d+/gm, (_all, head, rawUrl, ind1, ind2) => {
  const url = unquote(rawUrl);
  const file = fileFor(url);
  if (!file) throw new Error(`${feed} names ${url}, which isn't next to it`);
  const hash = sha512(file);
  hashes.set(url, hash);
  rmSync(`${file}.blockmap`, { force: true });
  return `${head}${rawUrl}\n${ind1}sha512: ${hash}\n${ind2}size: ${statSync(file).size}`;
});
if (!hashes.size) throw new Error(`${feed}: no files found`);

// The top-level path/sha512 pair (older clients read these) follows the file it names.
const top = /^path:\s*(.+)$/m.exec(yml);
const topHash = top && hashes.get(unquote(top[1]));
if (topHash) yml = yml.replace(/^sha512:\s*\S+$/m, `sha512: ${topHash}`);

writeFileSync(feed, yml);
console.log(`updated ${feed}: ${[...hashes.keys()].join(", ")}`);
