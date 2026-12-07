// Uploads a release to the auto-update source: a Tencent Cloud COS bucket (behind the EdgeOne domain set as `publish.url`
// in electron-builder.yml). Every installer the update feeds in release/ name, with its .blockmap (differential
// downloads), and this version's Mac dmgs, then the feeds themselves (latest.yml, latest-mac.yml) LAST, so clients never see a
// version whose files aren't there yet. Feeds are stored with Cache-Control: no-cache (still set the CDN not to
// cache *.yml, or clients keep seeing the old version until it expires).
//
//   COS_SECRET_ID=… COS_SECRET_KEY=… COS_BUCKET=<name>-<appid> COS_REGION=ap-shanghai npm run release:upload
//   (or put those in .env.release, git-ignored, which npm run release:upload loads)
//   COS_PREFIX: the folder in the bucket (default "doc-studio/"), matching the end of publish.url.
//   --dry-run: only list what would be uploaded.
//
// The website's download buttons link to fixed names under download/ (DOWNLOAD_LINKS below), copied inside
// COS from this release's installers; downloads still save under the versioned name.
import { createHash } from "node:crypto";
import { readdirSync, readFileSync, statSync, writeFileSync } from "node:fs";
import path from "node:path";

const release = path.resolve(import.meta.dirname, "..", "release");
const version = JSON.parse(readFileSync(path.resolve(import.meta.dirname, "..", "package.json"), "utf8")).version;
const local = readdirSync(release);
/** release/ file for a feed url (the generic provider keeps names as written; other providers turn spaces into "-"). */
const localFile = (url) => local.find((f) => f === url || f.replaceAll(" ", "-") === url);

const feeds = local.filter((f) => /^latest(-mac)?\.yml$/.test(f));
const uploads = [];
const feedUploads = [];
for (const feed of feeds) {
  const yml = readFileSync(path.join(release, feed), "utf8");
  const feedVersion = /^version:\s*(\S+)/m.exec(yml)?.[1];
  if (feedVersion !== version) {
    console.warn(`skip ${feed}: version ${feedVersion}, package.json is ${version}`);
    continue;
  }
  // The generic provider keeps spaces in file names ("Doc Studio-0.1.1-universal.dmg"); YAML may quote them.
  for (const [, raw] of yml.matchAll(/^\s*-\s*url:\s*(.+?)\s*$/gm)) {
    const url = raw.replace(/^(['"])(.*)\1$/, "$2");
    const file = localFile(url);
    if (!file) throw new Error(`${feed} names ${url}, which isn't in release/`);
    uploads.push({ file, name: url });
    if (local.includes(`${file}.blockmap`)) uploads.push({ file: `${file}.blockmap`, name: `${url}.blockmap` });
  }
  feedUploads.push({ file: feed, name: feed });
}
if (!feedUploads.length) throw new Error(`no update feed for ${version} in release/ (run a dist script first)`);
// Mac dmgs aren't in latest-mac.yml (dmg.writeUpdateInfo: false): they're only for first installs, via the
// website's download links below, so they're uploaded on their own, without a blockmap.
const dmgs = local.filter((f) => f.endsWith(".dmg") && f.includes(`-${version}-`));
for (const file of dmgs) {
  if (!uploads.some((u) => u.file === file)) uploads.push({ file, name: file });
}
// …but clients up to 0.1.7 pick the "前往下载" link from latest-mac.yml's files: a `-<arch>.dmg` entry, else
// the FIRST file (the x64 zip, whatever the chip). So the dmgs are listed after the zips, for them only: newer
// clients map the zip's name to the dmg (electron/update-files.ts), and the Mac updater only ever uses zips.
const macFeed = path.join(release, "latest-mac.yml");
if (dmgs.length && feedUploads.some((f) => f.file === "latest-mac.yml")) {
  let yml = readFileSync(macFeed, "utf8");
  const entries = dmgs
    .filter((f) => !yml.includes(`url: ${f}\n`))
    .map((f) => {
      const bytes = readFileSync(path.join(release, f));
      const sha512 = createHash("sha512").update(bytes).digest("base64");
      return `  - url: ${f}\n    sha512: ${sha512}\n    size: ${bytes.length}\n`;
    })
    .join("");
  if (entries) {
    yml = yml.replace(/^path:/m, `${entries}path:`);
    if (!yml.includes(entries)) throw new Error("latest-mac.yml: no `path:` line to list the dmgs before");
    writeFileSync(macFeed, yml);
    console.log(`latest-mac.yml: listed ${dmgs.join(", ")} for clients up to 0.1.7`);
  }
}

/** Fixed download links for the website: download/<name> is a copy of this release's installer. */
const DOWNLOAD_LINKS = [
  { match: /-x64\.exe$/, name: "download/Doc-Studio-Setup-x64.exe" },
  { match: /-mac-arm64\.dmg$/, name: "download/Doc-Studio-mac-arm64.dmg" },
  { match: /-mac-x64\.dmg$/, name: "download/Doc-Studio-mac-x64.dmg" },
  // The link used before the per-chip builds (old pages, bookmarks): Apple silicon.
  { match: /-mac-arm64\.dmg$/, name: "download/Doc-Studio-mac.dmg" },
];
const links = DOWNLOAD_LINKS.flatMap((l) => {
  const u = uploads.find((u) => l.match.test(u.name));
  return u ? [{ from: u.name, name: l.name }] : [];
});

const dryRun = process.argv.includes("--dry-run");
const prefix = (process.env.COS_PREFIX ?? "doc-studio/").replace(/^\/+/, "").replace(/\/?$/, "/");
const all = [...uploads.map((u) => ({ ...u, feed: false })), ...feedUploads.map((u) => ({ ...u, feed: true }))];
if (dryRun) {
  for (const u of all) console.log(`${u.file}  ->  ${prefix}${u.name}${u.feed ? "  (feed, last)" : ""}`);
  for (const l of links) console.log(`${prefix}${l.name}  =  copy of ${prefix}${l.from}`);
} else {
  const { COS_SECRET_ID: SecretId, COS_SECRET_KEY: SecretKey, COS_BUCKET: Bucket, COS_REGION: Region } = process.env;
  if (!SecretId || !SecretKey || !Bucket || !Region) throw new Error("set COS_SECRET_ID, COS_SECRET_KEY, COS_BUCKET and COS_REGION (or pass --dry-run)");
  const { default: COS } = await import("cos-nodejs-sdk-v5");
  const cos = new COS({ SecretId, SecretKey });
  // Sequential: the feeds must land after every file they name.
  for (const u of all) {
    const Key = prefix + u.name;
    process.stdout.write(`${u.file}  ->  cos://${Bucket}/${Key} … `);
    // Installers already there (same name and size: names carry the version) aren't sent again, e.g. the
    // mac files when only the Windows build is new. Feeds are always sent.
    if (!u.feed) {
      const remote = await cos.headObject({ Bucket, Region, Key }).catch(() => null);
      if (remote && Number(remote.headers?.["content-length"]) === statSync(path.join(release, u.file)).size) {
        console.log("already there");
        continue;
      }
    }
    await cos.uploadFile({
      Bucket,
      Region,
      Key,
      FilePath: path.join(release, u.file),
      SliceSize: 8 * 1024 * 1024,
      ...(u.feed ? { CacheControl: "no-cache", ContentType: "text/yaml; charset=utf-8" } : {}),
    });
    console.log("ok");
  }
  // The website's fixed links: copied inside COS (no second upload), saved under the versioned file name.
  for (const l of links) {
    const Key = prefix + l.name;
    process.stdout.write(`${prefix}${l.from}  =>  cos://${Bucket}/${Key} … `);
    await cos.putObjectCopy({
      Bucket,
      Region,
      Key,
      CopySource: `${Bucket}.cos.${Region}.myqcloud.com/${encodeURI(prefix + l.from)}`,
      MetadataDirective: "Replaced",
      ContentDisposition: `attachment; filename="${l.from}"`,
      CacheControl: "no-cache",
    });
    console.log("ok");
  }
}
