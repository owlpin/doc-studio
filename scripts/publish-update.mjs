// Uploads a release to the auto-update source: a Tencent Cloud COS bucket (behind the CDN set as `publish.url`
// in electron-builder.yml). Every installer the update feeds in release/ name, with its .blockmap (differential
// downloads), then the feeds themselves (latest.yml, ia32.yml, latest-mac.yml) LAST, so clients never see a
// version whose files aren't there yet. Feeds are stored with Cache-Control: no-cache (still set the CDN not to
// cache *.yml, or clients keep seeing the old version until it expires).
//
//   COS_SECRET_ID=… COS_SECRET_KEY=… COS_BUCKET=<name>-<appid> COS_REGION=ap-shanghai npm run release:upload
//   (or put those in .env.release, git-ignored, which npm run release:upload loads)
//   COS_PREFIX: the folder in the bucket (default "doc-studio/"), matching the end of publish.url.
//   --dry-run: only list what would be uploaded.
import { readdirSync, readFileSync } from "node:fs";
import path from "node:path";

const release = path.resolve(import.meta.dirname, "..", "release");
const version = JSON.parse(readFileSync(path.resolve(import.meta.dirname, "..", "package.json"), "utf8")).version;
const local = readdirSync(release);
/** release/ file for a feed url ("Doc-Studio-Setup-0.2.0-x64.exe" was written as "Doc Studio-Setup-0.2.0-x64.exe"). */
const localFile = (url) => local.find((f) => f === url || f.replaceAll(" ", "-") === url);

const feeds = local.filter((f) => /^(latest|ia32)(-mac)?\.yml$/.test(f));
const uploads = [];
const feedUploads = [];
for (const feed of feeds) {
  const yml = readFileSync(path.join(release, feed), "utf8");
  const feedVersion = /^version:\s*(\S+)/m.exec(yml)?.[1];
  if (feedVersion !== version) {
    console.warn(`skip ${feed}: version ${feedVersion}, package.json is ${version}`);
    continue;
  }
  for (const [, url] of yml.matchAll(/^\s*-\s*url:\s*(\S+)/gm)) {
    const file = localFile(url);
    if (!file) throw new Error(`${feed} names ${url}, which isn't in release/`);
    uploads.push({ file, name: url });
    if (local.includes(`${file}.blockmap`)) uploads.push({ file: `${file}.blockmap`, name: `${url}.blockmap` });
  }
  feedUploads.push({ file: feed, name: feed });
}
if (!feedUploads.length) throw new Error(`no update feed for ${version} in release/ (run a dist script first)`);

const dryRun = process.argv.includes("--dry-run");
const prefix = (process.env.COS_PREFIX ?? "doc-studio/").replace(/^\/+/, "").replace(/\/?$/, "/");
const all = [...uploads.map((u) => ({ ...u, feed: false })), ...feedUploads.map((u) => ({ ...u, feed: true }))];
if (dryRun) {
  for (const u of all) console.log(`${u.file}  ->  ${prefix}${u.name}${u.feed ? "  (feed, last)" : ""}`);
} else {
  const { COS_SECRET_ID: SecretId, COS_SECRET_KEY: SecretKey, COS_BUCKET: Bucket, COS_REGION: Region } = process.env;
  if (!SecretId || !SecretKey || !Bucket || !Region) throw new Error("set COS_SECRET_ID, COS_SECRET_KEY, COS_BUCKET and COS_REGION (or pass --dry-run)");
  const { default: COS } = await import("cos-nodejs-sdk-v5");
  const cos = new COS({ SecretId, SecretKey });
  // Sequential: the feeds must land after every file they name.
  for (const u of all) {
    const Key = prefix + u.name;
    process.stdout.write(`${u.file}  ->  cos://${Bucket}/${Key} … `);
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
}
