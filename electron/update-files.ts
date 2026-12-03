/**
 * The dmg to download for a Mac's chip. The feed (latest-mac.yml) lists only the zips: the dmgs are
 * published beside them under the same name (electron-builder.yml `dmg.writeUpdateInfo: false`,
 * scripts/publish-update.mjs), so the chip's zip names its dmg. Else the first file.
 */
export function pickDmg<T extends { url: string }>(files: T[], arch: "arm64" | "x64"): T | undefined {
  const dmg = files.find((f) => f.url.endsWith(`-${arch}.dmg`));
  if (dmg) return dmg;
  const zip = files.find((f) => f.url.endsWith(`-${arch}.zip`));
  return zip ? { ...zip, url: zip.url.replace(/\.zip$/, ".dmg") } : files[0];
}
