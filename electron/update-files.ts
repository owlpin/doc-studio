/** The dmg for a Mac's chip, else the first file. */
export function pickDmg<T extends { url: string }>(files: T[], arch: "arm64" | "x64"): T | undefined {
  return files.find((f) => f.url.endsWith(`-${arch}.dmg`)) ?? files[0];
}
