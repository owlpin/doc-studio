/** The dmg for a Mac's chip, else any dmg (older feeds had one universal dmg), else the first file. */
export function pickDmg<T extends { url: string }>(files: T[], arch: "arm64" | "x64"): T | undefined {
  return files.find((f) => f.url.endsWith(`-${arch}.dmg`)) ?? files.find((f) => f.url.endsWith(".dmg")) ?? files[0];
}
