// Builds the app icon from resources/icon-source.png (any square image):
//   resources/icon.png  1024² macOS-style rounded square with transparent margin (electron-builder: mac/win/linux)
//   resources/icon.icns via iconutil (macOS only)
// Usage: node scripts/make-icon.mjs [source]   (then node scripts/make-appx-assets.mjs for the Store tiles)
import { execFileSync } from "node:child_process";
import { mkdirSync, rmSync } from "node:fs";
import sharp from "sharp";

const src = process.argv[2] ?? "resources/icon-source.png";
const SIZE = 1024;
const BODY = 824; // Apple icon grid: 824² body centered on a 1024² canvas
const RADIUS = 185;
const OFFSET = (SIZE - BODY) / 2;

const mask = Buffer.from(
  `<svg width="${BODY}" height="${BODY}"><rect width="${BODY}" height="${BODY}" rx="${RADIUS}" ry="${RADIUS}"/></svg>`,
);
const body = await sharp(src)
  .resize(BODY, BODY, { fit: "cover", kernel: "lanczos3" })
  .composite([{ input: mask, blend: "dest-in" }])
  .png()
  .toBuffer();

// Soft drop shadow like system icons.
const shadow = await sharp(
  Buffer.from(
    `<svg width="${SIZE}" height="${SIZE}"><rect x="${OFFSET}" y="${OFFSET + 12}" width="${BODY}" height="${BODY}" rx="${RADIUS}" fill="black" fill-opacity="0.28"/></svg>`,
  ),
)
  .blur(14)
  .png()
  .toBuffer();

await sharp({ create: { width: SIZE, height: SIZE, channels: 4, background: { r: 0, g: 0, b: 0, alpha: 0 } } })
  .composite([{ input: shadow }, { input: body, left: OFFSET, top: OFFSET }])
  .png()
  .toFile("resources/icon.png");
console.log("wrote resources/icon.png");

if (process.platform === "darwin") {
  const set = "resources/icon.iconset";
  rmSync(set, { recursive: true, force: true });
  mkdirSync(set);
  for (const s of [16, 32, 128, 256, 512]) {
    await sharp("resources/icon.png").resize(s, s).toFile(`${set}/icon_${s}x${s}.png`);
    await sharp("resources/icon.png").resize(s * 2, s * 2).toFile(`${set}/icon_${s}x${s}@2x.png`);
  }
  execFileSync("iconutil", ["-c", "icns", set, "-o", "resources/icon.icns"]);
  rmSync(set, { recursive: true, force: true });
  console.log("wrote resources/icon.icns");
}
