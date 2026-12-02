// Microsoft Store (appx) tile images from resources/icon.png, into resources/appx/ (electron-builder's
// buildResources/appx, picked up by name). Without them the package ships Electron's sample tiles, which the
// Store rejects. Rerun after node scripts/make-icon.mjs.
// Usage: node scripts/make-appx-assets.mjs
import { mkdirSync } from "node:fs";
import sharp from "sharp";

const src = "resources/icon.png";
const out = "resources/appx";
mkdirSync(out, { recursive: true });

/** name: [width, height] — the logo is centered, as large as the height allows. */
const TILES = {
  "StoreLogo.png": [50, 50],
  "Square44x44Logo.png": [44, 44],
  "SmallTile.png": [71, 71],
  "Square150x150Logo.png": [150, 150],
  "LargeTile.png": [310, 310],
  "Wide310x150Logo.png": [310, 150],
};

for (const [name, [w, h]] of Object.entries(TILES)) {
  const logo = await sharp(src).resize(h, h, { kernel: "lanczos3" }).png().toBuffer();
  await sharp({ create: { width: w, height: h, channels: 4, background: { r: 0, g: 0, b: 0, alpha: 0 } } })
    .composite([{ input: logo, left: Math.round((w - h) / 2), top: 0 }])
    .png()
    .toFile(`${out}/${name}`);
  console.log(`wrote ${out}/${name}`);
}
