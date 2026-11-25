// Turns recorded frames into an animated GIF: drops repeated frames, fast-forwards the
// "waiting for the model" phase, caps long pauses. Encodes with sharp/libvips (no ffmpeg).
// Usage: node scripts/demo/build-gif.mjs <DEMO_DIR> <out.gif> [width]
import { createHash } from "node:crypto";
import { readFileSync, statSync } from "node:fs";
import path from "node:path";
import sharp from "sharp";

const [dir, out, widthArg = "1100"] = process.argv.slice(2);
const width = Number(widthArg);
const frames = JSON.parse(readFileSync(path.join(dir, "frames.json"), "utf8"));
const SPEED = { typing: 1, waiting: 3, hold: 1 };
const MAX_FRAME = 1.5;

const kept = [];
for (let i = 0; i < frames.length; i++) {
  const f = frames[i];
  const next = frames[i + 1];
  const dur = next ? (next.t - f.t) / 1000 / SPEED[f.phase] : 3;
  const h = createHash("sha1").update(readFileSync(f.file)).digest("hex");
  const last = kept.at(-1);
  if (last && last.h === h) last.dur += dur;
  else kept.push({ file: f.file, h, dur });
}
for (const k of kept) k.dur = Math.max(0.05, Math.min(k.dur, MAX_FRAME));
kept.at(-1).dur = 3.5;
const total = kept.reduce((s, k) => s + k.dur, 0);
console.log(`${frames.length} captured -> ${kept.length} unique frames, ${total.toFixed(1)}s`);

const resized = await Promise.all(
  kept.map((k) => sharp(k.file).resize({ width, kernel: "lanczos3" }).flatten({ background: "#ffffff" }).png().toBuffer()),
);
await sharp(resized, { join: { animated: true } })
  .gif({
    delay: kept.map((k) => Math.round(k.dur * 1000)),
    loop: 0,
    colours: 192,
    effort: 8,
    dither: 0.5,
    interFrameMaxError: 6, // reuse unchanged pixels between frames -> much smaller file
    reuse: true,
  })
  .toFile(out);
console.log(`wrote ${out} (${(statSync(out).size / 1024 / 1024).toFixed(1)} MB)`);
