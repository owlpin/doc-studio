import { stat } from "node:fs/promises";
import type { Block, Para, Run } from "./model";
import { isInline } from "./model";
import { openDocx } from "./read";

const MIME: Record<string, string> = { png: "image/png", jpg: "image/jpeg", jpeg: "image/jpeg", gif: "image/gif", bmp: "image/bmp", svg: "image/svg+xml", webp: "image/webp" };
const MAX_IMAGE = 3 * 1024 * 1024;
const MAX_TOTAL = 20 * 1024 * 1024;

/** Blocks without the raw XML the renderer has no use for. */
export function previewBlocks(blocks: Block[]): Block[] {
  const run = (r: Run): Run => {
    if ("marker" in r) return { marker: "" };
    if (isInline(r)) return { inline: r.inline, kind: r.kind, xml: "", ...(r.text ? { text: r.text } : {}), ...(r.img ? { img: r.img } : {}) };
    const { rPr: _rPr, set: _set, ...rest } = r;
    return rest;
  };
  const para = (p: Para): Para => {
    const { pPr: _pPr, ...rest } = p;
    return { ...rest, runs: p.runs.filter((r) => !("marker" in r)).map(run) };
  };
  return blocks.map((b) =>
    b.type === "p"
      ? para(b)
      : b.type === "table"
        ? { ...b, rows: b.rows.map((r) => ({ ...r, cells: r.cells.map((c) => ({ ...c, paras: c.paras.map(para) })) })) }
        : b,
  );
}

/** Encoded images per .docx (path -> file identity and image -> data URL), most recently used last. */
const imageCache = new Map<string, { stamp: string; images: Map<string, { url: string; bytes: number } | null> }>();
const KEEP_FILES = 4;

/**
 * Images referenced by the blocks, as data URLs (formats a browser can't show, like EMF, are left
 * out). Encoded images are cached per file version, so refreshing a preview doesn't unzip the
 * document and base64 its images again.
 */
export async function previewImages(filePath: string, blocks: Block[]): Promise<Record<string, string>> {
  const paths = new Set<string>();
  const visit = (p: Para) => {
    for (const r of p.runs) if (isInline(r) && r.img) paths.add(r.img);
  };
  for (const b of blocks) {
    if (b.type === "p") visit(b);
    else if (b.type === "table") for (const r of b.rows) for (const c of r.cells) c.paras.forEach(visit);
  }
  if (!paths.size) return {};
  const st = await stat(filePath);
  const stamp = `${st.ino}:${st.size}:${st.mtimeMs}`;
  let entry = imageCache.get(filePath);
  if (!entry || entry.stamp !== stamp) entry = { stamp, images: new Map() };
  imageCache.delete(filePath);
  imageCache.set(filePath, entry);
  while (imageCache.size > KEEP_FILES) imageCache.delete(imageCache.keys().next().value!);

  const missing = [...paths].filter((p) => !entry.images.has(p));
  if (missing.length) {
    const { zip } = await openDocx(filePath);
    for (const p of missing) {
      const mime = MIME[p.split(".").pop()?.toLowerCase() ?? ""];
      const f = zip.file(p);
      if (!mime || !f) {
        entry.images.set(p, null);
        continue;
      }
      const buf = await f.async("nodebuffer");
      entry.images.set(p, buf.length > MAX_IMAGE ? null : { url: `data:${mime};base64,${buf.toString("base64")}`, bytes: buf.length });
    }
  }
  const out: Record<string, string> = {};
  let total = 0;
  for (const p of paths) {
    const img = entry.images.get(p);
    if (!img || total + img.bytes > MAX_TOTAL) continue;
    total += img.bytes;
    out[p] = img.url;
  }
  return out;
}
