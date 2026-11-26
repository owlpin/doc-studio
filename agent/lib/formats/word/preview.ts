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

/** Images referenced by the blocks, as data URLs (formats a browser can't show, like EMF, are left out). */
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
  const { zip } = await openDocx(filePath);
  const out: Record<string, string> = {};
  let total = 0;
  for (const p of paths) {
    const mime = MIME[p.split(".").pop()?.toLowerCase() ?? ""];
    const f = zip.file(p);
    if (!mime || !f) continue;
    const buf = await f.async("nodebuffer");
    if (buf.length > MAX_IMAGE || total + buf.length > MAX_TOTAL) continue;
    total += buf.length;
    out[p] = `data:${mime};base64,${buf.toString("base64")}`;
  }
  return out;
}
