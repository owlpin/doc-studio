import { writeFile } from "node:fs/promises";
import { embedImages, imageMarker, type DocImage } from "./images";
import type { Block } from "./model";
import { markdownToBlocks } from "./markdown";
import { openDocx, parseDocx } from "./read";
import { emptyDocx } from "./template";
import { writeDocx } from "./write";

/**
 * A new .docx from the restricted Markdown (see markdownToBlocks), with an optional title paragraph.
 * `images`: pictures placed where the Markdown has a paragraph of `imageMarker(key)`; the paragraph
 * right after a picture (its caption) is centered.
 */
export async function createDocx(opts: { title?: string; markdown: string; outPath: string; images?: DocImage[] }): Promise<{ blocks: Block[] }> {
  const base = await emptyDocx({ title: opts.title });
  const initial = await parseDocx(await openDocx(base));
  const blocks = markdownToBlocks(opts.markdown, "n");
  if (opts.title?.trim()) blocks.unshift({ type: "p", id: "t", role: "title", runs: [{ t: opts.title.trim(), m: {} }] });
  if (!blocks.length) throw new Error("文档内容为空。");
  const isMarker = (b: Block | undefined) => b?.type === "p" && b.runs.length === 1 && "t" in b.runs[0]! && b.runs[0].t.startsWith(imageMarker(""));
  blocks.forEach((b, i) => {
    if (b.type === "p" && b.role === "p" && !b.list && isMarker(blocks[i - 1]) && !isMarker(b)) b.align = "center";
  });
  let buf = await writeDocx({ base, initial, final: blocks });
  if (opts.images?.length) buf = await embedImages(buf, opts.images);
  await writeFile(opts.outPath, buf);
  return { blocks };
}

/** A new .docx holding `blocks` as they are (new content: runs carry their formatting in `set`). */
export async function createDocxFromBlocks(blocks: Block[], outPath: string): Promise<void> {
  if (!blocks.length) throw new Error("文档内容为空。");
  const base = await emptyDocx();
  const initial = await parseDocx(await openDocx(base));
  await writeFile(outPath, await writeDocx({ base, initial, final: blocks }));
}
