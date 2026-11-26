import type { Block } from "./model";
import { markdownToBlocks } from "./markdown";
import { openDocx, parseDocx } from "./read";
import { emptyDocx } from "./template";
import { writeDocx } from "./write";

/** A new .docx from the restricted Markdown (see markdownToBlocks), with an optional title paragraph. */
export async function createDocx(opts: { title?: string; markdown: string; outPath: string }): Promise<{ blocks: Block[] }> {
  const base = await emptyDocx({ title: opts.title });
  const initial = await parseDocx(await openDocx(base));
  const blocks = markdownToBlocks(opts.markdown, "n");
  if (opts.title?.trim()) blocks.unshift({ type: "p", id: "t", role: "title", runs: [{ t: opts.title.trim(), m: {} }] });
  if (!blocks.length) throw new Error("文档内容为空。");
  await writeDocx({ base, initial, final: blocks, outPath: opts.outPath });
  return { blocks };
}
