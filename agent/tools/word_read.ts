import { defineTool } from "eve/tools";
import { z } from "zod";
import { formatBlock, indexOfBlock, listNumbers, outline } from "../lib/formats/word/text";
import { docIdSchema } from "../lib/schemas";
import { loadWordDoc } from "../lib/word-context";

const MAX_CHARS = 12_000;

export default defineTool({
  label: { start: () => "读取文档内容" },
  description:
    "读取 Word 文档正文，每个块一行，格式如 `[b12 · 标题2] 文本` / `[b13 · 正文] 文本`，表格以 Markdown 表格给出（单元格内多段用 ¶ 分隔，文字本身的 ¶ 显示为 \\¶）。" +
    "文字中 **粗体**、*斜体*、↵ 表示换行，⟦图1⟧⟦脚注1⟧⟦域1:PAGE⟧ 等是图片、脚注、域等对象的占位符。" +
    "可以按章节（标题的块 id）或块范围读取；内容过长时会截断并给出继续读取的起点。",
  inputSchema: z.object({
    docId: docIdSchema,
    section: z.string().optional().describe("标题的块 id：读取该标题下的整个章节"),
    from: z.string().optional().describe("起始块 id（含）；省略=从头或从章节开头"),
    to: z.string().optional().describe("结束块 id（含）；省略=到结尾或章节末尾"),
  }),
  async execute({ docId, section, from, to }) {
    const { meta, doc } = await loadWordDoc(docId);
    const blocks = doc.blocks;
    let start = 0;
    let end = blocks.length - 1;
    if (section) {
      const h = outline(blocks).find((o) => o.id === section);
      if (!h) throw new Error(`${section} 不是标题。先用 word_inspect 查看大纲中的标题 id。`);
      start = indexOfBlock(blocks, h.id);
      end = indexOfBlock(blocks, h.end);
    }
    if (from) start = indexOfBlock(blocks, from);
    if (to) end = indexOfBlock(blocks, to);
    if (end < start) throw new Error("结束块在起始块之前。");
    const numbers = listNumbers(blocks);
    const lines: string[] = [];
    let used = 0;
    let next: string | null = null;
    for (let i = start; i <= end; i++) {
      const b = blocks[i]!;
      if (b.type === "opaque" && b.hidden) continue;
      // A paragraph read on its own is shown whole: the model can rewrite it without losing its end.
      const line = formatBlock(b, numbers, start === end ? Infinity : MAX_CHARS);
      if (used + line.length > MAX_CHARS && lines.length) {
        next = b.id;
        break;
      }
      lines.push(line);
      used += line.length;
    }
    return { docId, name: meta.name, from: blocks[start]?.id ?? null, to: blocks[end]?.id ?? null, text: lines.join("\n"), next };
  },
  toModelOutput(out) {
    const head = `「${out.name}」${out.from ?? ""}–${out.to ?? ""}：`;
    const tail = out.next ? `\n…内容较长已截断，从 ${out.next} 继续读取（from: "${out.next}"）。` : "";
    return { type: "text", value: `${head}\n${out.text || "（没有内容）"}${tail}` };
  },
});
