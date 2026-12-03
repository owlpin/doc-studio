import { defineTool } from "eve/tools";
import { z } from "zod";
import { docStats, formatBlock, listNumbers, outline } from "../lib/formats/word/text";
import { docIdSchema } from "../lib/schemas";
import { loadWordDoc } from "../lib/word-context";

/** Short documents are returned in full so a simple question needs one call. */
const FULL_TEXT_CHARS = 6000;
/** Outline headings shown; a longer outline is cut with a hint to read by section. */
const MAX_OUTLINE = 80;

export default defineTool({
  label: { start: () => "分析文档结构" },
  description:
    "查看 Word 文档的结构：大纲（各级标题及其块 id 范围、字数）、段落/表格/图片数量、总字数和注意事项；文档较短时直接附带全文。" +
    "处理任何 Word 文档前都必须先调用它。",
  inputSchema: z.object({ docId: docIdSchema }),
  async execute({ docId }) {
    const { meta, doc, draft } = await loadWordDoc(docId);
    const entries = draft.draft?.entries ?? [];
    const numbers = listNumbers(doc.blocks);
    const lines = doc.blocks.filter((b) => !(b.type === "opaque" && b.hidden)).map((b) => formatBlock(b, numbers, 2000));
    const total = lines.reduce((n, l) => n + l.length, 0);
    return {
      docId,
      name: meta.name,
      stats: docStats(doc),
      draft: entries.length
        ? { changes: entries.length, labels: entries.slice(-5).map((e) => e.label) }
        : null,
      firstId: doc.blocks[0]?.id ?? null,
      lastId: doc.blocks.at(-1)?.id ?? null,
      outline: outline(doc.blocks),
      fullText: total <= FULL_TEXT_CHARS ? lines.join("\n") : null,
    };
  },
  toModelOutput(out) {
    const s = out.stats;
    const parts = [
      `Word 文档 ${out.name}（${out.docId}）：约 ${s.words} 字，${s.paragraphs} 个段落，${s.tables} 个表格，${s.images} 张图片；块 id 从 ${out.firstId ?? "-"} 到 ${out.lastId ?? "-"}。`,
    ];
    if (out.draft)
      parts.push(
        `该文档有 ${out.draft.changes} 项修改还没写入文件（最近：${out.draft.labels.join("、")}）。以下内容已包含这些修改。`,
      );
    if (s.revisions) parts.push("注意：文档含有修订记录（按接受修订后的文字显示）；改写这些段落会去掉其中的修订标记。");
    if (s.locked) parts.push(`注意：有 ${s.locked} 个段落属于目录等域，只读。`);
    if (out.outline.length) {
      parts.push("\n大纲：");
      for (const h of out.outline.slice(0, MAX_OUTLINE))
        parts.push(`${"  ".repeat(Math.max(0, h.level - 1))}- [${h.id}] ${h.text}（${h.id}–${h.end}，约 ${h.words} 字）`);
      if (out.outline.length > MAX_OUTLINE)
        parts.push(`…大纲共 ${out.outline.length} 条，只列出前 ${MAX_OUTLINE} 条；其余章节用 word_read 或 word_search 查找。`);
    } else parts.push("文档没有标题样式的段落（无大纲）。");
    if (out.fullText !== null) parts.push("\n全文：", out.fullText || "（空文档）");
    else parts.push("\n文档较长，用 word_read 按章节或块范围读取正文，用 word_search 查找内容。");
    return { type: "text", value: parts.join("\n") };
  },
});
