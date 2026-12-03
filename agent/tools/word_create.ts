import { defineTool } from "eve/tools";
import { z } from "zod";
import { store } from "../lib/context";
import { createDocx } from "../lib/formats/word/create";
import { countWords } from "../lib/formats/word/text";
import { sessionOwner } from "../lib/session-doc";

export default defineTool({
  // Low-frequency: kept out of the tool list sent on every call; found via eve__search, called via eve__tool.
  deferred: true,
  label: { start: ({ name }) => `生成 Word 文档${name ? `「${name}」` : ""}` },
  description:
    "从零生成一个新的 Word 文档（.docx），保存到工作区并在预览中打开。用于写通知、方案、总结、报告等新文档；" +
    "修改已有文档请用 word_edit。markdown 每行一个段落：# 标题1 … ###### 标题6、> 引用、- 项目符号、1. 编号（两个空格缩进一级）、" +
    "| 表格 |、**粗体**、*斜体*。很长的文档可以先生成提纲和第一部分，再用 word_edit 的 insert 逐节补充。",
  inputSchema: z.object({
    name: z.string().min(1).max(80).describe("文件名，如「2026 年度工作总结」"),
    title: z.string().optional().describe("文档大标题（居中的标题样式）；省略则没有大标题"),
    markdown: z.string().min(1).describe("正文内容"),
    sourceDocIds: z.array(z.string()).optional().describe("参考的文档 docId（记录来源）"),
  }),
  async execute({ name, title, markdown, sourceDocIds }, ctx) {
    const s = store();
    for (const id of sourceDocIds ?? []) await s.get(id);
    let blocks: Awaited<ReturnType<typeof createDocx>>["blocks"] = [];
    const meta = await s.create({
      name: /\.docx$/i.test(name) ? name : `${name.replace(/\.[^.]+$/, "")}.docx`,
      ext: "docx",
      parentIds: sourceDocIds ?? [],
      tool: "word_create",
      // Under the file whose conversation made it (in a conversation of no file: under its first source, if any).
      owner: await sessionOwner(ctx),
      summary: title ?? name,
      write: async (outPath) => {
        ({ blocks } = await createDocx({ title, markdown, outPath }));
      },
    });
    const headings = blocks.filter((b) => b.type === "p" && /^h\d$/.test(b.role)).length;
    return { newDocId: meta.id, name: meta.name, blocks: blocks.length, headings, words: countWords(markdown + (title ?? "")) };
  },
  toModelOutput(out) {
    return {
      type: "text",
      value: `已生成「${out.name}」（docId ${out.newDocId}）：${out.blocks} 个段落/表格，${out.headings} 个标题，约 ${out.words} 字，已在预览中打开。需要修改时对这个 docId 使用 word_edit。`,
    };
  },
});
