import { defineTool } from "eve/tools";
import { z } from "zod";
import { describeWordChanges, summarizeWordDiff } from "../lib/drafts/word-engine";
import { marksSchema, type WordOp } from "../lib/drafts/word-ops";
import { ROLE_LABEL } from "../lib/formats/word/model";
import { docIdSchema } from "../lib/schemas";
import { loadWordDoc, renumberNote, wordDrafts, wordOutcome } from "../lib/word-context";
import { store } from "../lib/context";

const roleSchema = z.enum(["p", "title", "h1", "h2", "h3", "h4", "h5", "h6", "quote"]);

export default defineTool({
  label: { start: () => "设置文档格式" },
  description:
    "设置 Word 文档的格式，直接修改并记入变更记录：paragraph 设置段落样式（正文 p / 标题 title / 标题1-6 h1-h6 / 引用 quote）、列表（bullet/number/none）和级别、对齐；" +
    "marks 设置文字格式（加粗、斜体、下划线、删除线、颜色、突出显示、字号、字体），可用 find 只作用于段内匹配的文字。" +
    "目标用 ids 指定块（表格块=所有单元格），或用 role 批量选中某种样式的全部段落（如把所有 h2 改为 h3、统一正文字体）。只改格式不改文字。",
  inputSchema: z.object({
    docId: docIdSchema,
    ids: z.array(z.string()).optional().describe("目标块 id"),
    role: roleSchema.optional().describe("选中所有该样式的段落（与 ids 二选一）"),
    paragraph: z
      .object({
        role: roleSchema.optional(),
        list: z.enum(["bullet", "number", "none"]).optional(),
        level: z.number().int().min(1).max(9).optional().describe("列表级别，从 1 开始"),
        align: z.enum(["left", "center", "right", "justify"]).optional(),
      })
      .optional(),
    marks: marksSchema.optional(),
    find: z.string().optional().describe("只给段落中匹配这段文字的部分设置 marks（区分大小写，英文和数字按整词匹配）"),
    caseSensitive: z.boolean().optional().describe("find 默认区分大小写；设为 false 不区分"),
    wholeWord: z.boolean().optional().describe("find 默认按整词匹配英文；要匹配单词的一部分时设为 false"),
  }),
  async execute({ docId, ids, role, paragraph, marks, find, caseSensitive, wholeWord }, ctx) {
    const { meta, doc } = await loadWordDoc(docId);
    if (!ids?.length && !role) throw new Error("请用 ids 或 role 指定要设置格式的段落。");
    // By role: list items (body paragraphs with a list on them) aren't "the body paragraphs"; a heading
    // numbered by its style is still a heading.
    const targets = ids?.length ? ids : doc.blocks.filter((b) => b.type === "p" && b.role === role && !b.locked && !(b.list && b.role === "p")).map((b) => b.id);
    if (!targets.length) throw new Error(`文档中没有「${ROLE_LABEL[role!]}」样式的段落。`);
    const ops: WordOp[] = [];
    if (paragraph && Object.values(paragraph).some((v) => v !== undefined)) {
      if (find) throw new Error("find 只能和 marks 一起用（段落样式作用于整段）。");
      ops.push({
        kind: "style",
        ids: targets,
        ...(paragraph.role ? { role: paragraph.role } : {}),
        ...(paragraph.list ? { list: paragraph.list } : {}),
        ...(paragraph.level ? { level: paragraph.level - 1 } : {}),
        ...(paragraph.align ? { align: paragraph.align } : {}),
      });
    }
    if (marks && Object.keys(marks).length) ops.push({
        kind: "format",
        ids: targets,
        ...(find ? { find, ...(caseSensitive !== false ? { caseSensitive: true } : {}), ...(wholeWord !== false ? { wholeWord: true } : {}) } : {}),
        marks,
      });
    if (!ops.length) throw new Error("没有指定要设置的格式（paragraph 或 marks）。");
    const { entry, logs, diff, renames } = await wordDrafts().addEntry(docId, { author: "agent", label: formatLabel(ops), ops });
    const changes = summarizeWordDiff(diff);
    return {
      docId,
      name: meta.name,
      entryId: entry.id,
      label: entry.label,
      log: logs,
      changes,
      summary: describeWordChanges(changes, logs),
      renumbered: renumberNote(renames),
    };
  },
  toModelOutput(out) {
    return { type: "text", value: [wordOutcome(out), ...out.log.map((l) => `- ${l}`), ...(out.renumbered ? [out.renumbered] : [])].join("\n") };
  },
});

function formatLabel(ops: WordOp[]): string {
  const n = new Set(ops.flatMap((o) => ("ids" in o ? o.ids : []))).size;
  return `设置格式（${n} 处）`;
}
