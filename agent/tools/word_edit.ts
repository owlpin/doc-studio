import { randomBytes } from "node:crypto";
import { defineTool } from "eve/tools";
import { z } from "zod";
import { describeWordChanges, makeRegex, summarizeWordDiff } from "../lib/drafts/word-engine";
import type { WordOp } from "../lib/drafts/word-ops";
import { type Block, gridCount, paraText } from "../lib/formats/word/model";
import { indexOfBlock } from "../lib/formats/word/text";
import { docIdSchema } from "../lib/schemas";
import { loadWordDoc, renumberNote, wordDrafts, wordOutcome } from "../lib/word-context";
import { store } from "../lib/context";

const anchor = {
  after: z.string().optional().describe("放在这个块之后"),
  before: z.string().optional().describe("放在这个块之前；after/before 都省略=文末"),
};

const editSchema = z.discriminatedUnion("action", [
  z.object({
    action: z.literal("rewrite"),
    id: z.string().describe("段落块 id"),
    text: z.string().describe("改写后的完整段落文字：**粗体**、*斜体*、↵ 段内换行；原有的 ⟦…⟧ 占位符必须原样保留。编号列表 / 项目符号的序号（word_read 里显示的 1. 或 -）由 Word 自动生成，不要写进来"),
    dropInline: z.boolean().optional().describe("确实要删掉段落中的图片/脚注等对象时设为 true"),
  }),
  z.object({
    action: z.literal("replace"),
    find: z.string().min(1),
    replace: z.string(),
    ids: z.array(z.string()).optional().describe("只在这些块中替换；省略=全文（含表格）"),
    regex: z.boolean().optional(),
    caseSensitive: z.boolean().optional().describe("默认区分大小写；设为 false 不区分"),
    wholeWord: z.boolean().optional().describe("英文和数字默认按整词匹配（AI 不会匹配到 email 里的 ai）；要替换单词的一部分时设为 false"),
  }),
  z.object({
    action: z.literal("insert"),
    markdown: z
      .string()
      .min(1)
      .describe("新内容，每行一个段落：# 标题1 … ###### 标题6、> 引用、- 项目符号、1. 编号、两个空格缩进一级、| 表格 |、**粗体**、*斜体*"),
    ...anchor,
  }),
  z.object({ action: z.literal("delete"), ids: z.array(z.string()).min(1) }),
  z.object({ action: z.literal("move"), ids: z.array(z.string()).min(1).describe("按给出的顺序放到新位置"), ...anchor }),
  z.object({
    action: z.literal("setCell"),
    id: z.string().describe("表格块 id"),
    row: z.number().int().min(1).describe("行号，从 1 开始"),
    col: z.number().int().min(1).describe("列号，从 1 开始"),
    text: z.string().describe("单元格的新内容；单元格有多段时用 ¶ 分隔各段（与 word_read 一致，文字本身的 ¶ 写作 \\¶），没改的段落照抄即可，占位符原样保留"),
    dropInline: z.boolean().optional(),
  }),
  z.object({
    action: z.literal("addRows"),
    id: z.string().describe("表格块 id"),
    at: z.number().int().min(1).optional().describe("新行插入后成为第几行；省略=追加到末尾"),
    rows: z.array(z.array(z.string())).min(1).describe("每行各列的文字"),
  }),
  z.object({ action: z.literal("deleteRows"), id: z.string(), rows: z.array(z.number().int().min(1)).min(1).describe("行号，从 1 开始") }),
  z.object({
    action: z.literal("addCols"),
    id: z.string().describe("表格块 id"),
    at: z.number().int().min(1).optional().describe("新列插入后成为第几列；省略=追加到最右"),
    count: z.number().int().min(1).max(20).optional().describe("插入几列，默认 1；新列为空，内容再用 setCell 填"),
  }),
  z.object({ action: z.literal("deleteCols"), id: z.string(), cols: z.array(z.number().int().min(1)).min(1).describe("列号，从 1 开始") }),
]);

type Edit = z.infer<typeof editSchema>;

function blockMatches(b: Block, re: RegExp): boolean {
  const test = (t: string) => {
    re.lastIndex = 0;
    return re.test(t);
  };
  if (b.type === "p") return !b.locked && test(paraText(b));
  if (b.type === "table") return b.rows.some((r) => r.cells.some((c) => c.paras.some((p) => test(paraText(p)))));
  return false;
}

function toOps(blocks: Block[], edits: Edit[]): WordOp[] {
  // Blocks an earlier edit of this batch deleted: a replace over the whole document leaves them out.
  const deleted = new Set<string>();
  return edits.map((e): WordOp => {
    switch (e.action) {
      case "rewrite":
        return { kind: "rewrite", id: e.id, text: e.text, ...(e.dropInline ? { dropInline: true } : {}) };
      case "replace": {
        const caseSensitive = e.caseSensitive !== false;
        const wholeWord = !e.regex && e.wholeWord !== false;
        let ids = e.ids;
        if (!ids) {
          const re = makeRegex(e.find, e.regex, caseSensitive, wholeWord);
          ids = blocks.filter((b) => !deleted.has(b.id) && blockMatches(b, re)).map((b) => b.id);
          if (!ids.length) throw new Error(`全文没有找到「${e.find}」。`);
        }
        return {
          kind: "replace",
          ids,
          find: e.find,
          replace: e.replace,
          ...(e.regex ? { regex: true } : {}),
          ...(caseSensitive ? { caseSensitive: true } : {}),
          ...(wholeWord ? { wholeWord: true } : {}),
        };
      }
      case "insert":
        return { kind: "insert", markdown: e.markdown, prefix: `n${randomBytes(2).toString("hex")}_`, ...(e.after ? { after: e.after } : {}), ...(e.before ? { before: e.before } : {}) };
      case "delete":
        for (const id of e.ids) deleted.add(id);
        return { kind: "delete", ids: e.ids };
      case "move":
        return { kind: "move", ids: e.ids, ...(e.after ? { after: e.after } : {}), ...(e.before ? { before: e.before } : {}) };
      case "setCell":
        return { kind: "cell", id: e.id, r: e.row - 1, c: e.col - 1, text: e.text, ...(e.dropInline ? { dropInline: true } : {}) };
      case "addRows": {
        const t = blocks[indexOfBlock(blocks, e.id)]!;
        const at = e.at !== undefined ? e.at - 1 : t.type === "table" ? t.rows.length : 0;
        return { kind: "addRows", id: e.id, at, rows: e.rows, prefix: `r${randomBytes(2).toString("hex")}_` };
      }
      case "deleteRows":
        return { kind: "deleteRows", id: e.id, rows: e.rows.map((r) => r - 1) };
      case "addCols": {
        const t = blocks[indexOfBlock(blocks, e.id)]!;
        const at = e.at !== undefined ? e.at - 1 : t.type === "table" ? gridCount(t) : 0;
        return { kind: "addCols", id: e.id, at, count: e.count ?? 1, prefix: `c${randomBytes(2).toString("hex")}_` };
      }
      case "deleteCols":
        return { kind: "deleteCols", id: e.id, cols: e.cols.map((c) => c - 1) };
    }
  });
}

function labelFor(edits: Edit[]): string {
  const count = (a: Edit["action"]) => edits.filter((e) => e.action === a).length;
  const parts = [
    count("rewrite") && `改写 ${count("rewrite")} 段`,
    count("replace") && `替换 ${count("replace")} 项`,
    count("insert") && "插入内容",
    count("delete") && "删除内容",
    count("move") && "调整顺序",
    (count("setCell") || count("addRows") || count("deleteRows") || count("addCols") || count("deleteCols")) && "修改表格",
  ].filter(Boolean);
  return parts.join("、");
}

export default defineTool({
  label: { start: ({ edits }) => `编辑文档（${edits?.length ?? 0} 项）` },
  description:
    "修改 Word 文档的内容，直接修改并记入变更记录（用户可对比、撤销）。edits 按顺序执行，可以一次提交多项：" +
    "rewrite 改写整段（润色、翻译、改写都用它，未改动文字的格式会保留）；replace 查找替换；insert 用 Markdown 插入新段落/标题/列表/表格；" +
    "delete 删除块；move 移动块；setCell/addRows/deleteRows/addCols/deleteCols 修改表格。块 id 来自 word_inspect/word_read；块按位置编号，插入、删除、移动后其后的块 id 会变，以返回结果里给出的新 id 为准。" +
    "长文档分批提交（每次一个章节或几十段），并用 label 写清这批做了什么。字体、颜色、标题级别、对齐等格式用 word_format。",
  inputSchema: z.object({
    docId: docIdSchema,
    label: z.string().max(40).optional().describe("这批修改的简短说明，显示在修改记录中，如「润色第一章」"),
    edits: z.array(editSchema).min(1).max(200),
  }),
  async execute({ docId, label, edits }, ctx) {
    const { meta, doc } = await loadWordDoc(docId);
    const ops = toOps(doc.blocks, edits);
    const { entry, logs, diff, renames } = await wordDrafts().addEntry(docId, { author: "agent", label: label?.trim() || labelFor(edits), ops });
    const changes = summarizeWordDiff(diff);
    return {
      docId,
      name: meta.name,
      entryId: entry.id,
      label: entry.label,
      log: logs,
      changes,
      summary: describeWordChanges(changes, logs),
      // As saved: the ids the next call must use.
      newIds: renames === null ? [] : diff.inserted.map((id) => renames?.[id] ?? id),
      renumbered: renumberNote(renames, diff.inserted),
    };
  },
  toModelOutput(out) {
    const lines = [wordOutcome(out), ...out.log.map((l) => `- ${l}`)];
    if (out.newIds.length) lines.push(`新插入的块 id：${out.newIds.join("、")}`);
    if (out.renumbered) lines.push(out.renumbered);
    return { type: "text", value: lines.join("\n") };
  },
});
