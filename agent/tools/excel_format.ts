import { defineTool } from "eve/tools";
import { z } from "zod";
import { drafts, loadExcelDoc } from "../lib/excel-context";
import { draftOutcome, summarizeDiffs } from "../lib/drafts/describe";
import { cellStyleSchema, conditionalRuleSchema, validationRuleSchema, type DraftOp } from "../lib/drafts/ops";
import { parseRange } from "../lib/formats/excel/a1";
import { findSheet } from "../lib/formats/excel/read";
import { docIdSchema, sheetSchema } from "../lib/formats/excel/schemas";
import { store } from "../lib/context";
import { reviewFor } from "../lib/edit-scope";

const range = z.string().describe("A1 范围，如 A1:F1、E3:E200；整列写成 E:E");

const actionSchema = z.discriminatedUnion("type", [
  z.object({
    type: z.literal("style"),
    range,
    style: cellStyleSchema.describe("要设置的格式；字段设为 null 表示去掉该项，clear: true 表示清除全部格式"),
  }),
  z.object({
    type: z.literal("conditional"),
    range,
    rule: conditionalRuleSchema.describe("条件 + 满足时的样式，如 { when: { type: 'compare', op: 'lt', value: 60 }, style: { fill: 'FFC7CE', color: '9C0006' } }"),
  }),
  z.object({ type: z.literal("clearConditional"), range }),
  z.object({
    type: z.literal("validation"),
    range,
    rule: validationRuleSchema.describe("数据验证：{ type: 'list', values: [...] } 下拉列表，或 { type: 'number', min, max, integer } 数字范围"),
  }),
  z.object({ type: z.literal("clearValidation"), range }),
  z.object({
    type: z.literal("freeze"),
    rows: z.number().int().min(0).max(1000).describe("冻结顶部几行（如表头所在行号）"),
    cols: z.number().int().min(0).max(100).describe("冻结左侧几列"),
  }),
]);
type Action = z.infer<typeof actionSchema>;

const MAX_CELLS = 2_000_000;

export default defineTool({
  label: { start: ({ actions }) => `设置格式（${actions.length} 项）` },
  description:
    "设置表格格式，写入草稿（原文件不变，格式叠加在原有样式上）：style 加粗/斜体/文字色/填充色/对齐/数字格式（如 #,##0.00、0.0%、yyyy-mm-dd）；" +
    "conditional 条件格式（按大小比较、区间或文本包含突出显示，保存为真正的 Excel 条件格式）；validation 数据验证（下拉列表或数字范围，" +
    "预览中不符合的值标红）；freeze 冻结窗格。颜色用 6 位十六进制。",
  inputSchema: z.object({
    docId: docIdSchema,
    sheet: sheetSchema,
    actions: z.array(actionSchema).min(1).max(50),
  }),
  async execute({ docId, sheet, actions }, ctx) {
    const { meta, wb } = await loadExcelDoc(docId);
    const grid = findSheet(wb, sheet);
    const rows = Math.max(grid.rowCount, 1);
    const cols = Math.max(grid.colCount, 1);
    let cells = 0;
    const ops: DraftOp[] = actions.map((a: Action): DraftOp => {
      if (a.type === "freeze") return { kind: "freeze", sheet: grid.name, rows: a.rows, cols: a.cols };
      const r = parseRange(a.range, rows, cols);
      cells += (r.r1 - r.r0 + 1) * (r.c1 - r.c0 + 1);
      if (cells > MAX_CELLS) throw new Error(`范围过大（单次最多 ${MAX_CELLS} 个单元格）`);
      const box = { sheet: grid.name, r0: r.r0, r1: r.r1, c0: r.c0, c1: r.c1 };
      if (a.type === "style") return { kind: "format", ...box, style: a.style };
      if (a.type === "conditional") return { kind: "addConditional", ...box, rule: a.rule };
      if (a.type === "validation") return { kind: "addValidation", ...box, rule: a.rule };
      if (a.type === "clearValidation") return { kind: "clearValidation", ...box };
      return { kind: "clearConditional", ...box };
    });
    const label = actions
      .map((a) =>
        a.type === "freeze"
          ? a.rows || a.cols
            ? "冻结窗格"
            : "取消冻结"
          : `${a.type === "style" ? "格式" : a.type.includes("alidation") ? "数据验证" : "条件格式"} ${a.range.toUpperCase()}`,
      )
      .slice(0, 3)
      .join("、");
    const { entry, logs, diffs } = await drafts().addEntry(docId, { author: "agent", review: await reviewFor(ctx, meta, (id) => store().get(id)), label, ops });
    return { docId, name: meta.name, sheet: grid.name, entryId: entry.id, status: entry.status, label: entry.label, log: logs, changes: summarizeDiffs(diffs) };
  },
  toModelOutput(out) {
    return { type: "text", value: [draftOutcome(out), ...out.log.map((l) => `- ${l}`)].join("\n") };
  },
});
