import { defineTool } from "eve/tools";
import { z } from "zod";
import { clipRows, loadSheet, rowsWithinBudget, toMarkdownTable } from "../lib/excel-context";
import { docIdSchema, querySchema, sheetSchema } from "../lib/formats/excel/schemas";
import { queryTable } from "../lib/formats/excel/table";

const MODEL_ROWS = 100;

export default defineTool({
  label: { start: () => "查询表格" },
  description:
    "对工作表做确定性的筛选 / 分组 / 聚合 / 排序（类似 SQL 的 WHERE、GROUP BY、ORDER BY、LIMIT）。" +
    "回答任何涉及数值统计的问题都必须用它计算，不要心算。列名使用 excel_inspect 返回的表头。",
  inputSchema: querySchema.extend({
    docId: docIdSchema,
    sheet: sheetSchema,
    headerRow: z.number().int().min(1).optional().describe("表头所在行号（1 起），仅在自动识别错误时指定"),
  }),
  async execute({ docId, sheet, headerRow, ...spec }) {
    const { grid, table, headerRow: hr } = await loadSheet(docId, sheet, headerRow);
    const result = queryTable(table, spec);
    return { docId, sheet: grid.name, headerRow: hr, query: spec, ...result };
  },
  toModelOutput(out) {
    const clipped = clipRows(out.rows, MODEL_ROWS);
    const shown = clipped.slice(0, rowsWithinBudget(out.columns, clipped));
    const note =
      out.totalRows > shown.length
        ? `（共 ${out.totalRows} 行，显示前 ${shown.length} 行；需要更多请加筛选或 limit）`
        : `（共 ${out.totalRows} 行）`;
    return { type: "text", value: `「${out.sheet}」查询结果${note}\n${toMarkdownTable(out.columns, shown)}` };
  },
});
