import { defineTool } from "eve/tools";
import { z } from "zod";
import { clipRows, loadExcelDoc, toMarkdownTable } from "../lib/excel-context";
import { colLetter, parseRange, rangeRef } from "../lib/formats/excel/a1";
import { findSheet } from "../lib/formats/excel/read";
import { docIdSchema, sheetSchema } from "../lib/formats/excel/schemas";

export default defineTool({
  label: { start: () => "读取单元格" },
  description:
    "按 A1 范围读取原始单元格值（如 A1:F30、B:B、5:20），保留原始行列位置。用于查看表头之外的区域、核对具体单元格。统计汇总请用 excel_query。",
  inputSchema: z.object({
    docId: docIdSchema,
    sheet: sheetSchema,
    range: z.string().optional().describe("A1 范围；省略=从 A1 开始"),
    maxRows: z.number().int().min(1).max(500).default(50),
  }),
  async execute({ docId, sheet, range, maxRows }) {
    const { wb } = await loadExcelDoc(docId);
    const grid = findSheet(wb, sheet);
    const full = parseRange(range ?? "A1", grid.rowCount, grid.colCount);
    if (!range) Object.assign(full, { r1: grid.rowCount - 1, c1: grid.colCount - 1 });
    const r1 = Math.min(full.r1, grid.rowCount - 1, full.r0 + maxRows - 1);
    const c1 = Math.min(full.c1, grid.colCount - 1);
    const rows = [];
    const formulas: string[] = [];
    for (let r = full.r0; r <= r1; r++) {
      rows.push((grid.rows[r] ?? []).slice(full.c0, c1 + 1));
      const f = grid.formulas?.[r];
      if (f)
        for (const [c, text] of Object.entries(f))
          if (Number(c) >= full.c0 && Number(c) <= c1 && formulas.length < 50) formulas.push(`${colLetter(Number(c))}${r + 1}: =${text}`);
    }
    return {
      sheet: grid.name,
      range: rows.length ? rangeRef({ r0: full.r0, c0: full.c0, r1, c1 }) : "(空)",
      firstRow: full.r0 + 1,
      columns: Array.from({ length: Math.max(0, c1 - full.c0 + 1) }, (_, i) => colLetter(full.c0 + i)),
      rows,
      truncated: full.r1 > r1 && r1 < grid.rowCount - 1,
      formulas,
    };
  },
  toModelOutput(out) {
    const cols = ["行", ...out.columns];
    const rows = clipRows(out.rows, out.rows.length).map((r, i) => [out.firstRow + i, ...r]);
    return {
      type: "text",
      value:
        `「${out.sheet}」${out.range}${out.truncated ? "（已截断，可缩小范围继续读取）" : ""}\n${toMarkdownTable(cols, rows)}` +
        (out.formulas.length ? `\n公式：\n${out.formulas.join("\n")}` : ""),
    };
  },
});
