import { defineTool } from "eve/tools";
import { z } from "zod";
import { clipRows, loadExcelDoc, rowsWithinBudget, toMarkdownTable } from "../lib/excel-context";
import { colLetter, parseRange, rangeRef } from "../lib/formats/excel/a1";
import type { CellStyle, ConditionalFormat, DataValidation } from "../lib/drafts/ops";
import { findSheet } from "../lib/formats/excel/read";
import { docIdSchema, sheetSchema } from "../lib/formats/excel/schemas";
import { displayFormula } from "../lib/formats/excel/array-formula";

/** Columns per read: a whole wide sheet (100+ columns × 500 rows) would flood the model's context. */
const MAX_COLS = 50;
/** Conditional formats / validations listed in full; more are counted. */
const MAX_LISTED = 20;

export default defineTool({
  label: { start: () => "读取单元格" },
  description:
    "按 A1 范围读取原始单元格值（如 A1:F30、B:B、5:20），保留原始行列位置。用于查看表头之外的区域、核对具体单元格，" +
    "也会列出草稿中设置的格式、条件格式和冻结窗格（原文件自带的样式读不到）。统计汇总请用 excel_query。",
  inputSchema: z.object({
    docId: docIdSchema,
    sheet: sheetSchema,
    range: z.string().optional().describe("A1 范围；省略=从 A1 开始"),
    maxRows: z.number().int().min(1).max(500).default(50),
  }),
  async execute({ docId, sheet, range, maxRows }) {
    const { wb } = await loadExcelDoc(docId);
    const grid = findSheet(wb, sheet) as ReturnType<typeof findSheet> & {
      styles?: (Record<number, CellStyle> | undefined)[];
      conditional?: ConditionalFormat[];
      validations?: DataValidation[];
      freeze?: { rows: number; cols: number };
    };
    const full = parseRange(range ?? "A1", grid.rowCount, grid.colCount);
    if (!range) Object.assign(full, { r1: grid.rowCount - 1, c1: grid.colCount - 1 });
    const r1 = Math.min(full.r1, grid.rowCount - 1, full.r0 + maxRows - 1);
    const c1 = Math.min(full.c1, grid.colCount - 1, full.c0 + MAX_COLS - 1);
    const colsTruncated = Math.min(full.c1, grid.colCount - 1) > c1;
    const rows = [];
    const formulas: string[] = [];
    const styles: string[] = [];
    for (let r = full.r0; r <= r1; r++) {
      const st = grid.styles?.[r];
      if (st)
        for (const [c, style] of Object.entries(st))
          if (Number(c) >= full.c0 && Number(c) <= c1 && styles.length < 50) styles.push(`${colLetter(Number(c))}${r + 1}: ${JSON.stringify(style)}`);
      rows.push((grid.rows[r] ?? []).slice(full.c0, c1 + 1));
      const f = grid.formulas?.[r];
      if (f)
        for (const [c, text] of Object.entries(f))
          if (Number(c) >= full.c0 && Number(c) <= c1 && formulas.length < 50) formulas.push(`${colLetter(Number(c))}${r + 1}: ${displayFormula(text)}`);
    }
    return {
      sheet: grid.name,
      range: rows.length ? rangeRef({ r0: full.r0, c0: full.c0, r1, c1 }) : "(空)",
      firstRow: full.r0 + 1,
      columns: Array.from({ length: Math.max(0, c1 - full.c0 + 1) }, (_, i) => colLetter(full.c0 + i)),
      rows,
      truncated: full.r1 > r1 && r1 < grid.rowCount - 1,
      /** First column left out (letter) when the range was wider than MAX_COLS. */
      nextCol: colsTruncated ? colLetter(c1 + 1) : null,
      formulas,
      /** Formatting set in the draft (the file's own styles aren't read). */
      styles,
      conditional: (grid.conditional ?? []).map((f) => `${rangeRef(f)}: ${JSON.stringify(f.when)} → ${JSON.stringify(f.style)}`),
      validations: (grid.validations ?? []).map((v) => `${rangeRef(v)}: ${JSON.stringify(v.rule)}`),
      freeze: grid.freeze ?? null,
    };
  },
  toModelOutput(out) {
    const listed = (items: string[]) =>
      items.slice(0, MAX_LISTED).join("\n") + (items.length > MAX_LISTED ? `\n…等共 ${items.length} 条` : "");
    const cols = ["行", ...out.columns];
    const all = clipRows(out.rows, out.rows.length).map((r, i) => [out.firstRow + i, ...r]);
    const rows = all.slice(0, rowsWithinBudget(cols, all));
    // Rows dropped to stay within the character budget: say where to resume.
    const budgetNote =
      rows.length < all.length ? `（内容较多，只显示到第 ${out.firstRow + rows.length - 1} 行，从第 ${out.firstRow + rows.length} 行继续读取）` : "";
    return {
      type: "text",
      value:
        `「${out.sheet}」${out.range}${out.truncated ? "（已截断，可缩小范围继续读取）" : ""}${budgetNote}` +
        `${out.nextCol ? `（列过多，只读了前 ${out.columns.length} 列，从 ${out.nextCol} 列继续读取）` : ""}\n${toMarkdownTable(cols, rows)}` +
        (out.formulas.length ? `\n公式：\n${out.formulas.join("\n")}` : "") +
        (out.styles.length ? `\n草稿中设置的格式：\n${out.styles.join("\n")}` : "") +
        (out.conditional.length ? `\n条件格式：\n${listed(out.conditional)}` : "") +
        (out.validations.length ? `\n数据验证：\n${listed(out.validations)}` : "") +
        (out.freeze ? `\n冻结窗格：前 ${out.freeze.rows} 行、前 ${out.freeze.cols} 列` : ""),
    };
  },
});
