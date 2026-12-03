import { defineTool } from "eve/tools";
import { z } from "zod";
import { clipRows, loadExcelDoc, toMarkdownTable } from "../lib/excel-context";
import { colLetter } from "../lib/formats/excel/a1";
import { findSheet } from "../lib/formats/excel/read";
import { docIdSchema, sheetSchema } from "../lib/formats/excel/schemas";
import { profileTable, tableFromGrid } from "../lib/formats/excel/table";

const MAX_SHEETS = 10;

export default defineTool({
  label: { start: () => "分析表格结构" },
  description:
    "查看 Excel/CSV 文档的结构：工作表列表、尺寸、识别出的表头行、每列的类型/空值数/去重数/数值范围、前 5 行样例、合并单元格和公式数量。" +
    "处理任何表格前都必须先调用它了解结构。",
  inputSchema: z.object({
    docId: docIdSchema,
    sheet: sheetSchema.describe("只看某个工作表；省略则概览全部工作表"),
  }),
  async execute({ docId, sheet }) {
    const { meta, wb, draft } = await loadExcelDoc(docId);
    const entries = draft.draft?.entries ?? [];
    const targets = sheet ? [findSheet(wb, sheet)] : wb.sheets.slice(0, MAX_SHEETS);
    return {
      docId,
      name: meta.name,
      draft: entries.length
        ? { changes: entries.length, pending: draft.pending.length, labels: entries.slice(-5).map((e) => e.label) }
        : null,
      sheetNames: wb.sheets.map((s) => s.name),
      omittedSheets: sheet ? 0 : Math.max(0, wb.sheets.length - MAX_SHEETS),
      sheets: targets.map((grid) => {
        const t = tableFromGrid(grid);
        return {
          name: grid.name,
          hidden: grid.hidden,
          usedRange: grid.rowCount ? `A1:${colLetter(Math.max(0, grid.colCount - 1))}${grid.rowCount}` : "(空)",
          headerRow: t.headerRow + 1,
          dataRows: t.rows.length,
          formulaCount: grid.formulaCount,
          merges: grid.merges.slice(0, 10),
          mergeCount: grid.merges.length,
          columns: profileTable(t),
          sample: { columns: t.columns, rows: clipRows(t.rows, 5, 80) },
        };
      }),
    };
  },
  toModelOutput(out) {
    const parts = [
      `文档 ${out.name}（${out.docId}）共 ${out.sheetNames.length} 个工作表：${out.sheetNames.join("、")}` +
        (out.omittedSheets ? `（另有 ${out.omittedSheets} 个未展开）` : ""),
    ];
    if (out.draft)
      parts.push(
        `该文档有 ${out.draft.pending ? `${out.draft.pending} 项修改待用户确认` : `${out.draft.changes} 项修改还没写入文件`}（最近：${out.draft.labels.join("、")}）。以下内容已包含这些修改。`,
      );
    for (const s of out.sheets) {
      parts.push(
        `\n## 工作表「${s.name}」${s.hidden ? "（隐藏）" : ""}\n已用范围 ${s.usedRange}；表头在第 ${s.headerRow} 行；数据 ${s.dataRows} 行；公式 ${s.formulaCount} 个；合并单元格 ${s.mergeCount} 处${s.merges.length ? `（${s.merges.join(", ")}）` : ""}`,
        "列信息：",
        ...s.columns.map((c) => {
          const range = c.min !== undefined ? `，范围 ${c.min} ~ ${c.max}` : "";
          const sum = c.sum !== undefined ? `，合计 ${c.sum}` : "";
          const top = c.topValues ? `，常见值 ${c.topValues.map((v) => `${v.value}(${v.count})`).join(" ")}` : "";
          return `- ${c.letter} 「${c.name}」${c.type}，空值 ${c.nullCount}，不同值 ${c.distinct}${range}${sum}${top}`;
        }),
        "样例：",
        toMarkdownTable(s.sample.columns, s.sample.rows),
      );
    }
    return { type: "text", value: parts.join("\n") };
  },
});
