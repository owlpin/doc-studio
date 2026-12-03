import { defineTool } from "eve/tools";
import { z } from "zod";
import { clipRows, loadExcelDoc, toMarkdownTable } from "../lib/excel-context";
import { colLetter } from "../lib/formats/excel/a1";
import { findSheet } from "../lib/formats/excel/read";
import { docIdSchema, sheetSchema } from "../lib/formats/excel/schemas";
import { profileTable, tableFromGrid, type ColumnProfile } from "../lib/formats/excel/table";

const MAX_SHEETS = 10;

const inspectTool = defineTool({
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
        const t = tableFromGrid(grid, undefined, { read: true });
        return {
          name: grid.name,
          hidden: grid.hidden,
          usedRange: grid.rowCount ? `A1:${colLetter(Math.max(0, grid.colCount - 1))}${grid.rowCount}` : "(空)",
          headerRow: t.headerRow + 1,
          headerRows: t.headerRows.map((r) => r + 1),
          summaryRows: t.summaryRows.slice(0, 20).map((r) => ({ ...r, row: r.row + 1 })),
          summaryRowCount: t.summaryRows.length,
          filledMerges: t.filledMerges.slice(0, 10),
          filledMergeCount: t.filledMerges.length,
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
        ...sheetNotes(s),
        "列信息：",
        ...s.columns.map((c) => {
          const range = c.min !== undefined ? `，范围 ${c.min} ~ ${c.max}` : "";
          const sum = c.sum !== undefined ? `，合计 ${c.sum}` : "";
          const top = c.topValues ? `，常见值 ${c.topValues.map((v) => `${v.value}(${v.count})`).join(" ")}` : "";
          return `- ${c.letter} 「${c.name}」${c.type}，空值 ${c.nullCount}，不同值 ${c.distinct}${range}${sum}${top}${columnNotes(c)}`;
        }),
        "样例：",
        toMarkdownTable(s.sample.columns, s.sample.rows),
      );
    }
    return { type: "text", value: parts.join("\n") };
  },
});

export default inspectTool;

type InspectedSheet = Awaited<ReturnType<NonNullable<typeof inspectTool.execute>>>["sheets"][number];

/** What the model must know before computing on this sheet: header layout, rows left out, merged cells. */
function sheetNotes(s: InspectedSheet): string[] {
  const out: string[] = [];
  if (s.headerRows.length > 1)
    out.push(`表头占第 ${s.headerRows[0]}–${s.headerRows.at(-1)} 行（上一行是合并的分组名），列名由两行合成，如「一季度-销量」。`);
  if (s.summaryRowCount) {
    const list = s.summaryRows.map((r) => `第 ${r.row} 行「${r.label.slice(0, 20)}」`).join("、");
    out.push(
      `合计/小计/备注行 ${s.summaryRowCount} 行（${list}${s.summaryRowCount > s.summaryRows.length ? " 等" : ""}）不是数据：` +
        `统计、透视、图表已自动排除，避免重复计算；排序和清洗时它们留在表格末尾。`,
    );
  }
  if (s.filledMergeCount)
    out.push(
      `数据区有 ${s.filledMergeCount} 处纵向合并单元格（${s.filledMerges.join(", ")}${s.filledMergeCount > s.filledMerges.length ? " 等" : ""}）：` +
        `统计时每一行都按合并的值计算（如合并的「部门」算到它包含的每个人）。文件里只有合并区域的第一格有值，用户要筛选或去重这一列时，先用 fillNull（method: previous）把值填满。`,
    );
  return out;
}

/** Data problems a beginner trips over, per column. */
function columnNotes(c: ColumnProfile): string {
  const notes: string[] = [];
  if (c.longNumbers)
    notes.push(`${c.longNumbers} 个超过 15 位的数字（像身份证号/银行卡号），Excel 只保留 15 位有效数字，后几位已经变成 0、无法恢复，需要用户从原始来源以文本重新录入`);
  if (c.textNumbers) notes.push(`${c.textNumbers} 个是存成文本的数字（Excel 里的 SUM 会跳过它们，可用 cast 转成数字）`);
  if (c.textDates) notes.push(`${c.textDates} 个是写法不统一的文本日期（如 2026/1/6、2026年1月7日，可用 cast 转成统一日期）`);
  return notes.length ? `；⚠️ ${notes.join("；")}` : "";
}
