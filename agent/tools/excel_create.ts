import { defineTool } from "eve/tools";
import { z } from "zod";
import { store } from "../lib/context";
import { sessionOwner } from "../lib/session-doc";

const cell = z.union([z.string(), z.number(), z.boolean(), z.null()]);

export default defineTool({
  // Low-frequency: kept out of the tool list sent on every call; found via eve__search, called via eve__tool.
  deferred: true,
  label: { start: ({ name }) => `新建表格${name ? `「${name}」` : ""}` },
  description:
    "从零新建一个 Excel 工作簿（.xlsx），保存到工作区并在预览中打开。用于建预算表、跟踪表、清单等新表格；" +
    "rows 是第一个工作表的初始内容（第一行为表头，只放值）。公式、格式、更多数据随后对返回的 docId 用 excel_edit / excel_format 写入。" +
    "合并、拆分已有表格请用 excel_write。",
  inputSchema: z.object({
    name: z.string().min(1).max(80).describe("文件名，如「2026 年 12 月预算」"),
    sheet: z.string().min(1).max(31).optional().describe("工作表名，默认「Sheet1」"),
    rows: z.array(z.array(cell).max(200)).max(1000).optional().describe("初始内容：二维数组，第一行为表头；省略则是空表"),
    sourceDocIds: z.array(z.string()).optional().describe("参考的文档 docId（记录来源）"),
  }),
  async execute({ name, sheet, rows, sourceDocIds }, ctx) {
    const s = store();
    for (const id of sourceDocIds ?? []) await s.get(id);
    const sheetName = (sheet ?? "Sheet1").replace(/[\\/?*[\]:]/g, "_");
    const meta = await s.create({
      name: /\.xlsx$/i.test(name) ? name : `${name.replace(/\.[^.]+$/, "")}.xlsx`,
      ext: "xlsx",
      parentIds: sourceDocIds ?? [],
      tool: "excel_create",
      // Under the file whose conversation made it; in a conversation of no file, a file of its own.
      owner: await sessionOwner(ctx),
      summary: name,
      write: async (outPath) => {
        const mod = (await import("exceljs")) as unknown as { default?: typeof import("exceljs") } & typeof import("exceljs");
        const ExcelJS = mod.default ?? mod;
        const wb = new ExcelJS.Workbook();
        wb.creator = "Doc Studio";
        const ws = wb.addWorksheet(sheetName);
        for (const r of rows ?? []) ws.addRow(r);
        if (rows?.length) ws.getRow(1).font = { bold: true };
        await wb.xlsx.writeFile(outPath);
      },
    });
    return { newDocId: meta.id, name: meta.name, sheet: sheetName, rows: rows?.length ?? 0, cols: Math.max(0, ...(rows ?? []).map((r) => r.length)) };
  },
  toModelOutput(out) {
    return {
      type: "text",
      value:
        `已新建「${out.name}」（docId ${out.newDocId}），工作表「${out.sheet}」${out.rows ? `写入 ${out.rows} 行 × ${out.cols} 列` : "为空"}，已在预览中打开。` +
        `接着对这个 docId 用 excel_edit 写公式和其余内容、excel_format 设格式。`,
    };
  },
});
