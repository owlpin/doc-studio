import { defineTool } from "eve/tools";
import { mkdtemp, readFile, rm, writeFile } from "node:fs/promises";
import os from "node:os";
import path from "node:path";
import { z } from "zod";
import { overwriteIfNoDraft } from "../lib/drafts/save-in-place";
import { drafts, loadExcelDoc, loadSheet, store, toMarkdownTable } from "../lib/excel-context";
import { buildChart, chartToTable, chartToolInputSchema } from "../lib/formats/excel/chart";
import { addNativeCharts, chartOnSheet } from "../lib/formats/excel/native-chart";
import type { SheetGrid } from "../lib/formats/excel/read";
import { uniqueSheetName, writeAppendingSheets, writeNewWorkbook } from "../lib/formats/excel/write";

export default defineTool({
  // Low-frequency: kept out of the tool list sent on every call; found via eve__search, called via eve__tool.
  deferred: true,
  label: { start: ({ title }) => `生成图表：${title}` },
  description:
    "基于工作表数据生成图表（柱状/折线/面积/饼图/散点），按横轴列分组聚合，图表直接显示给用户。" +
    "趋势用 line/area，对比用 bar，占比用 pie（分类不超过 8 个），相关性用 scatter。" +
    "saveToWorkbook 为 true 时，直接在这个工作簿末尾追加一张工作表，放图表数据和一个 Excel 原生图表（可在 Excel / WPS 中编辑）；.xls / .csv 会在原文件旁边另存为 .xlsx。",
  inputSchema: chartToolInputSchema.extend({
    saveToWorkbook: z.boolean().optional().describe("用户要把图表放进 Excel 文件时设为 true"),
  }),
  async execute({ docId, sheet, headerRow, saveToWorkbook, ...spec }) {
    const { table, grid } = await loadSheet(docId, sheet, headerRow);
    const chart = buildChart(table, spec);
    if (!saveToWorkbook) return { docId, sheet: grid.name, chart };

    const doc = await loadExcelDoc(docId);
    if (doc.draft.draft?.entries.length)
      throw new Error(
        doc.draft.pending.length
          ? `「${doc.meta.name}」有待用户确认的修改，请先让用户在预览中接受或拒绝，再把图表放进工作簿。`
          : `「${doc.meta.name}」有未保存的修改，请稍后再把图表放进工作簿。`,
      );
    const chartSheet = uniqueSheetName(`图表-${chart.title}`, doc.wb.sheets.map((s) => s.name));
    const laid = chartOnSheet(chart, chartSheet);
    const sheetGrid: SheetGrid = {
      name: chartSheet,
      hidden: false,
      rows: laid.rows,
      rowCount: laid.rows.length,
      colCount: Math.max(...laid.rows.map((r) => r.length)),
      merges: [],
      formulaCount: 0,
      referencedSheets: [],
    };
    // Written into the workbook itself, as one change in its history (undoable). A .xls / .csv becomes
    // an .xlsx next to it (see DocumentStore.overwrite).
    const patching = doc.meta.ext === "xlsx" || doc.meta.ext === "xlsm";
    const tmpDir = await mkdtemp(path.join(os.tmpdir(), "doc-studio-chart-"));
    const out = path.join(tmpDir, "chart.xlsx");
    try {
      if (patching) await writeAppendingSheets(doc.path, out, [{ name: chartSheet, grid: sheetGrid }]);
      else await writeNewWorkbook(out, [...doc.wb.sheets.map((g) => ({ name: g.name, grid: g })), { name: chartSheet, grid: sheetGrid }]);
      await writeFile(out, await addNativeCharts(await readFile(out), [laid.chart]));
      const meta = await overwriteIfNoDraft(store(), drafts().drafts, docId, out, { kind: "edit", summary: `插入图表：${chart.title}`, author: "agent" }, patching ? doc.meta.ext : "xlsx");
      if (!meta) throw new Error(`「${doc.meta.name}」刚有了新的修改，请稍后再把图表放进工作簿。`);
      return { docId, sheet: grid.name, chart, name: meta.name, chartSheet };
    } finally {
      await rm(tmpDir, { recursive: true, force: true });
    }
  },
  toModelOutput(out) {
    const t = chartToTable(out.chart);
    const saved =
      "chartSheet" in out && out.chartSheet
        ? `\n已把图表放进「${out.name}」（docId ${out.docId}）：图表和数据在新工作表「${out.chartSheet}」。这次修改记入了文档历史，用户可以撤销。`
        : "";
    return {
      type: "text",
      value: `已向用户展示图表「${out.chart.title}」（${out.chart.type}）${out.chart.note ? `，${out.chart.note}` : ""}。数据：\n${toMarkdownTable(t.columns, t.rows.slice(0, 40))}${saved}`,
    };
  },
});
