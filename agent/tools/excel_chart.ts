import { defineTool } from "eve/tools";
import { readFile, writeFile } from "node:fs/promises";
import { z } from "zod";
import { drafts, loadExcelDoc, loadSheet, toMarkdownTable } from "../lib/excel-context";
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
    "saveToWorkbook 为 true 时，直接在这个工作簿末尾追加一张工作表，放图表数据和一个 Excel 原生图表（可在 Excel / WPS 中编辑）；这是对原文件的一次修改，记入变更记录，可以撤销。",
  inputSchema: chartToolInputSchema.extend({
    saveToWorkbook: z.boolean().optional().describe("用户要把图表放进 Excel 文件时设为 true"),
  }),
  async execute({ docId, sheet, headerRow, saveToWorkbook, ...spec }) {
    const { table, grid } = await loadSheet(docId, sheet, headerRow);
    const chart = buildChart(table, spec);
    if (!saveToWorkbook) return { docId, sheet: grid.name, chart };

    const doc = await loadExcelDoc(docId);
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
    // .xls and CSV can't hold a chart: the workbook becomes an .xlsx.
    const patching = doc.meta.ext === "xlsx" || doc.meta.ext === "xlsm";
    // ExcelJS doesn't keep VBA: an .xlsm becomes an .xlsx (as saving a draft does) rather than a "macro" file without macros.
    const macros = doc.meta.ext === "xlsm";
    const warnings: string[] = [];
    const meta = await drafts().replaceWith(
      docId,
      async (out) => {
        warnings.length = 0;
        if (macros) warnings.push("宏（VBA）不会保留，工作簿已转为 .xlsx");
        if (patching) warnings.push(...(await writeAppendingSheets(doc.path, out, [{ name: chartSheet, grid: sheetGrid }])));
        else await writeNewWorkbook(out, [...doc.wb.sheets.map((g) => ({ name: g.name, grid: g, typed: true })), { name: chartSheet, grid: sheetGrid }]);
        await writeFile(out, await addNativeCharts(await readFile(out), [laid.chart]));
      },
      { kind: "edit", author: "agent", summary: `插入图表：${chart.title}` },
      { ext: patching && !macros ? doc.meta.ext : "xlsx", what: "把图表放进工作簿" },
    );
    return { docId, sheet: grid.name, chart, name: meta.name, chartSheet, converted: !patching, warnings };
  },
  toModelOutput(out) {
    const t = chartToTable(out.chart);
    const saved =
      "chartSheet" in out && out.chartSheet
        ? `\n已把图表放进「${out.name}」（docId ${out.docId}）的新工作表「${out.chartSheet}」，已记入变更记录，用户可以撤销。${out.converted ? "原文件不能存图表，已转为 .xlsx。" : ""}${out.warnings.map((w) => `\n注意：${w}，请告诉用户。`).join("")}`
        : "";
    return {
      type: "text",
      value: `已向用户展示图表「${out.chart.title}」（${out.chart.type}）${out.chart.note ? `，${out.chart.note}` : ""}。数据：\n${toMarkdownTable(t.columns, t.rows.slice(0, 40))}${saved}`,
    };
  },
});
