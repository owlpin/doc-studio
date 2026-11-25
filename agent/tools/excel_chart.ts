import { defineTool } from "eve/tools";
import { loadSheet, toMarkdownTable } from "../lib/excel-context";
import { buildChart, chartToTable, chartToolInputSchema } from "../lib/formats/excel/chart";

export default defineTool({
  label: { start: ({ title }) => `生成图表：${title}` },
  description:
    "基于工作表数据生成图表（柱状/折线/面积/饼图/散点），按横轴列分组聚合，图表直接显示给用户。" +
    "趋势用 line/area，对比用 bar，占比用 pie（分类不超过 8 个），相关性用 scatter。",
  inputSchema: chartToolInputSchema,
  async execute({ docId, sheet, headerRow, ...spec }) {
    const { table, grid } = await loadSheet(docId, sheet, headerRow);
    return { docId, sheet: grid.name, chart: buildChart(table, spec) };
  },
  toModelOutput(out) {
    const t = chartToTable(out.chart);
    return {
      type: "text",
      value: `已向用户展示图表「${out.chart.title}」（${out.chart.type}）${out.chart.note ? `，${out.chart.note}` : ""}。数据：\n${toMarkdownTable(t.columns, t.rows.slice(0, 40))}`,
    };
  },
});
