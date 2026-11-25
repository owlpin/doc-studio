import { defineTool } from "eve/tools";
import { writeFile } from "node:fs/promises";
import { z } from "zod";
import type { ChartData } from "../lib/chart-spec";
import { derivedName } from "../lib/document-store";
import { loadSheet, store, toMarkdownTable } from "../lib/excel-context";
import { buildChart, chartSpecSchema, chartToTable } from "../lib/formats/excel/chart";
import type { Cell } from "../lib/formats/excel/read";
import { docIdSchema, sheetSchema } from "../lib/formats/excel/schemas";
import { writeAppendingSheets } from "../lib/formats/excel/write";
import { stripMarkdownMarker } from "../lib/markdown-text";

const sectionSchema = z.object({
  heading: z.string(),
  markdown: z.string().describe("本节正文（Markdown）。数字必须来自 excel_query 的结果"),
  chart: chartSpecSchema
    .extend({ docId: docIdSchema, sheet: sheetSchema, headerRow: z.number().int().min(1).optional() })
    .optional()
    .describe("可选：本节配图"),
});

export default defineTool({
  label: { start: ({ title }) => `生成报告：${title}` },
  description:
    "把分析结论整理成一份 Markdown 报告文档（可含图表与数据表），保存到工作区供用户预览和另存为。" +
    "可选 appendToDocId：同时生成一个在原工作簿末尾追加「报告」工作表的新版本。",
  inputSchema: z.object({
    title: z.string(),
    summary: z.string().optional().describe("开头的要点摘要"),
    sections: z.array(sectionSchema).min(1),
    appendToDocId: docIdSchema.optional(),
  }),
  async execute({ title, summary, sections, appendToDocId }) {
    const s = store();
    const charts: (ChartData | null)[] = [];
    const parents = new Set<string>();
    for (const sec of sections) {
      if (!sec.chart) {
        charts.push(null);
        continue;
      }
      const { docId, sheet, headerRow, ...spec } = sec.chart;
      parents.add(docId);
      const { table } = await loadSheet(docId, sheet, headerRow);
      charts.push(buildChart(table, spec));
    }
    if (appendToDocId) parents.add(appendToDocId);

    const md: string[] = [`# ${title}`, ""];
    if (summary) md.push(...summary.split("\n").map((l) => `> ${l}`), "");
    sections.forEach((sec, i) => {
      md.push(`## ${sec.heading}`, "", sec.markdown.trim(), "");
      const chart = charts[i];
      if (chart) {
        // ```chart blocks render as charts in Doc Studio; the table keeps the data readable elsewhere.
        md.push("```chart", JSON.stringify(chart), "```", "");
        const t = chartToTable(chart);
        md.push(toMarkdownTable(t.columns, t.rows), "");
      }
    });
    md.push(`---`, `*由 Doc Studio 生成于 ${new Date().toLocaleString("zh-CN")}*`);
    const markdown = md.join("\n");

    // Validate the append target and build its sheet BEFORE saving anything, so a bad
    // appendToDocId fails the call without leaving an orphan report behind.
    let appendBase: Awaited<ReturnType<typeof s.get>> | undefined;
    let sheetRows: Cell[][] = [];
    if (appendToDocId) {
      appendBase = await s.get(appendToDocId);
      if (appendBase.format !== "excel" || !["xlsx", "xlsm"].includes(appendBase.ext))
        throw new Error(`appendToDocId 需要是 .xlsx 工作簿（「${appendBase.name}」是 .${appendBase.ext}）`);
      sheetRows = [[title], []];
      if (summary) sheetRows.push([summary], []);
      sections.forEach((sec, i) => {
        sheetRows.push([sec.heading]);
        for (const line of sec.markdown.split("\n")) {
          const text = stripMarkdownMarker(line);
          if (text) sheetRows.push([text]);
        }
        const chart = charts[i];
        if (chart) {
          const t = chartToTable(chart);
          sheetRows.push([], t.columns, ...t.rows);
        }
        sheetRows.push([]);
      });
    }

    const report = await s.create({
      name: `${title.replace(/[\\/:*?"<>|]/g, "_")}.md`,
      ext: "md",
      parentIds: [...parents],
      tool: "report_generate",
      summary: `报告：${title}`,
      write: (out) => writeFile(out, markdown, "utf8"),
    });

    let workbookDocId: string | undefined;
    if (appendBase) {
      const base = appendBase;
      const wb = await s.create({
        name: derivedName(base.name, "含报告"),
        ext: "xlsx",
        parentIds: [base.id],
        tool: "report_generate",
        summary: `追加报告工作表：${title}`,
        write: (out) =>
          writeAppendingSheets(s.filePath(base), out, [
            {
              name: "报告",
              grid: {
                name: "报告",
                hidden: false,
                rows: sheetRows,
                rowCount: sheetRows.length,
                colCount: Math.max(1, ...sheetRows.map((r) => r.length)),
                merges: [],
                formulaCount: 0,
                referencedSheets: [],
              },
            },
          ]),
      });
      workbookDocId = wb.id;
    }

    return { docId: report.id, name: report.name, markdown, charts: charts.filter((c): c is ChartData => c !== null), workbookDocId };
  },
  toModelOutput(out) {
    return {
      type: "text",
      value:
        `报告「${out.name}」已保存（docId ${out.docId}），已在界面中展示，含 ${out.charts.length} 张图表。` +
        (out.workbookDocId ? `另生成含「报告」工作表的工作簿（docId ${out.workbookDocId}）。` : ""),
    };
  },
});
