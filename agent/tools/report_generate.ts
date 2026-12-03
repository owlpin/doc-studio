import { defineTool } from "eve/tools";
import { mkdtemp, rm, writeFile } from "node:fs/promises";
import os from "node:os";
import path from "node:path";
import { z } from "zod";
import type { ChartData } from "../lib/chart-spec";
import { overwriteIfNoDraft } from "../lib/drafts/save-in-place";
import { drafts, loadExcelDoc, loadSheet, store, toMarkdownTable } from "../lib/excel-context";
import { buildChart, chartSpecSchema, chartToTable } from "../lib/formats/excel/chart";
import type { Cell } from "../lib/formats/excel/read";
import { docIdSchema, sheetSchema } from "../lib/formats/excel/schemas";
import { uniqueSheetName, writeAppendingSheets } from "../lib/formats/excel/write";
import { CHART_IMAGE, renderChartPng } from "../lib/chart-image";
import { createDocx } from "../lib/formats/word/create";
import { imageMarker, type DocImage } from "../lib/formats/word/images";
import { toRestrictedMarkdown } from "../lib/formats/word/markdown";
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
  // Low-frequency: kept out of the tool list sent on every call; found via eve__search, called via eve__tool.
  deferred: true,
  label: { start: ({ title }) => `生成报告：${title}` },
  description:
    "把分析结论整理成一份报告文档（可含图表与数据表），保存为文件夹里的文件供用户预览和另存为。" +
    "默认生成 Word 文档（.docx），用户可以直接发送；format 为 md 时生成 Markdown。" +
    "报告文件写在数据来源文件旁边。可选 appendToDocId：同时直接在该工作簿末尾追加一张「报告」工作表。",
  inputSchema: z.object({
    title: z.string(),
    summary: z.string().optional().describe("开头的要点摘要"),
    sections: z.array(sectionSchema).min(1),
    appendToDocId: docIdSchema.optional(),
    format: z.enum(["docx", "md"]).optional().describe("报告格式：docx（默认，Word 文档）或 md（Markdown）"),
  }),
  async execute({ title, summary, sections, appendToDocId, format = "docx" }) {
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
      // Appended to the saved file: unsaved draft changes would be made against the old one.
      const unsaved = (await drafts().drafts.read(appendBase.id))?.entries ?? [];
      if (unsaved.length)
        throw new Error(
          unsaved.some((e) => e.status === "pending")
            ? `「${appendBase.name}」有待用户确认的修改，请先让用户在预览中接受或拒绝，再把报告追加进工作簿。`
            : `「${appendBase.name}」有未保存的修改，请稍后再把报告追加进工作簿。`,
        );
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

    let chartImages = 0;
    const baseName = title.replace(/[\\/:*?"<>|]/g, "_");
    const report = await s.create({
      name: `${baseName}.${format}`,
      ext: format,
      parentIds: [...parents],
      tool: "report_generate",
      summary: `报告：${title}`,
      write: async (out) => {
        if (format === "md") await writeFile(out, markdown, "utf8");
        else {
          const images: DocImage[] = [];
          for (const [i, chart] of charts.entries()) {
            const png = chart && (await renderChartPng(chart));
            if (png) images.push({ key: String(i), png, width: CHART_IMAGE.width, height: CHART_IMAGE.height, name: chart.title });
          }
          chartImages = images.length;
          const imaged = new Set(images.map((im) => Number(im.key)));
          await createDocx({ title, markdown: wordReportMarkdown({ summary, sections, charts, imaged }), outPath: out, images });
        }
      },
    });

    // The 「报告」 sheet goes into the workbook itself, as one change in its history (undoable).
    let appendedSheet: string | undefined;
    if (appendBase) {
      const base = appendBase;
      const sheetName = uniqueSheetName("报告", (await loadExcelDoc(base.id)).wb.sheets.map((g) => g.name));
      const tmpDir = await mkdtemp(path.join(os.tmpdir(), "doc-studio-report-"));
      try {
        const out = path.join(tmpDir, `report.${base.ext}`);
        await writeAppendingSheets(s.filePath(base), out, [
          {
            name: sheetName,
            grid: {
              name: sheetName,
              hidden: false,
              rows: sheetRows,
              rowCount: sheetRows.length,
              colCount: Math.max(1, ...sheetRows.map((r) => r.length)),
              merges: [],
              formulaCount: 0,
              referencedSheets: [],
            },
          },
        ]);
        const saved = await overwriteIfNoDraft(s, drafts().drafts, base.id, out, { kind: "edit", summary: `追加报告工作表：${title}`, author: "agent" });
        if (!saved) throw new Error(`「${base.name}」刚有了新的修改，请稍后再把报告追加进工作簿。`);
        appendedSheet = sheetName;
      } catch (error) {
        // Don't leave the report behind: a retry would create a second one.
        await s.remove(report.id).catch(() => {});
        if (report.link) await rm(report.link.path, { force: true }).catch(() => {});
        throw error;
      } finally {
        await rm(tmpDir, { recursive: true, force: true });
      }
    }

    return {
      docId: report.id,
      name: report.name,
      format,
      chartImages,
      markdown,
      charts: charts.filter((c): c is ChartData => c !== null),
      ...(appendBase && appendedSheet ? { workbookDocId: appendBase.id, workbookName: appendBase.name, appendedSheet } : {}),
    };
  },
  toModelOutput(out) {
    return {
      type: "text",
      value:
        `报告「${out.name}」已保存（docId ${out.docId}），已在界面中展示，含 ${out.charts.length} 张图表。` +
        (out.workbookDocId ? `并在「${out.workbookName}」（docId ${out.workbookDocId}）末尾追加了工作表「${out.appendedSheet}」，记入了它的历史，用户可以撤销。` : ""),
    };
  },
});

/**
 * The report body for Word: a 摘要 section, then one Heading 1 per section (headings inside a
 * section move down a level), each chart as a picture with its caption below (or, when it
 * couldn't be rendered as a picture, its caption and data table), and a generated-by note.
 */
function wordReportMarkdown({
  summary,
  sections,
  charts,
  imaged,
}: {
  summary?: string;
  sections: { heading: string; markdown: string }[];
  charts: (ChartData | null)[];
  /** Indexes of charts rendered as pictures. */
  imaged: Set<number>;
}): string {
  const md: string[] = [];
  const points = summary?.split("\n").map((l) => stripMarkdownMarker(l)).filter(Boolean) ?? [];
  if (points.length) md.push("# 摘要", ...points.map((p) => `- ${p}`));
  let figure = 0;
  sections.forEach((sec, i) => {
    md.push(`# ${sec.heading.trim()}`, toRestrictedMarkdown(sec.markdown.trim(), { headingShift: 1 }));
    const chart = charts[i];
    if (chart) {
      const caption = `**图 ${++figure}　${chart.title || sec.heading.trim()}**`;
      if (imaged.has(i)) md.push(imageMarker(String(i)), caption);
      else {
        const t = chartToTable(chart);
        md.push(caption, toMarkdownTable(t.columns, t.rows));
      }
    }
  });
  md.push(`*由 Doc Studio 生成于 ${new Date().toLocaleString("zh-CN")}*`);
  return md.join("\n");
}
