import path from "node:path";
import { readFile } from "node:fs/promises";
import { beforeAll, describe, expect, it } from "vitest";
import { makeSalesXlsx, tmpDir } from "./helpers";

// Tools resolve the workspace from DOC_STUDIO_WORKSPACE; set it before importing them.
const dir = await tmpDir();
process.env.DOC_STUDIO_WORKSPACE = path.join(dir, "ws");

const { DocumentStore } = await import("../agent/lib/document-store");
const { drafts } = await import("../agent/lib/excel-context");
const docList = (await import("../agent/tools/doc_list")).default;
const inspect = (await import("../agent/tools/excel_inspect")).default;
const readRange = (await import("../agent/tools/excel_read_range")).default;
const query = (await import("../agent/tools/excel_query")).default;
const transform = (await import("../agent/tools/excel_transform")).default;
const write = (await import("../agent/tools/excel_write")).default;
const chart = (await import("../agent/tools/excel_chart")).default;
const report = (await import("../agent/tools/report_generate")).default;
const wordInspect = (await import("../agent/tools/word_inspect")).default;

type AnyTool = { execute: (input: any, ctx: any) => any; toModelOutput?: (out: any, ctx?: any) => any; inputSchema: any };
const ctx = { abortSignal: new AbortController().signal } as any;
async function run(tool: unknown, input: unknown, callCtx: unknown = ctx) {
  const t = tool as AnyTool;
  const parsed = t.inputSchema.parse(input); // apply zod defaults like eve does
  const out = await t.execute(parsed, callCtx);
  const model = t.toModelOutput ? await t.toModelOutput(out, { callId: "c1", toolName: "t", getSandbox: async () => undefined, defaultModelOutput: () => out }) : out;
  JSON.stringify(out); // must be JSON-serializable
  return { out, model };
}

let docId: string;
beforeAll(async () => {
  const src = path.join(dir, "销售明细.xlsx");
  await makeSalesXlsx(src);
  docId = (await new DocumentStore().importFile(src)).id;
});

describe("tools", () => {
  it("doc_list", async () => {
    const { out } = await run(docList, { docId });
    expect(out.docs).toHaveLength(1);
    expect(out.docs[0].name).toBe("销售明细.xlsx");
  });

  it("excel_inspect", async () => {
    const { out, model } = await run(inspect, { docId });
    expect(out.sheetNames).toEqual(["销售", "说明"]);
    expect(out.sheets[0].headerRow).toBe(2);
    expect(model.value).toContain("「销量」");
    expect(model.value).toContain("| 日期 | 区域 |");
  });

  it("excel_inspect keeps a wide, many-sheet workbook within budget", async () => {
    const ExcelJS = (await import("exceljs")).default;
    const wb = new ExcelJS.Workbook();
    for (let s = 1; s <= 15; s++) {
      const ws = wb.addWorksheet(`表${s}`);
      ws.addRow(Array.from({ length: 60 }, (_, c) => `字段${c + 1}`));
      for (let r = 1; r <= 30; r++) ws.addRow(Array.from({ length: 60 }, (_, c) => (c % 2 ? r * c : `文本${r % 7}-${c}`)));
    }
    const src = path.join(dir, "宽表.xlsx");
    await wb.xlsx.writeFile(src);
    const wide = (await new DocumentStore().importFile(src)).id;
    const { model } = await run(inspect, { docId: wide });
    expect(model.value.length).toBeLessThanOrEqual(16_000);
    expect(model.value).toContain("另有 20 列未展开");
    expect(model.value).toContain("用 sheet 参数单独查看");
  });

  it("excel_read_range", async () => {
    const { out, model } = await run(readRange, { docId, range: "A2:C4" });
    expect(out.rows[0]).toEqual(["日期", "区域", " 产品 "]);
    expect(model.value).toContain("A2:C4");
  });

  it("excel_query", async () => {
    const { out } = await run(query, {
      docId,
      groupBy: ["产品"],
      aggregates: [{ fn: "sum", column: "销量", as: "总销量" }],
      sort: [{ column: "总销量", dir: "desc" }],
    });
    expect(out.rows[0]).toEqual(["A 型", 1210]);
  });

  it("excel_transform writes to the draft directly and leaves the original", async () => {
    const ops = [{ op: "trim" }, { op: "dedupe" }, { op: "cast", column: "销量", to: "number" }];
    const before = await readFile(new DocumentStore().filePath(await new DocumentStore().get(docId)));
    const { out, model } = await run(transform, { docId, ops });
    expect(out.rowsBefore).toBe(5);
    expect(out.rowsAfter).toBe(4);
    expect(out.changes.removedRows).toBe(1);
    expect(model.value).toMatch(/已修改/);
    const after = await readFile(new DocumentStore().filePath(await new DocumentStore().get(docId)));
    expect(after.equals(before)).toBe(true);

    // Reads see the draft (title row kept, header still on row 2).
    const { out: again, model: inspected } = await run(inspect, { docId, sheet: "销售" });
    expect(again.sheets[0].headerRow).toBe(2);
    expect(again.sheets[0].dataRows).toBe(4);
    expect(again.sheets[0].columns.find((c: any) => c.name === "销量").type).toBe("number");
    expect(inspected.value).toMatch(/还没写入文件/);
    await drafts().discard(docId);
  });

  it("excel_write split + append", async () => {
    const { out } = await run(write, { name: "按区域", split: { docId, column: "产品" } });
    expect(out.sheets).toHaveLength(3);
    const { out: merged } = await run(write, {
      name: "合并.xlsx",
      sheets: [{ name: "全部", sources: [{ docId }, { docId, query: { filters: [{ column: "产品", op: "eq", value: "A 型" }] } }] }],
    });
    expect(merged.sheets[0]).toMatch(/7 行/);
    await expect(run(write, { name: "x" })).rejects.toThrow();
  });

  it("excel_chart", async () => {
    const { out, model } = await run(chart, {
      docId,
      type: "bar",
      title: "各区域销量",
      x: "区域",
      y: [{ column: "销量", fn: "sum" }],
    });
    expect(out.chart.categories[0]).toBe("华北"); // categories are normalized (trimmed) like filters
    expect(out.chart.series[0].data[0]).toBe(1200);
    expect(model.value).toContain("各区域销量");

    const { out: line } = await run(chart, { docId, type: "line", title: "趋势", x: "日期", y: [{ fn: "count" }] });
    expect(line.chart.categories).toEqual(["2026-01-05", "2026-01-06", "2026-02-01", "2026-02-03"]);
  });

  it("excel_chart saveToWorkbook adds a native chart to the workbook itself, as one history entry", async () => {
    const s = new DocumentStore();
    const before = await readFile(s.filePath(await s.get(docId)));
    const docsBefore = (await s.list()).filter((d) => !d.backupOf).length;
    const { out, model } = await run(chart, {
      docId,
      type: "bar",
      title: "各区域销量",
      x: "区域",
      y: [{ column: "销量", fn: "sum" }],
      saveToWorkbook: true,
    });
    expect(out.chartSheet).toBe("图表-各区域销量");
    expect(model.value).toContain(docId);
    expect(out.newDocId).toBeUndefined();
    // No copy: the workbook itself changed, and the change is in its history.
    expect((await s.list()).filter((d) => !d.backupOf)).toHaveLength(docsBefore);
    const backups = (await s.list()).filter((d) => d.backupOf === docId);
    expect(backups.at(-1)?.change).toMatchObject({ kind: "edit", author: "agent", summary: "插入图表：各区域销量" });
    expect((await readFile(s.filePath(backups.at(-1)!))).equals(before)).toBe(true);

    const { out: wb } = await run(inspect, { docId });
    expect(wb.sheetNames).toEqual(["销售", "说明", "图表-各区域销量"]);
    const { out: data } = await run(readRange, { docId, sheet: "图表-各区域销量", range: "A1:B4" });
    expect(data.rows).toEqual([["区域", "销量（合计）"], ["华北", 1200], ["华东", 10], ["华南", 10]]);

    const JSZip = (await import("jszip")).default;
    const meta = await new DocumentStore().get(docId);
    const zip = await JSZip.loadAsync(await readFile(new DocumentStore().filePath(meta)));
    const xml = await zip.file("xl/charts/chart1.xml")!.async("string");
    expect(xml).toContain("<c:barChart>");
    expect(xml).toContain("<c:f>'图表-各区域销量'!$A$2:$A$4</c:f>");
    expect(xml).toContain("<c:f>'图表-各区域销量'!$B$2:$B$4</c:f>");
    expect(xml).toContain("<c:v>1200</c:v>");
    const types = await zip.file("[Content_Types].xml")!.async("string");
    expect(types).toContain('PartName="/xl/charts/chart1.xml"');
    expect(types).toContain('PartName="/xl/drawings/drawing1.xml"');
    const sheet3 = await zip.file("xl/worksheets/sheet3.xml")!.async("string");
    expect(sheet3).toMatch(/<drawing r:id="rId\d+"\/>/);
  });

  it("excel_chart saveToWorkbook on an .xlsm makes it an .xlsx and says the macros are gone", async () => {
    const { copyFile } = await import("node:fs/promises");
    const src = path.join(dir, "宏表.xlsm");
    await copyFile(path.join(dir, "销售明细.xlsx"), src);
    const s = new DocumentStore();
    const id = (await s.importFile(src)).id;
    const { out, model } = await run(chart, { docId: id, type: "bar", title: "销量", x: "区域", y: [{ column: "销量", fn: "sum" }], saveToWorkbook: true });
    expect(out.name).toMatch(/\.xlsx$/);
    expect((await s.get(out.docId)).ext).toBe("xlsx");
    expect(model.value).toContain("宏（VBA）不会保留");
  });

  it("excel_chart saveToWorkbook asks to save a draft first", async () => {
    await run(transform, { docId, ops: [{ op: "trim" }] });
    await expect(
      run(chart, { docId, type: "pie", title: "占比", x: "区域", y: [{ column: "销量", fn: "sum" }], saveToWorkbook: true }),
    ).rejects.toThrow(/未保存的修改/);
    await drafts().discard(docId);
  });

  it("report_generate", async () => {
    // The conversation belongs to another file: the report hangs under that one, not its source.
    const other = (await new DocumentStore().importFile(path.join(dir, "销售明细.xlsx"))).id;
    expect(other).not.toBe(docId);
    const clientContext = JSON.stringify({ activeDoc: null, sessionDoc: { docId: other, name: "销售明细.xlsx" } });
    const sessionCtx = { ...ctx, messages: [{ role: "user", content: [{ type: "text", text: clientContext }] }] };
    const { out } = await run(report, {
      title: "一月销售报告",
      summary: "华北贡献最大",
      sections: [
        { heading: "区域", markdown: "华北最高。", chart: { docId, type: "pie", title: "区域占比", x: "区域", y: [{ column: "销量" }] } },
      ],
      appendToDocId: docId,
    }, sessionCtx);
    expect(out.format).toBe("docx");
    expect(out.charts).toHaveLength(1);
    // The sheet goes into the workbook itself (one history entry), not a copy.
    expect(out.workbookDocId).toBe(docId);
    const { out: wb } = await run(inspect, { docId });
    expect(wb.sheetNames).toEqual(["销售", "说明", "图表-各区域销量", "报告"]);
    const docs = await new DocumentStore().list();
    expect(docs.filter((d) => d.backupOf === docId).at(-1)?.change?.summary).toBe("追加报告工作表：一月销售报告");
    const meta = docs.find((d) => d.id === out.docId)!;
    expect(meta.rootId).toBe(other);
    expect(meta.format).toBe("word");
    expect(meta.name).toBe("一月销售报告.docx");

    // The Word report reads back: title, 摘要, the section, the chart as a picture with its caption below.
    expect(out.chartImages).toBe(1);
    const { out: stats, model: text } = await run(wordInspect, { docId: out.docId });
    expect(stats.stats.images).toBe(1);
    expect(text.value).toContain("一月销售报告");
    expect(text.value).toContain("摘要");
    expect(text.value).toContain("华北贡献最大");
    expect(text.value).toContain("华北最高。");
    expect(text.value).toMatch(/⟦图1⟧[\s\S]*图 1　区域占比/);
    expect(text.value).not.toContain("| 华北 | 1200 |");

    // The picture is a real PNG in word/media, registered in the package.
    const JSZip = (await import("jszip")).default;
    const zip = await JSZip.loadAsync(await readFile(new DocumentStore().filePath(meta)));
    const png = await zip.file("word/media/docstudio-image1.png")!.async("nodebuffer");
    expect(png.subarray(1, 4).toString()).toBe("PNG");
    expect(await zip.file("word/_rels/document.xml.rels")!.async("string")).toContain('Target="media/docstudio-image1.png"');
    expect(await zip.file("[Content_Types].xml")!.async("string")).toContain('Extension="png"');
  });

  it("report_generate falls back to the chart's data table when pictures are off", async () => {
    process.env.DOC_STUDIO_CHART_IMAGES = "0";
    try {
      const { out } = await run(report, {
        title: "无图报告",
        sections: [{ heading: "区域", markdown: "华北最高。", chart: { docId, type: "pie", title: "区域占比", x: "区域", y: [{ column: "销量" }] } }],
      });
      expect(out.chartImages).toBe(0);
      const { out: stats, model: text } = await run(wordInspect, { docId: out.docId });
      expect(stats.stats.images).toBe(0);
      expect(text.value).toContain("图 1　区域占比");
      expect(text.value).toContain("| **区域** | **销量（合计）** |");
      expect(text.value).toContain("| 华北 | 1200 |");
      expect(text.value).not.toContain("DOCSTUDIO-IMAGE");
    } finally {
      delete process.env.DOC_STUDIO_CHART_IMAGES;
    }
  });

  it("report_generate format md keeps the Markdown report with chart blocks", async () => {
    const { out } = await run(report, {
      title: "Markdown 报告",
      format: "md",
      sections: [{ heading: "区域", markdown: "见图。", chart: { docId, type: "bar", title: "区域", x: "区域", y: [{ column: "销量" }] } }],
    });
    expect(out.markdown).toContain("```chart");
    const docs = await new DocumentStore().list();
    expect(docs.find((d) => d.id === out.docId)?.format).toBe("report");
  });

  it("report_generate turns ordinary Markdown into Word content", async () => {
    const { out } = await run(report, {
      title: "格式",
      sections: [{ heading: "细节", markdown: "### 小标题\n---\n参见 [官网](https://example.com) 和 `代码`。\n```\nraw\n```\n⟦不是占位符⟧" }],
    });
    const { model: text } = await run(wordInspect, { docId: out.docId });
    expect(text.value).toContain("参见 官网（https://example.com） 和 代码。");
    expect(text.value).toContain("【不是占位符】");
    expect(text.value).not.toContain("```");
  });
});

describe("excel_write merge and split", () => {
  it("merging several files can name each row's source and flags columns only some have", async () => {
    const ExcelJS = (await import("exceljs")).default;
    const extra = path.join(dir, "二月.xlsx");
    const wb = new ExcelJS.Workbook();
    wb.addWorksheet("销售").addRows([["区域", "销量", "客户"], ["华东", 3, "甲"]]);
    await wb.xlsx.writeFile(extra);
    const febId = (await new DocumentStore().importFile(extra)).id;

    const { out, model } = await run(write, {
      name: "合并",
      sheets: [{ name: "全部", sourceColumn: "来源", sources: [{ docId }, { docId: febId }] }],
    });
    const { out: data } = await run(readRange, { docId: out.newDocId, sheet: "全部", range: "A1:H7" });
    expect(data.rows[0].slice(0, 3)).toEqual(["来源", "日期", "区域"]);
    expect(data.rows[1][0]).toBe("销售明细");
    expect(data.rows[6].slice(0, 3)).toEqual(["二月", null, "华东"]);
    expect(model.value).toMatch(/「日期」「产品」「单价」「金额」「客户」只在部分来源中有/);
  });

  it("split into files writes one workbook per value", async () => {
    const { out, model } = await run(write, { name: "按产品.xlsx", split: { docId, column: "产品", into: "files" } });
    expect(out.files.map((f: any) => [f.name, f.rows])).toEqual([
      ["按产品-A 型.xlsx", 2],
      ["按产品-B 型.xlsx", 2],
      ["按产品-C 型.xlsx", 1],
    ]);
    expect(out.newDocId).toBeUndefined();
    expect(model.value).toContain("已拆分为 3 个文件");
    const { out: first } = await run(inspect, { docId: out.files[0].docId });
    expect(first.sheetNames).toEqual(["A 型"]);
  });
});
