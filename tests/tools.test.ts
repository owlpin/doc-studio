import path from "node:path";
import { readFile } from "node:fs/promises";
import { beforeAll, describe, expect, it } from "vitest";
import { makeSalesXlsx, tmpDir } from "./helpers";

// Tools resolve the workspace from DOC_STUDIO_WORKSPACE; set it before importing them.
const dir = await tmpDir();
process.env.DOC_STUDIO_WORKSPACE = path.join(dir, "ws");

const { DocumentStore } = await import("../agent/lib/document-store");
const docList = (await import("../agent/tools/doc_list")).default;
const inspect = (await import("../agent/tools/excel_inspect")).default;
const readRange = (await import("../agent/tools/excel_read_range")).default;
const query = (await import("../agent/tools/excel_query")).default;
const transform = (await import("../agent/tools/excel_transform")).default;
const write = (await import("../agent/tools/excel_write")).default;
const chart = (await import("../agent/tools/excel_chart")).default;
const report = (await import("../agent/tools/report_generate")).default;

type AnyTool = { execute: (input: any, ctx: any) => any; toModelOutput?: (out: any, ctx?: any) => any; inputSchema: any };
const ctx = { abortSignal: new AbortController().signal } as any;
async function run(tool: unknown, input: unknown) {
  const t = tool as AnyTool;
  const parsed = t.inputSchema.parse(input); // apply zod defaults like eve does
  const out = await t.execute(parsed, ctx);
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
    const { out } = await run(docList, {});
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

  it("excel_transform creates a new version and leaves the original", async () => {
    const t = transform as unknown as AnyTool & { approval: { request: (c: any) => Promise<string> } };
    const ops = [{ op: "trim" }, { op: "dedupe" }, { op: "cast", column: "销量", to: "number" }];
    // small deletion -> no approval needed... except 1/5 rows = 20% < 30%
    expect(await t.approval.request({ toolInput: { docId, ops } })).toBe("not-applicable");
    // deleting most rows -> approval
    expect(
      await t.approval.request({ toolInput: { docId, ops: [{ op: "deleteRows", where: [{ column: "单价", op: "lte", value: 30 }] }] } }),
    ).toBe("user-approval");

    const before = await readFile(new DocumentStore().filePath(await new DocumentStore().get(docId)));
    const { out, model } = await run(transform, { docId, ops });
    expect(out.rowsBefore).toBe(5);
    expect(out.rowsAfter).toBe(4);
    expect(out.name).toBe("销售明细（修改）.xlsx");
    expect(out.warnings.join()).toMatch(/标题行/);
    expect(model.value).toContain(out.newDocId);
    const after = await readFile(new DocumentStore().filePath(await new DocumentStore().get(docId)));
    expect(after.equals(before)).toBe(true);

    const { out: again } = await run(inspect, { docId: out.newDocId, sheet: "销售" });
    expect(again.sheets[0].headerRow).toBe(1);
    expect(again.sheets[0].columns.find((c: any) => c.name === "销量").type).toBe("number");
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

  it("report_generate", async () => {
    const { out } = await run(report, {
      title: "一月销售报告",
      summary: "华北贡献最大",
      sections: [
        { heading: "区域", markdown: "华北最高。", chart: { docId, type: "pie", title: "区域占比", x: "区域", y: [{ column: "销量" }] } },
      ],
      appendToDocId: docId,
    });
    expect(out.markdown).toContain("```chart");
    expect(out.charts).toHaveLength(1);
    const { out: wb } = await run(inspect, { docId: out.workbookDocId });
    expect(wb.sheetNames).toEqual(["销售", "说明", "报告"]);
    const docs = await new DocumentStore().list();
    expect(docs.find((d) => d.id === out.docId)?.format).toBe("report");
  });
});
