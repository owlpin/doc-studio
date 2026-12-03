// Spreadsheets as beginners actually have them: merged 部门 cells, a 合计 row under the data, a
// two-row header, ID numbers stored as numbers, numbers and dates stored as text, notes under the
// table, and a 100k-row sheet. Statistics must not be silently wrong, and edits must keep the
// 合计 row (and its SUM) where it belongs.
import path from "node:path";
import { describe, expect, it } from "vitest";
import { tmpDir } from "./helpers";

const dir = await tmpDir();
process.env.DOC_STUDIO_WORKSPACE = path.join(dir, "ws");
// The tools save each change as the app does (vitest.config.ts turns that off for draft-engine tests).
process.env.DOC_STUDIO_DRAFTS_ONLY = "0";

const { DocumentStore } = await import("../agent/lib/document-store");
const { DraftService } = await import("../agent/lib/drafts/service");
const { readWorkbook } = await import("../agent/lib/formats/excel/read");
const inspect = (await import("../agent/tools/excel_inspect")).default;
const query = (await import("../agent/tools/excel_query")).default;
const transform = (await import("../agent/tools/excel_transform")).default;

const store = new DocumentStore();
/** Saves each change to the file, as the app does, so the tests read back what Excel would open. */
const excel = new DraftService(store, (p) => readWorkbook(p), { autosave: true });

type AnyTool = { execute: (input: any, ctx: any) => any; toModelOutput?: (out: any, ctx?: any) => any; inputSchema: any };
const ctx = { abortSignal: new AbortController().signal } as any;
async function run(tool: unknown, input: unknown) {
  const t = tool as AnyTool;
  const out = await t.execute(t.inputSchema.parse(input), ctx);
  const model = t.toModelOutput ? await t.toModelOutput(out, {}) : out;
  return { out, text: String(model.value) };
}

let n = 0;
async function make(build: (ws: any) => void, sheet = "表1") {
  const ExcelJS = (await import("exceljs")).default;
  const wb = new ExcelJS.Workbook();
  build(wb.addWorksheet(sheet));
  const file = path.join(dir, `表${++n}.xlsx`);
  await wb.xlsx.writeFile(file);
  return (await store.importFile(file)).id;
}
const saved = async (docId: string, sheet = "表1") =>
  (await readWorkbook(store.filePath(await store.get(docId)))).sheets.find((s) => s.name === sheet)!;

describe("merged cells in the data", () => {
  const build = (ws: any) => {
    ws.addRow(["部门", "姓名", "工资"]);
    ws.addRow(["销售部", "张三", 5000]);
    ws.addRow([null, "李四", 6000]);
    ws.addRow([null, "王五", 7000]);
    ws.addRow(["技术部", "赵六", 9000]);
    ws.addRow([null, "钱七", 8000]);
    ws.mergeCells("A2:A4");
    ws.mergeCells("A5:A6");
  };

  it("a merged 部门 counts for every person it spans", async () => {
    const docId = await make(build);
    const { out } = await run(query, { docId, groupBy: ["部门"], aggregates: [{ fn: "sum", column: "工资" }] });
    expect(out.rows).toEqual([["销售部", 18000], ["技术部", 17000]]);
    const { text } = await run(inspect, { docId });
    expect(text).toContain("纵向合并单元格（A2:A4, A5:A6）");
    expect(text).toContain("销售部(3) 技术部(2)");
  });

  it("the copied values never reach the file", async () => {
    const docId = await make(build);
    await run(transform, { docId, ops: [{ op: "trim" }] });
    const s = await saved(docId);
    expect(s.rows.map((r) => r[0])).toEqual(["部门", "销售部", null, null, "技术部", null]);
  });
});

describe("a two-row header", () => {
  it("names columns from both rows", async () => {
    const docId = await make((ws) => {
      ws.addRow(["姓名", "一季度", null, "二季度", null]);
      ws.addRow([null, "销量", "金额", "销量", "金额"]);
      ws.addRow(["张三", 1, 100, 2, 200]);
      ws.addRow(["李四", 3, 300, 4, 400]);
      ws.mergeCells("A1:A2");
      ws.mergeCells("B1:C1");
      ws.mergeCells("D1:E1");
    });
    const { out, text } = await run(inspect, { docId });
    expect(out.sheets[0].columns.map((c: any) => c.name)).toEqual(["姓名", "一季度-销量", "一季度-金额", "二季度-销量", "二季度-金额"]);
    expect(out.sheets[0].dataRows).toBe(2);
    expect(text).toContain("表头占第 1–2 行");
    const { out: q } = await run(query, { docId, aggregates: [{ fn: "sum", column: "二季度-金额" }] });
    expect(q.rows).toEqual([[600]]);
  });

  it("a merged title row is not a group header", async () => {
    const docId = await make((ws) => {
      ws.addRow(["2026 年工资表"]);
      ws.mergeCells("A1:C1");
      ws.addRow(["部门", "姓名", "工资"]);
      ws.addRow(["销售部", "张三", 5000]);
    });
    const { out } = await run(inspect, { docId });
    expect(out.sheets[0].headerRow).toBe(2);
    expect(out.sheets[0].columns.map((c: any) => c.name)).toEqual(["部门", "姓名", "工资"]);
  });
});

describe("合计 rows", () => {
  const withTotal = (ws: any) => {
    ws.addRow(["区域", "客户", "金额"]);
    ws.addRow(["华东", "甲", 100]);
    ws.addRow(["华南", "乙", 300]);
    ws.addRow(["华东", "甲", 100]); // duplicate
    ws.addRow(["华北", "丙", 200]);
    ws.addRow(["合计", null, { formula: "SUM(C2:C5)", result: 700 }]);
    ws.addRow([]);
    ws.addRow(["备注：金额单位为元"]);
  };

  it("are left out of statistics", async () => {
    const docId = await make(withTotal);
    const { out } = await run(query, { docId, aggregates: [{ fn: "sum", column: "金额" }, { fn: "count" }] });
    expect(out.rows).toEqual([[700, 4]]);
    const { out: ins, text } = await run(inspect, { docId });
    expect(ins.sheets[0].dataRows).toBe(4);
    expect(text).toContain("第 6 行「合计」");
    expect(text).toContain("第 8 行「备注：金额单位为元」");
  });

  it("subtotals inside the table are left out too", async () => {
    const docId = await make((ws) => {
      ws.addRow(["区域", "金额"]);
      ws.addRow(["华东", 100]);
      ws.addRow(["华东", 50]);
      ws.addRow(["小计", 150]);
      ws.addRow(["华南", 300]);
      ws.addRow(["小计", 300]);
      ws.addRow(["总计", 450]);
    });
    const { out } = await run(query, { docId, groupBy: ["区域"], aggregates: [{ fn: "sum", column: "金额" }] });
    expect(out.rows).toEqual([["华东", 150], ["华南", 300]]);
  });

  it("a value that only looks like a label further right is data", async () => {
    const docId = await make((ws) => {
      ws.addRow(["日期", "客户", "类型", "金额"]);
      ws.addRow(["2026-01-01", "甲", "Total", 5]);
      ws.addRow(["2026-01-02", "乙", "单件", 7]);
    });
    const { out } = await run(query, { docId, aggregates: [{ fn: "sum", column: "金额" }] });
    expect(out.rows).toEqual([[12]]);
  });

  it("stay at the bottom when sorting, and their SUM follows the data", async () => {
    const docId = await make(withTotal);
    await run(transform, { docId, ops: [{ op: "dedupe" }, { op: "sort", by: [{ column: "金额", dir: "desc" }] }] });
    const s = await saved(docId);
    // (the row freed by the removed duplicate is left blank at the end of the sheet)
    expect(s.rows.map((r) => r[0]).slice(0, 7)).toEqual(["区域", "华南", "华北", "华东", "合计", null, "备注：金额单位为元"]);
    expect(s.rows.slice(7).every((r) => r.every((v) => v === null))).toBe(true);
    expect(s.formulas?.[4]?.[2]).toBe("SUM(C2:C4)"); // one duplicate removed: the range shrinks
  });

  it("follow a dropped column", async () => {
    const docId = await make(withTotal);
    await run(transform, { docId, ops: [{ op: "dropColumns", columns: ["客户"] }] });
    const s = await saved(docId);
    expect(s.rows[5]!.slice(0, 2)).toEqual(["合计", 700]);
    expect(s.formulas?.[5]?.[1]).toBe("SUM(B2:B5)");
  });

  it("stay at the bottom with the sort button too", async () => {
    const docId = await make(withTotal);
    await excel.addEntry(docId, { author: "agent", label: "排序", ops: [{ kind: "sortRows", sheet: "表1", col: 2, desc: true }] });
    const s = await saved(docId);
    expect(s.rows.map((r) => r[0])).toEqual(["区域", "华南", "华北", "华东", "华东", "合计", null, "备注：金额单位为元"]);
    expect(s.formulas?.[5]?.[2]).toBe("SUM(C2:C5)");
  });
});

describe("values that trip beginners up", () => {
  const build = (ws: any) => {
    ws.addRow(["身份证号", "身份证（文本）", "金额", "日期", "工号"]);
    ws.addRow([110101199001011234, "110101199001011234", "1,200", new Date(Date.UTC(2026, 0, 5)), "00123"]);
    ws.addRow([110101199001015678, "11010119900101567X", "¥300", "2026/1/6", "00124"]);
    ws.addRow([110101199001019999, "110101199001019999", " 12 ", "2026年1月7日", "00125"]);
    ws.addRow([110101199001010001, "110101199001010001", 5, "1月9日", "00126"]);
    ws.getColumn(4).numFmt = "yyyy-mm-dd";
  };

  it("inspect warns about lost digits, numbers stored as text and mixed dates", async () => {
    const docId = await make(build);
    const { out, text } = await run(inspect, { docId });
    const cols = Object.fromEntries(out.sheets[0].columns.map((c: any) => [c.name, c]));
    expect(cols["身份证号"].longNumbers).toBe(4);
    expect(cols["身份证号"].sum).toBeUndefined(); // a sum of ID numbers means nothing
    expect(cols["身份证（文本）"].textNumbers).toBeUndefined(); // codes stay text: never suggest converting
    expect(cols["工号"].textNumbers).toBeUndefined();
    expect(cols["金额"].textNumbers).toBe(3);
    expect(cols["日期"].textDates).toBe(3);
    expect(text).toContain("超过 15 位的数字");
    expect(text).toContain("存成文本的数字");
  });

  it("text numbers still add up in queries", async () => {
    const docId = await make(build);
    const { out } = await run(query, { docId, aggregates: [{ fn: "sum", column: "金额" }] });
    expect(out.rows).toEqual([[1517]]);
  });

  it("a date that can't be converted keeps its value", async () => {
    const docId = await make(build);
    const { text } = await run(transform, { docId, ops: [{ op: "cast", column: "日期", to: "date" }] });
    expect(text).toContain("保留原样（如 「1月9日」）");
    const s = await saved(docId);
    expect(s.rows.slice(1).map((r) => r[3])).toEqual(["2026-01-05", "2026-01-06", "2026-01-07", "1月9日"]);
  });
});

describe("a large sheet", () => {
  it("100,000 rows: inspect, query and transform stay fast", async () => {
    const ExcelJS = (await import("exceljs")).default;
    const file = path.join(dir, "流水.xlsx");
    const wb = new ExcelJS.stream.xlsx.WorkbookWriter({ filename: file });
    const ws = wb.addWorksheet("流水");
    ws.addRow(["单号", "日期", "区域", "客户", "产品", "数量", "单价", "金额", "备注", "业务员"]).commit();
    for (let i = 0; i < 100_000; i++)
      ws.addRow([`SO${i}`, `2026-0${(i % 9) + 1}-15`, ["华东", "华南", "华北"][i % 3], `客户${i % 500}`, `产品${i % 40}`,
        i % 17, 9.5, (i % 17) * 9.5, "按合同分批发货", `业务员${i % 30}`]).commit();
    ws.addRow(["合计", null, null, null, null, null, null, { formula: "SUM(H2:H100001)" }]).commit();
    await wb.commit();
    const docId = (await store.importFile(file)).id;

    const time = async (f: () => Promise<unknown>) => {
      const t0 = performance.now();
      await f();
      return performance.now() - t0;
    };
    const first = await time(() => run(inspect, { docId }));
    const q = await time(async () => {
      const { out } = await run(query, { docId, groupBy: ["区域"], aggregates: [{ fn: "count" }] });
      expect(out.rows.map((r: any) => r[1])).toEqual([33334, 33333, 33333]); // the 合计 row isn't counted
    });
    console.log(`[100k] inspect ${Math.round(first)} ms, query ${Math.round(q)} ms`);
    expect(first).toBeLessThan(15_000);
    expect(q).toBeLessThan(2_000);
  }, 120_000);
});
