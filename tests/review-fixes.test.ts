// Regression tests for the code-review findings.
import path from "node:path";
import { beforeAll, describe, expect, it } from "vitest";
import { tmpDir } from "./helpers";

const dir = await tmpDir();
process.env.DOC_STUDIO_WORKSPACE = path.join(dir, "ws");

const ExcelJS = (await import("exceljs")).default;
const { DocumentStore } = await import("../agent/lib/document-store");
const { compileExpr } = await import("../agent/lib/formats/excel/expr");
const { transformOpSchema } = await import("../agent/lib/formats/excel/schemas");
const { applyTransforms } = await import("../agent/lib/formats/excel/table");
const { buildChart } = await import("../agent/lib/formats/excel/chart");
const { readWorkbook, findSheet, sheetRefs } = await import("../agent/lib/formats/excel/read");
const { writeNewWorkbook } = await import("../agent/lib/formats/excel/write");
const { stripMarkdownMarker } = await import("../agent/lib/markdown-text");
const write = (await import("../agent/tools/excel_write")).default as any;
const transform = (await import("../agent/tools/excel_transform")).default as any;
const report = (await import("../agent/tools/report_generate")).default as any;

const run = (tool: any, input: unknown) => tool.execute(tool.inputSchema.parse(input), {});
const store = () => new DocumentStore();

async function importRows(name: string, sheets: Record<string, unknown[][]>, setup?: (wb: any) => void) {
  const wb = new ExcelJS.Workbook();
  for (const [sheet, rows] of Object.entries(sheets)) {
    const ws = wb.addWorksheet(sheet);
    for (const r of rows) ws.addRow(r);
  }
  setup?.(wb);
  const file = path.join(dir, name);
  await wb.xlsx.writeFile(file);
  return (await store().importFile(file)).id;
}

describe("1. computed columns follow Excel semantics", () => {
  it("blank = 0, numeric text coerced, other text #VALUE!, x/0 #DIV/0!, errors propagate", () => {
    const e = compileExpr("[a] / [b]");
    const get = (a: unknown, b: unknown) => (c: string) => (c === "a" ? a : b);
    expect(e.evaluate(get(6, null))).toBe("#DIV/0!");
    expect(e.evaluate(get(null, 2))).toBe(0);
    expect(e.evaluate(get("1,200", "50%"))).toBe(2400);
    expect(e.evaluate(get("abc", 2))).toBe("#VALUE!");
    expect(e.evaluate(get("#N/A", 2))).toBe("#N/A");
  });

  it("writes the error as the formula's cached result, readable back as the same error", async () => {
    const { table, log } = applyTransforms({ columns: ["a", "b"], rows: [[6, 3], [6, 0], [6, null]] }, [
      { op: "addColumn", name: "c", expr: "[a]/[b]", asFormula: true },
    ]);
    expect(table.rows.map((r) => r[2])).toEqual([2, "#DIV/0!", "#DIV/0!"]);
    expect(log[0]).toMatch(/1 行引用了空单元格.*2 行结果为 #DIV\/0!/);
    const out = path.join(dir, "errors.xlsx");
    await writeNewWorkbook(out, [{ name: "S", table }]);
    expect(findSheet(await readWorkbook(out)).rows.map((r) => r[2])).toEqual(["c", 2, "#DIV/0!", "#DIV/0!"]);
  });
});

describe("2. replace rejects an empty search", () => {
  it("validates find", () => {
    expect(transformOpSchema.safeParse({ op: "replace", find: "", replaceWith: "-" }).success).toBe(false);
    expect(transformOpSchema.safeParse({ op: "replace", find: "x*", replaceWith: "-", regex: true }).success).toBe(false);
    expect(transformOpSchema.safeParse({ op: "replace", find: "(", replaceWith: "-", regex: true }).success).toBe(false);
    expect(transformOpSchema.safeParse({ op: "replace", find: "区", replaceWith: "" }).success).toBe(true);
  });
});

describe("3. split puts every row in exactly one sheet", () => {
  it("treats 1 / \"1\" and \"华东\" / \"华东 \" as one value", async () => {
    const docId = await importRows("split.xlsx", {
      S: [["区域", "编号"], ["华东", 1], ["华东 ", "1"], ["华南", 2]],
    });
    const byRegion = await run(write, { name: "按区域", split: { docId, column: "区域" } });
    expect(byRegion.sheets).toEqual(["「华东」2 行", "「华南」1 行"]);
    const byId = await run(write, { name: "按编号", split: { docId, column: "编号" } });
    expect(byId.sheets).toEqual(["「1」2 行", "「2」1 行"]);
  });
});

describe("4. chart categories don't overwrite each other", () => {
  it("merges 2024 and \"2024\" into one summed category", () => {
    const chart = buildChart(
      { columns: ["年份", "金额"], rows: [[2024, 10], ["2024", 5], [2025, 1]] },
      { type: "bar", title: "t", x: "年份", y: [{ column: "金额", fn: "sum" }], limit: 30 },
    );
    expect(chart.categories).toEqual(["2024", "2025"]);
    expect(chart.series[0]!.data).toEqual([15, 1]);
  });
});

describe("5. warns when other sheets reference the rebuilt sheet", () => {
  it("parses sheet references", () => {
    expect(sheetRefs("SUM(明细!D2:D9)+'My Sheet'!A1+'it''s'!B2+[ext.xlsx]Other!A1")).toEqual(["明细", "My Sheet", "it's"]);
  });

  it("lists dependent sheets and defined names in warnings", async () => {
    const docId = await importRows(
      "refs.xlsx",
      { 明细: [["区域", "金额"], ["华东", 1], ["华东", 1], ["华南", 2]], 汇总: [["合计"]] },
      (wb) => {
        wb.getWorksheet("汇总").getCell("A2").value = { formula: "SUM(明细!B2:B4)", result: 4 };
        wb.definedNames.add("明细!$B$2:$B$4", "金额区");
      },
    );
    const out = await run(transform, { docId, sheet: "明细", ops: [{ op: "dedupe" }] });
    expect(out.warnings.join("\n")).toMatch(/「汇总」中有公式引用了「明细」/);
    expect(out.warnings.join("\n")).toMatch(/命名区域 金额区/);
  });
});

describe("6. report_generate validates before saving", () => {
  it("leaves no report behind when appendToDocId is not an .xlsx", async () => {
    const csv = path.join(dir, "data.csv");
    (await import("node:fs")).writeFileSync(csv, "a,b\n1,2\n");
    const csvId = (await store().importFile(csv)).id;
    const before = (await store().list()).length;
    await expect(
      run(report, { title: "R", sections: [{ heading: "h", markdown: "x" }], appendToDocId: csvId }),
    ).rejects.toThrow(/需要是 \.xlsx/);
    expect((await store().list()).length).toBe(before);
  });

  it("refuses to append to a workbook with unsaved changes", async () => {
    const { drafts } = await import("../agent/lib/excel-context");
    const docId = await importRows("草稿中.xlsx", { S: [["a"], [1]] });
    await drafts().addEntry(docId, { author: "user", label: "x", ops: [{ kind: "setCells", sheet: "S", cells: [{ r: 1, c: 0, v: 2 }] }] });
    const before = (await store().list()).length;
    await expect(run(report, { title: "R", sections: [{ heading: "h", markdown: "x" }], appendToDocId: docId })).rejects.toThrow(/未保存的修改/);
    expect((await store().list()).length).toBe(before);
  });
});

describe("9. report sheet keeps negative numbers", () => {
  it("strips markdown markers but not a minus sign", () => {
    expect(stripMarkdownMarker("-12.5% 环比下降")).toBe("-12.5% 环比下降");
    expect(stripMarkdownMarker("- -12.5% 环比下降")).toBe("-12.5% 环比下降");
    expect(stripMarkdownMarker("## 小结")).toBe("小结");
    expect(stripMarkdownMarker("> 1. **重点**")).toBe("重点");
  });
});

beforeAll(() => {});
