import { describe, expect, it } from "vitest";
import type { ChartData } from "../agent/lib/chart-spec";
import { addNativeCharts, chartOnSheet, chartXml, rangeRef } from "../agent/lib/formats/excel/native-chart";
import { parseXml, xmldom } from "../agent/lib/formats/word/xml";

async function workbook(build: (wb: import("exceljs").Workbook) => void): Promise<Buffer> {
  const ExcelJS = (await import("exceljs")).default;
  const wb = new ExcelJS.Workbook();
  build(wb);
  return Buffer.from(await wb.xlsx.writeBuffer());
}

async function unzip(buf: Buffer) {
  const JSZip = (await import("jszip")).default;
  const zip = await JSZip.loadAsync(buf);
  return (p: string) => zip.file(p)?.async("string");
}

const bars: ChartData = {
  type: "bar",
  title: "销量 & 金额 <对比>",
  xName: "区域",
  yName: "销量",
  categories: ["华北", "华东"],
  series: [
    { name: "销量", data: [1200, null] },
    { name: "金额", data: [24000, 6000] },
  ],
};

describe("native Excel charts", () => {
  it("rangeRef quotes sheet names", () => {
    expect(rangeRef("数据", 0, 2, 9)).toBe("'数据'!$A$2:$A$9");
    expect(rangeRef("Bob's", 27, 1)).toBe("'Bob''s'!$AB$1");
  });

  it("chartOnSheet lays out categories and series, chart to the right", () => {
    const { rows, chart } = chartOnSheet(bars, "图表");
    expect(rows).toEqual([["区域", "销量", "金额"], ["华北", 1200, 24000], ["华东", null, 6000]]);
    expect(chart.categories.ref).toBe("'图表'!$A$2:$A$3");
    expect(chart.series.map((s) => [s.nameRef, s.ref])).toEqual([
      ["'图表'!$B$1", "'图表'!$B$2:$B$3"],
      ["'图表'!$C$1", "'图表'!$C$2:$C$3"],
    ]);
    expect(chart.at.col).toBe(4);

    const scatter = chartOnSheet({ type: "scatter", title: "s", xName: "单价", yName: "销量", series: [{ name: "销量", data: [[1, 2], [3, 4]] }] }, "S");
    expect(scatter.rows).toEqual([["单价", "销量"], [1, 2], [3, 4]]);
    expect(scatter.chart.categories.values).toEqual([1, 3]);
  });

  it("every chart type is well-formed XML with escaped text and cached values", async () => {
    const x = await xmldom();
    for (const type of ["bar", "line", "area", "pie", "scatter"] as const) {
      const data: ChartData =
        type === "scatter" ? { ...bars, type, categories: undefined, series: [{ name: "y", data: [[1, 2]] }] } : { ...bars, type };
      const xml = chartXml(chartOnSheet(data, "表").chart);
      expect(() => parseXml(x, xml)).not.toThrow();
      expect(xml).toContain("销量 &amp; 金额 &lt;对比&gt;");
    }
    const bar = chartXml(chartOnSheet(bars, "表").chart);
    // A blank value is left out of the cache (a gap), not written as 0.
    expect(bar).toContain('<c:ptCount val="2"/><c:pt idx="0"><c:v>1200</c:v></c:pt></c:numCache>');
  });

  it("puts <drawing> before tableParts / extLst and registers the parts", async () => {
    const buf = await workbook((wb) => {
      const ws = wb.addWorksheet("数据");
      ws.addRow(["区域", "销量", "金额"]);
      ws.addRow(["华北", 1200, 24000]);
      ws.addRow(["华东", 300, 6000]);
      ws.addTable({ name: "T1", ref: "A5", columns: [{ name: "a" }], rows: [[1]] });
    });
    const { chart } = chartOnSheet(bars, "数据");
    const out = await addNativeCharts(buf, [chart, { ...chart, type: "pie", at: { col: 4, row: 21 } }]);
    const read = await unzip(out);
    const sheet = (await read("xl/worksheets/sheet1.xml"))!;
    expect(sheet.indexOf("<drawing ")).toBeGreaterThan(-1);
    expect(sheet.indexOf("<drawing ")).toBeLessThan(sheet.indexOf("<tableParts"));
    // Both charts share the sheet's one drawing.
    const drawing = (await read("xl/drawings/drawing1.xml"))!;
    expect(drawing.match(/<xdr:twoCellAnchor/g)).toHaveLength(2);
    expect(await read("xl/drawings/_rels/drawing1.xml.rels")).toContain("../charts/chart2.xml");
    expect(await read("xl/charts/chart2.xml")).toContain("<c:doughnutChart>");
    const types = (await read("[Content_Types].xml"))!;
    expect(types.match(/drawingml\.chart\+xml/g)).toHaveLength(2);

    // A sheet that already has a drawing is refused rather than given a second one.
    await expect(addNativeCharts(out, [chart])).rejects.toThrow(/已有绘图对象/);
    await expect(addNativeCharts(out, [{ ...chart, sheet: "没有" }])).rejects.toThrow(/不存在/);
  });
});
