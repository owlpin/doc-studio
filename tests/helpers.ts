import { mkdtemp } from "node:fs/promises";
import os from "node:os";
import path from "node:path";

export async function tmpDir(prefix = "doc-studio-test-") {
  return mkdtemp(path.join(os.tmpdir(), prefix));
}

/** Build a sample sales workbook: title row, header on row 2, dupes, blanks, a formula, a date column, merged title. */
export async function makeSalesXlsx(file: string) {
  const ExcelJS = (await import("exceljs")).default;
  const wb = new ExcelJS.Workbook();
  const ws = wb.addWorksheet("销售");
  ws.addRow(["2026 年销售明细"]);
  ws.mergeCells("A1:F1");
  ws.addRow(["日期", "区域", " 产品 ", "销量", "单价", "金额"]);
  const data: [string, string, string, number | string | null, number][] = [
    ["2026-01-05", "华东", "A 型", 10, 20],
    ["2026-01-06", "华南", "B 型", 5, 30],
    ["2026-01-06", "华南", "B 型", 5, 30], // duplicate
    ["2026-02-01", " 华北 ", "A 型", "1,200", 20], // text number + padded region
    ["2026-02-03", "华东", "C 型", null, 50], // blank qty
  ];
  data.forEach(([d, region, product, qty, price], i) => {
    const r = i + 3;
    const [y, m, dd] = d.split("-").map(Number) as [number, number, number];
    ws.addRow([new Date(Date.UTC(y, m - 1, dd)), region, product, qty, price, { formula: `D${r}*E${r}` }]);
  });
  ws.getColumn(1).numFmt = "yyyy-mm-dd";
  ws.getColumn(1).width = 14;
  const other = wb.addWorksheet("说明");
  other.addRow(["这是说明页"]);
  other.getCell("A1").font = { bold: true, color: { argb: "FFFF0000" } };
  await wb.xlsx.writeFile(file);
}
