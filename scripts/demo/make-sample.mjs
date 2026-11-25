// Writes a realistic sample workbook for the README demo: a title row, 2026 H1 sales by
// region/product, plus the mess real files have (padded text, duplicate rows, text numbers).
// Usage: node scripts/demo/make-sample.mjs <out.xlsx>
import ExcelJS from "exceljs";

const out = process.argv[2];
if (!out) throw new Error("usage: make-sample.mjs <out.xlsx>");

const regions = ["华东", "华南", "华北", "西南"];
const products = ["智能手表", "蓝牙耳机", "移动电源"];
const price = { 智能手表: 899, 蓝牙耳机: 299, 移动电源: 129 };
const weight = { 华东: 1.6, 华南: 1.3, 华北: 1.0, 西南: 0.7 };
let seed = 7;
const rand = () => ((seed = (seed * 9301 + 49297) % 233280) / 233280);

const rows = [];
for (let m = 1; m <= 6; m++) {
  for (const region of regions) {
    for (const product of products) {
      const qty = Math.round((60 + rand() * 80) * weight[region] * (1 + m * 0.08));
      rows.push([`2026-${String(m).padStart(2, "0")}-${String(3 + Math.floor(rand() * 24)).padStart(2, "0")}`, region, product, qty, price[product]]);
    }
  }
}
// Mess: padded regions, text numbers, duplicated rows.
rows[3][1] = "华东 ";
rows[17][1] = " 华南";
rows[40][3] = rows[40][3].toLocaleString("en-US") + "";
rows[41][3] = String(rows[41][3]);
for (const i of [5, 22, 51, 63]) rows.splice(i + 1, 0, [...rows[i]]);

const wb = new ExcelJS.Workbook();
const ws = wb.addWorksheet("销售明细");
ws.addRow(["2026 年上半年销售明细"]).font = { bold: true, size: 14 };
ws.mergeCells("A1:F1");
const header = ws.addRow(["日期", "区域", "产品", "销量", "单价", "金额"]);
header.font = { bold: true };
rows.forEach((r, i) => {
  const n = i + 3;
  const [y, mo, d] = r[0].split("-").map(Number);
  ws.addRow([new Date(Date.UTC(y, mo - 1, d)), r[1], r[2], r[3], r[4], { formula: `D${n}*E${n}`, result: (Number(String(r[3]).replace(/,/g, "")) || 0) * r[4] }]);
});
ws.getColumn(1).numFmt = "yyyy-mm-dd";
[12, 8, 10, 8, 8, 10].forEach((w, i) => (ws.getColumn(i + 1).width = w));
wb.addWorksheet("说明").addRow(["数据来源：销售系统导出"]);
await wb.xlsx.writeFile(out);
console.log(`wrote ${out}: ${rows.length} data rows`);
