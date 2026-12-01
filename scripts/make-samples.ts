// Generates the sample files offered on first launch ("用示例试试") into resources/samples/.
// Run once and commit the output:
//   npx esbuild scripts/make-samples.ts --bundle --platform=node --format=esm --packages=external --outfile=dist/scripts/make-samples.mjs && node dist/scripts/make-samples.mjs
import { mkdirSync } from "node:fs";
import path from "node:path";
import { createDocx } from "../agent/lib/formats/word/create";

const out = path.resolve(process.argv[2] ?? "resources/samples");
mkdirSync(out, { recursive: true });

// A sales sheet with the usual mess to clean: padded names, duplicates, numbers stored as text, blanks.
async function salesXlsx(file: string) {
  const ExcelJS = (await import("exceljs")).default;
  const wb = new ExcelJS.Workbook();
  const ws = wb.addWorksheet("销售明细");
  ws.addRow(["日期", "区域", "销售员", "产品", "销量", "单价", "金额"]);
  const regions = ["华东", "华南", "华北", "西南"];
  const people: Record<string, string[]> = { 华东: ["王磊", "李娜"], 华南: ["陈晨", "刘洋"], 华北: ["赵敏", "孙浩"], 西南: ["周杰", "吴倩"] };
  const products: [string, number][] = [["智能台灯", 199], ["无线耳机", 299], ["便携音箱", 159], ["移动电源", 99]];
  // Deterministic pseudo-random so regenerating gives the same file.
  let seed = 7;
  const rand = () => ((seed = (seed * 9301 + 49297) % 233280) / 233280);
  const rows: (string | number | Date | null)[][] = [];
  for (let month = 0; month < 6; month++) {
    for (let i = 0; i < 12; i++) {
      const region = regions[Math.floor(rand() * regions.length)]!;
      const person = people[region]![Math.floor(rand() * 2)]!;
      const [product, price] = products[Math.floor(rand() * products.length)]!;
      const qty = 5 + Math.floor(rand() * 60);
      const day = 1 + Math.floor(rand() * 27);
      rows.push([new Date(Date.UTC(2026, month, day)), region, person, product, qty, price]);
    }
  }
  rows.sort((a, b) => (a[0] as Date).getTime() - (b[0] as Date).getTime());
  // Mess: padded region names, a number stored as text, a blank quantity, two duplicate rows.
  rows[3]![1] = ` ${rows[3]![1]} `;
  rows[17]![1] = `${rows[17]![1]} `;
  rows[25]![4] = `${rows[25]![4]}`;
  rows[40]![4] = null;
  rows.splice(10, 0, [...rows[9]!]);
  rows.splice(50, 0, [...rows[49]!]);
  rows.forEach((r, i) => {
    const n = i + 2;
    ws.addRow([...r, { formula: `E${n}*F${n}` }]);
  });
  ws.getColumn(1).numFmt = "yyyy-mm-dd";
  ws.getColumn(1).width = 12;
  ws.getColumn(4).width = 12;
  ws.getRow(1).font = { bold: true };
  ws.views = [{ state: "frozen", ySplit: 1 }];
  await wb.xlsx.writeFile(file);
}

const memo = `本文是一份产品发布会的内部通知草稿，可以让 AI 帮你润色、改错、翻译或调整结构。

## 一、活动背景

为了配合下半年的市场推广计划，公司决定在七月中旬举办智能家居新品发布会。本次发布会将会集中展示我们今年研发的三款新产品，同时邀请重点渠道商和媒体参加，希望能够进一步的提升品牌在行业内的影响力。

## 二、时间与地点

- 时间：2026 年 7 月 15 日（星期三）下午 2:00 - 5:00
- 地点：上海国际会议中心 3 楼 B 厅
- 签到：下午 1:30 开始

## 三、工作分工

市场部负责整体策划和媒体邀约，研发部负责产品演示的准备，销售部负责渠道商的邀请与接待。行政部负责场地布置、物料采购以及当天的后勤保障工作。各部门请在 7 月 1 日前把详细的执行方案提交给项目组。

## 四、注意事项

1. 所有对外的宣传资料必需经过市场部审核后才能发布。
2. 演示设备请提前一天完成调试，避免现场出现问题。
3. 如有任何疑问，请及时与项目组联系。

项目组
2026 年 6 月 10 日
`;

await salesXlsx(path.join(out, "示例-销售明细.xlsx"));
await createDocx({ title: "关于举办新品发布会的通知", markdown: memo, outPath: path.join(out, "示例-发布会通知.docx") });
console.log(`samples written to ${out}`);
