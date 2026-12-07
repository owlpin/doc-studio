// Generates the demo files used in the tutorial videos into videos/tutorials/samples/ (one folder per episode).
// Deterministic: regenerating gives the same files, so a re-recorded take shows the same numbers.
//   npx esbuild scripts/make-tutorial-samples.ts --bundle --platform=node --format=esm --packages=external --outfile=dist/scripts/make-tutorial-samples.mjs && node dist/scripts/make-tutorial-samples.mjs
import { copyFileSync, mkdirSync } from "node:fs";
import path from "node:path";
import { createDocx } from "../agent/lib/formats/word/create";

const out = path.resolve(process.argv[2] ?? "videos/tutorials/samples");
const dir = (name: string) => {
  const d = path.join(out, name);
  mkdirSync(d, { recursive: true });
  return d;
};

type Cell = string | number | Date | null | { formula: string };

function rng(seed: number) {
  return () => ((seed = (seed * 9301 + 49297) % 233280) / 233280);
}
const pick = <T>(rand: () => number, list: T[]) => list[Math.floor(rand() * list.length)]!;

async function writeXlsx(file: string, sheets: { name: string; rows: Cell[][]; widths?: number[]; dateCols?: number[]; textCols?: number[] }[]) {
  const ExcelJS = (await import("exceljs")).default;
  const wb = new ExcelJS.Workbook();
  for (const s of sheets) {
    const ws = wb.addWorksheet(s.name);
    for (const r of s.rows) ws.addRow(r);
    s.widths?.forEach((w, i) => (ws.getColumn(i + 1).width = w));
    for (const c of s.dateCols ?? []) ws.getColumn(c).numFmt = "yyyy-mm-dd";
    for (const c of s.textCols ?? []) ws.getColumn(c).numFmt = "@";
    ws.getRow(1).font = { bold: true };
    ws.views = [{ state: "frozen", ySplit: 1 }];
  }
  await wb.xlsx.writeFile(file);
}

// E00 / E02 / E08 / E10: the samples the app ships with, so viewers can follow along with "用示例试试".
for (const ep of ["e00-quickstart", "e02-chart", "e08-history", "e10-report"]) {
  copyFileSync("resources/samples/示例-销售明细.xlsx", path.join(dir(ep), "示例-销售明细.xlsx"));
}

// E03: a customer list with every common mess: padded names, one city written three ways, dates in four
// notations, amounts stored as text, the same phone registered twice.
{
  const rand = rng(11);
  const surnames = ["王", "李", "张", "刘", "陈", "杨", "赵", "黄", "周", "吴", "徐", "孙"];
  const given = ["伟", "芳", "娜", "敏", "静", "磊", "洋", "艳", "勇", "杰", "婷", "浩", "欣怡", "子涵", "建国", "晓梅"];
  const cities: string[][] = [
    ["上海", "上海市", "上海 "],
    ["北京", "北京市", " 北京"],
    ["广州", "广州市", "广州"],
    ["成都", "成都市", "成都 "],
  ];
  const rows: Cell[][] = [["客户姓名", "手机号", "城市", "登记日期", "订单金额"]];
  const body: Cell[][] = [];
  for (let i = 0; i < 40; i++) {
    const name = pick(rand, surnames) + pick(rand, given);
    const phone = `13${Math.floor(rand() * 9)}${String(Math.floor(rand() * 1e8)).padStart(8, "0")}`;
    const city = pick(rand, pick(rand, cities));
    const m = 1 + Math.floor(rand() * 6);
    const d = 1 + Math.floor(rand() * 27);
    const style = Math.floor(rand() * 4);
    const pad = (n: number) => String(n).padStart(2, "0");
    const date: Cell =
      style === 0 ? new Date(Date.UTC(2026, m - 1, d)) : style === 1 ? `2026/${m}/${d}` : style === 2 ? `2026.${pad(m)}.${pad(d)}` : `2026年${m}月${d}日`;
    const amount = 200 + Math.floor(rand() * 98) * 50;
    body.push([i % 9 === 4 ? ` ${name} ` : name, phone, city, date, i % 7 === 3 ? `${amount}` : amount]);
  }
  // Four customers registered twice: same phone, a later date.
  for (const i of [2, 9, 17, 30]) {
    const [name, phone, city, , amount] = body[i]!;
    body.push([String(name).trim(), phone, String(city).trim(), new Date(Date.UTC(2026, 5, 20 + (i % 8))), amount]);
  }
  rows.push(...body);
  await writeXlsx(path.join(dir("e03-clean"), "客户登记表.xlsx"), [{ name: "客户登记", rows, widths: [12, 14, 10, 16, 12], textCols: [2] }]);
}

// E04: half a year of expense claims to summarise by department and month.
{
  const rand = rng(23);
  const depts: Record<string, string[]> = {
    市场部: ["林悦", "郑凯", "何静"],
    销售部: ["马超", "罗欣", "高阳", "宋佳"],
    研发部: ["梁博", "谢宇", "韩雪"],
    行政部: ["唐莉", "冯涛"],
    财务部: ["曹颖", "邓辉"],
  };
  const kinds: [string, number, number][] = [["差旅费", 600, 4200], ["招待费", 300, 2600], ["办公用品", 50, 900], ["交通费", 30, 400], ["培训费", 800, 5000]];
  const body: Cell[][] = [];
  for (let m = 0; m < 6; m++) {
    for (let i = 0; i < 30; i++) {
      const dept = pick(rand, Object.keys(depts));
      const [kind, lo, hi] = pick(rand, kinds);
      body.push([new Date(Date.UTC(2026, m, 1 + Math.floor(rand() * 27))), dept, kind, pick(rand, depts[dept]!), Math.round((lo + rand() * (hi - lo)) / 10) * 10]);
    }
  }
  body.sort((a, b) => (a[0] as Date).getTime() - (b[0] as Date).getTime());
  await writeXlsx(path.join(dir("e04-pivot"), "费用报销明细.xlsx"), [
    { name: "报销明细", rows: [["日期", "部门", "费用类型", "报销人", "金额"], ...body], widths: [12, 10, 12, 10, 10], dateCols: [1] },
  ]);
}

// E05: a roster to fill from a payroll file by employee id. Two people are missing from the payroll, and one
// id appears in it twice, so the match has something to report.
{
  const rand = rng(31);
  const depts = ["市场部", "销售部", "研发部", "行政部", "财务部"];
  const names = ["林悦", "郑凯", "何静", "马超", "罗欣", "高阳", "宋佳", "梁博", "谢宇", "韩雪", "唐莉", "冯涛", "曹颖", "邓辉", "彭程", "蒋薇", "沈毅", "余乐", "潘婷", "杜鹏", "戴琳", "夏天", "钟灵", "汪洋"];
  const roster: Cell[][] = [["工号", "姓名", "部门", "基本工资"]];
  const pay: Cell[][] = [["工号", "姓名", "基本工资", "入职日期"]];
  names.forEach((name, i) => {
    const id = `E${String(1001 + i)}`;
    roster.push([id, name, pick(rand, depts), null]);
    const salary = 6000 + Math.floor(rand() * 24) * 500;
    if (i !== 7 && i !== 19) pay.push([id, name, salary, new Date(Date.UTC(2019 + Math.floor(rand() * 7), Math.floor(rand() * 12), 1 + Math.floor(rand() * 27)))]);
    if (i === 12) pay.push([id, name, salary + 1000, new Date(Date.UTC(2026, 2, 1))]);
  });
  // The payroll comes from another system in its own order.
  const [head, ...rest] = pay;
  rest.sort((a, b) => String(a[1]).localeCompare(String(b[1]), "zh"));
  const d = dir("e05-lookup");
  await writeXlsx(path.join(d, "员工花名册.xlsx"), [{ name: "花名册", rows: roster, widths: [10, 10, 10, 12] }]);
  await writeXlsx(path.join(d, "工资表.xlsx"), [{ name: "工资", rows: [head!, ...rest], widths: [10, 10, 12, 12], dateCols: [4] }]);
}

// E06: one file per month, same columns, to merge and then split by region.
{
  const rand = rng(47);
  const regions = ["华东", "华南", "华北", "西南"];
  const products: [string, number][] = [["智能台灯", 199], ["无线耳机", 299], ["便携音箱", 159], ["移动电源", 99]];
  const d = dir("e06-merge-split");
  for (let m = 0; m < 12; m++) {
    const body: Cell[][] = [];
    for (let i = 0; i < 14; i++) {
      const [product, price] = pick(rand, products);
      const qty = 5 + Math.floor(rand() * 60);
      body.push([new Date(Date.UTC(2026, m, 1 + Math.floor(rand() * 27))), pick(rand, regions), product, qty, qty * price]);
    }
    body.sort((a, b) => (a[0] as Date).getTime() - (b[0] as Date).getTime());
    await writeXlsx(path.join(d, `2026年${String(m + 1).padStart(2, "0")}月销售.xlsx`), [
      { name: "销售", rows: [["日期", "区域", "产品", "销量", "金额"], ...body], widths: [12, 8, 12, 8, 10], dateCols: [1] },
    ]);
  }
}

// E07: sales results needing a tiered commission, plus a targets sheet to fill from with selections.
{
  const rand = rng(59);
  const people: [string, string][] = [["王磊", "华东"], ["李娜", "华东"], ["陈晨", "华南"], ["刘洋", "华南"], ["赵敏", "华北"], ["孙浩", "华北"], ["周杰", "西南"], ["吴倩", "西南"], ["郑凯", "华东"], ["何静", "华南"], ["马超", "华北"], ["罗欣", "西南"]];
  const results: Cell[][] = [["销售员", "区域", "销售额", "提成", "年度目标"]];
  const targets: Cell[][] = [["销售员", "年度目标"]];
  for (const [name, region] of people) {
    results.push([name, region, 40000 + Math.floor(rand() * 90) * 5000, null, null]);
    targets.push([name, 150000 + Math.floor(rand() * 8) * 50000]);
  }
  await writeXlsx(path.join(dir("e07-formula"), "销售业绩.xlsx"), [
    { name: "业绩", rows: results, widths: [10, 8, 12, 12, 12] },
    { name: "年度目标", rows: targets, widths: [10, 12] },
  ]);
}

// E09: a plan with wordy prose, a typo or two and a table, to polish, shorten and translate.
{
  const plan = `为了配合公司下半年的市场推广计划，进一步的提升品牌在行业内的知名度和影响力，经过管理层的讨论研究决定，公司将会在七月中旬举办一场智能家居新品发布会。本方案对发布会的目标、日程安排以及各部门分工做出说明。

## 一、活动目标

本次发布会主要是想要达到以下几个方面的目标：第一个方面是集中的展示我们公司今年研发的三款新产品，让渠道商和媒体能够对产品有一个比较直观的了解；第二个方面是希望能够借这个机会和重点渠道商签定下半年的合作意向；第三个方面是通过媒体的报道来扩大品牌的声量。

## 二、日程安排

| 时间 | 环节 | 负责人 |
| --- | --- | --- |
| 13:30 - 14:00 | 来宾签到 | 行政部 唐莉 |
| 14:00 - 14:20 | 开场致辞 | 总经理 |
| 14:20 - 15:30 | 新品演示 | 研发部 梁博 |
| 15:30 - 16:20 | 渠道政策说明 | 销售部 马超 |
| 16:20 - 17:00 | 媒体问答与自由交流 | 市场部 林悦 |

## 三、部门分工

市场部负责整体策划和媒体邀约的工作，研发部负责产品演示的相关准备工作，销售部负责渠道商的邀请与接待工作。行政部负责场地的布置、物料的采购以及当天的后勤保障工作。各个部门请在 7 月 1 日之前把详细的执行方案提交给到项目组。

## 四、注意事项

1. 所有对外的宣传资料必需经过市场部审核以后才能够发布。
2. 演示设备请提前一天完成调式，避免现场出现问题。
3. 如果有任何的疑问，请及时的与项目组进行联系。
`;
  await createDocx({ title: "智能家居新品发布会方案", markdown: plan, outPath: path.join(dir("e09-word"), "新品发布会方案.docx") });
}

console.log(`tutorial samples written to ${out}`);
