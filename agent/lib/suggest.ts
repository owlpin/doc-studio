/**
 * Questions to offer on an empty chat, made from the sheet's own columns ("按「部门」统计「工资」合计")
 * so a beginner sees what they could ask about *this* table. Pure and model-free: column types and
 * value spread decide, header names break ties.
 */
import type { SheetGrid } from "./formats/excel/read";
import { profileTable, tableFromGrid, type ColumnProfile } from "./formats/excel/table";

/** Rows profiled: enough to tell column kinds apart without scanning a huge sheet. */
const SAMPLE_ROWS = 5000;

const ID_NAME = /编号|序号|^id$|id$|代码|号码|电话|手机|工号|学号|身份证|证件|邮编|账号|卡号|年份|^年$|^月$|^日$|排名|名次|^no\.?$/i;
const MEASURE_NAME = /金额|销售|收入|营收|工资|薪|奖金|成本|费用|支出|利润|总价|价格|单价|数量|销量|件数|分数|成绩|得分|合计|总额|余额|预算/;
const CATEGORY_NAME = /部门|地区|区域|大区|省|市|城市|类别|分类|类型|品类|渠道|状态|班级|性别|级别|岗位|职位|门店|团队|小组|来源|等级/;
const ENTITY_NAME = /姓名|名字|名称|客户|产品|员工|学生|商品|项目|公司|门店/;

/** `列B`: a column without a header (tableFromGrid's placeholder). */
const unnamed = (p: ColumnProfile) => p.name === `列${p.letter}`;
const pick = (cols: ColumnProfile[], preferred: RegExp) => cols.find((c) => preferred.test(c.name)) ?? cols[0];

export function suggestQuestions(grid: SheetGrid): string[] {
  const sample = { ...grid, rows: grid.rows.slice(0, SAMPLE_ROWS) };
  const table = tableFromGrid(sample);
  const rows = table.rows.filter((r) => r.some((v) => v !== null && v !== ""));
  if (rows.length < 2) return [];
  const profiles = profileTable({ ...table, rows }).filter((p) => !unnamed(p) && p.type !== "empty");
  if (!profiles.length) return [];
  const filled = (p: ColumnProfile) => rows.length - p.nullCount;

  const measures = profiles.filter((p) => p.type === "number" && p.distinct > 1 && !ID_NAME.test(p.name));
  const categories = profiles.filter(
    (p) => (p.type === "string" || p.type === "mixed") && p.distinct >= 2 && p.distinct <= 30 && p.distinct <= filled(p) * 0.6 && !ID_NAME.test(p.name),
  );
  const entities = profiles.filter((p) => p.type === "string" && p.distinct >= filled(p) * 0.8 && filled(p) >= 3 && !ID_NAME.test(p.name));
  const dates = profiles.filter((p) => p.type === "date" && p.distinct > 1);

  const measure = pick(measures, MEASURE_NAME);
  const category = pick(categories, CATEGORY_NAME);
  const entity = pick(entities, ENTITY_NAME);
  const date = dates[0];

  const out: string[] = [];
  if (category && measure) out.push(`按「${category.name}」统计「${measure.name}」合计，做成图表`);
  if (date && measure) {
    // A span of a couple of months or more reads best by month; shorter, by day.
    const days = (Date.parse(String(date.max)) - Date.parse(String(date.min))) / 86_400_000;
    out.push(`按${days > 60 ? "月" : "天"}统计「${measure.name}」的变化趋势`);
  }
  if (entity && measure) out.push(`「${measure.name}」最高的 10 个「${entity.name}」是哪些`);
  else if (category && !measure) out.push(`每个「${category.name}」各有多少条记录`);
  // Blanks in a column that is mostly filled, or numbers mixed with text: worth a clean-up.
  const messy = profiles.some((p) => p.type === "mixed" || (p.nullCount > 0 && p.nullCount < rows.length * 0.5));
  if (messy) out.push("检查数据里的空白、重复和格式问题");
  out.push("这个表格有哪些数据？帮我概括一下");
  return out.slice(0, 4);
}
