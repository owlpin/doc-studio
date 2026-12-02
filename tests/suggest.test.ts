import { describe, expect, it } from "vitest";
import type { Cell, SheetGrid } from "../agent/lib/formats/excel/read";
import { suggestQuestions } from "../agent/lib/suggest";

const grid = (rows: Cell[][]): SheetGrid => ({
  name: "S",
  hidden: false,
  rows,
  rowCount: rows.length,
  colCount: Math.max(...rows.map((r) => r.length)),
  merges: [],
  formulaCount: 0,
  referencedSheets: [],
});

const depts = ["销售", "技术", "行政"];
const salary = grid([
  ["工号", "姓名", "部门", "入职日期", "工资"],
  ...Array.from({ length: 30 }, (_, i): Cell[] => [1000 + i, `员工${i}`, depts[i % 3]!, `2025-${String((i % 9) + 1).padStart(2, "0")}-01`, 5000 + i * 100]),
]);

describe("suggestQuestions", () => {
  it("builds questions from the table's own columns", () => {
    expect(suggestQuestions(salary)).toEqual([
      "按「部门」统计「工资」合计，做成图表",
      "按月统计「工资」的变化趋势",
      "「工资」最高的 10 个「姓名」是哪些",
      "这个表格有哪些数据？帮我概括一下",
    ]);
  });

  it("skips ID-like number columns and title rows", () => {
    const g = grid([["2026 年报名表"], ["学号", "班级", "性别"], ...Array.from({ length: 10 }, (_, i): Cell[] => [2000 + i, `${(i % 2) + 1}班`, i % 3 ? "男" : "女"])]);
    expect(suggestQuestions(g)[0]).toBe("每个「班级」各有多少条记录");
  });

  it("offers a clean-up when the data has gaps", () => {
    const rows = salary.rows.map((r, i) => (i === 3 ? [r[0]!, r[1]!, null, r[3]!, r[4]!] : r));
    expect(suggestQuestions(grid(rows))).toContain("检查数据里的空白、重复和格式问题");
  });

  it("returns nothing for an empty or headerless sheet", () => {
    expect(suggestQuestions(grid([[null]]))).toEqual([]);
    expect(suggestQuestions(grid([["只有表头"]]))).toEqual([]);
  });
});
