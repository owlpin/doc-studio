import { describe, expect, it } from "vitest";
import { evaluateFormula, OutOfBudget, Unsupported, type Workbook } from "../agent/lib/formats/excel/formula-eval";
import { applyOps, initialState } from "../agent/lib/drafts/engine";
import type { Cell } from "../agent/lib/formats/excel/read";

/** A workbook of plain values: { 明细: [[...row1], [...row2]] } */
function book(sheets: Record<string, Cell[][]>): Workbook {
  const find = (n: string) => Object.keys(sheets).find((k) => k.toLowerCase() === n.toLowerCase());
  return {
    hasSheet: (n) => find(n) !== undefined,
    rowCount: (n) => sheets[find(n)!]!.length,
    value: (n, r, c) => sheets[find(n)!]![r]?.[c] ?? null,
  };
}

const data = book({
  明细: [
    ["部门", "姓名", "工资", "日期"],
    ["销售", "张三", 5000, "2025-01-03"],
    ["销售", "李四", 6000, "2025-02-10"],
    ["技术", "王五", 8000, "2025-02-20"],
    ["技术", "赵六", null, "2025-03-01"],
  ],
  "一季度 汇总": [["技术", 2]],
});
const ev = (f: string, row = 0) => evaluateFormula(f, data, "明细", row, { left: 1e6 });

describe("evaluateFormula", () => {
  it("reads times shown as 08:30 as fractions of a day, and computed columns subtract dates", async () => {
    const times = book({ S: [["上班", "下班"], ["08:30", "17:45"], ["09:00", "18:00"]] });
    const t = (f: string) => evaluateFormula(f, times, "S", 1, { left: 1e6 }) as number;
    expect(t("(B2-A2)*24")).toBeCloseTo(9.25);
    expect(t("SUM(A2:A3)*24")).toBeCloseTo(17.5);
    const { compileExpr } = await import("../agent/lib/formats/excel/expr");
    expect(compileExpr("[结束]-[开始]").evaluate((n) => (n === "结束" ? "2025-03-10" : "2025-03-01"))).toBe(9);
  });

  it("does arithmetic with Excel precedence and coercion", () => {
    expect(ev("1+2*3")).toBe(7);
    expect(ev("-2^2")).toBe(4);
    expect(ev("0.1+0.2")).toBe(0.3);
    expect(ev('"1,200"*2')).toBe(2400);
    expect(ev("50%*C2")).toBe(2500);
    expect(ev("C2/0")).toBe("#DIV/0!");
    expect(ev('"a"+1')).toBe("#VALUE!");
    expect(ev("C5")).toBe(0);
    expect(ev('B2&"-"&C2')).toBe("张三-5000");
  });

  it("aggregates ranges, skipping text and blanks", () => {
    expect(ev("SUM(C2:C5)")).toBe(19000);
    expect(ev("SUM(C:C)")).toBe(19000);
    expect(ev("AVERAGE(C2:C5)")).toBeCloseTo(6333.33333, 4);
    expect(ev("COUNT(C2:C5)")).toBe(3);
    expect(ev("COUNTA(B:B)")).toBe(5);
    expect(ev("MAX(C2:C5)-MIN(C2:C5)")).toBe(3000);
    expect(ev("ROUND(AVERAGE(C2:C5),1)")).toBe(6333.3);
    expect(ev("RANK(C3,C2:C5)")).toBe(2);
  });

  it("handles conditional aggregation with criteria and wildcards", () => {
    expect(ev('SUMIF(A2:A5,"销售",C2:C5)')).toBe(11000);
    expect(ev('SUMIFS(C2:C5,A2:A5,"技术")')).toBe(8000);
    expect(ev('COUNTIF(C2:C5,">5000")')).toBe(2);
    expect(ev('COUNTIFS(A2:A5,"销*",C2:C5,">=6000")')).toBe(1);
    expect(ev('COUNTIF(B2:B5,"<>")')).toBe(4);
    expect(ev('AVERAGEIFS(C:C,A:A,"销售")')).toBe(5500);
    expect(ev('COUNTIFS(D2:D5,">=2025-02-01")')).toBe(3);
  });

  it("looks values up", () => {
    expect(ev('VLOOKUP("王五",B2:C5,2,FALSE)')).toBe(8000);
    expect(ev('VLOOKUP("无此人",B2:C5,2,0)')).toBe("#N/A");
    expect(ev('IFERROR(VLOOKUP("无此人",B2:C5,2,0),"未找到")')).toBe("未找到");
    expect(ev('INDEX(C2:C5,MATCH("李四",B2:B5,0))')).toBe(6000);
    expect(ev("VLOOKUP(A4,'一季度 汇总'!A1:B1,2,FALSE)")).toBe(2);
  });

  it("evaluates logic, text and date functions", () => {
    expect(ev('IF(C2>5500,"高","低")')).toBe("低");
    expect(ev("AND(C2>0,C3>0)")).toBe(true);
    expect(ev('LEFT("2025年报",4)&MID("abcdef",2,3)')).toBe("2025bcd");
    expect(ev('TRIM("  a   b ")')).toBe("a b");
    expect(ev("MONTH(D3)")).toBe(2);
    expect(ev("YEAR(D2)")).toBe(2025);
  });

  it("uses implicit intersection for a whole-column reference in a scalar spot", () => {
    expect(ev("C:C*2", 2)).toBe(12000);
  });

  it("refuses what it doesn't model", () => {
    expect(() => ev('TEXT(C2,"0.00")')).toThrow(Unsupported);
    expect(() => ev("销售额*2")).toThrow(Unsupported); // defined name
    expect(() => ev("SUM(不存在!A1:A3)")).toThrow(Unsupported);
  });
});

describe("draft recalculation", () => {
  const grid = (rows: Cell[][], formulas: (Record<number, string> | undefined)[] = []) =>
    initialState({
      definedNames: [],
      sheets: [{ name: "S", hidden: false, merges: [], formulaCount: formulas.filter(Boolean).length, referencedSheets: [], rowCount: rows.length, colCount: 3, rows, formulas }],
    });

  it("fills in formulas the agent writes, and refreshes them when inputs change", () => {
    const state = grid([
      ["单价", "数量", "金额"],
      [10, 2, null],
      [5, 4, null],
    ]);
    applyOps(state, [
      { kind: "setCells", sheet: "S", cells: [{ r: 1, c: 2, v: null, f: "A2*B2" }, { r: 2, c: 2, v: null, f: "A3*B3" }, { r: 3, c: 2, v: null, f: "SUM(C2:C3)" }] },
    ]);
    expect(state.sheets[0]!.rows.map((r) => r[2])).toEqual(["金额", 20, 20, 40]);
    applyOps(state, [{ kind: "setCells", sheet: "S", cells: [{ r: 1, c: 1, v: 3 }] }]);
    expect(state.sheets[0]!.rows.map((r) => r[2])).toEqual(["金额", 30, 20, 50]);
  });

  it("computes formulas saved without a result, keeps cached values and unsupported formulas", () => {
    const state = grid(
      [
        [1, 2, null],
        [1, 2, "07/01"],
        [1, 2, 99],
      ],
      [{ 2: "A1+B1" }, { 2: 'TEXT(A2,"00/00")' }, { 2: "A3+B3" }],
    );
    expect(state.sheets[0]!.rows.map((r) => r[2])).toEqual([3, "07/01", 99]);
  });

  it("leaves circular references alone", () => {
    const state = grid([[null, null, null]], [{ 0: "B1+1", 1: "A1+1" }]);
    expect(state.sheets[0]!.rows[0]).toEqual([null, null, null]);
  });
});

describe("evaluateFormula matches Excel on review findings", () => {
  it("treats date cells as numbers everywhere", () => {
    expect(ev("ISNUMBER(D2)")).toBe(true);
    expect(ev("ISTEXT(D2)")).toBe(false);
    expect(ev('IF(D2<45658,"逾期","正常")')).toBe("正常"); // 2025-01-03 is serial 45660
    expect(ev('IF(D2<45661,"逾期","正常")')).toBe("逾期");
    expect(ev("MAX(D2:D5)-MIN(D2:D5)")).toBe(57);
  });

  it("aligns whole columns on sheets of different lengths", () => {
    const wb = book({ 当前: [["x", 1], ["x", 2], ["y", 3], ["x", 4]], 明细: [[1], [0]] });
    expect(evaluateFormula('COUNTIFS(A:A,"x",明细!A:A,">0")', wb, "当前", 0, { left: 1e6 })).toBe(1);
    expect(evaluateFormula("SUMPRODUCT(B:B,明细!A:A)", wb, "当前", 0, { left: 1e6 })).toBe(1);
  });

  it("counts like Excel: COUNTA counts \"\", COUNTIF matches numbers stored as text", () => {
    const wb = book({ S: [["", 5], ["a", "5"], [null, 6]] });
    const at = (f: string) => evaluateFormula(f, wb, "S", 0, { left: 1e6 });
    expect(at("COUNTA(A1:A3)")).toBe(2);
    expect(at("COUNTIF(B1:B3,5)")).toBe(2);
    expect(at('COUNTIF(B1:B3,">4")')).toBe(2);
  });

  it("keeps INDEX's shape as written", () => {
    const wb = book({ S: [["h"], [10]] });
    expect(evaluateFormula("INDEX(A2:A100,2)", wb, "S", 0, { left: 1e6 })).toBe(0);
    expect(evaluateFormula("INDEX(A2:A100,1)", wb, "S", 0, { left: 1e6 })).toBe(10);
  });

  it("rejects out-of-range text arguments", () => {
    expect(ev('SUBSTITUTE("abc","b","x",0)')).toBe("#VALUE!");
    expect(ev('FIND("a","abc",0)')).toBe("#VALUE!");
    expect(ev('REPT("ab",100000)')).toBe("#VALUE!");
  });

  it("handles big ranges and missing arguments without crashing", () => {
    const big = book({ S: Array.from({ length: 200_000 }, (_, i) => [i]) });
    expect(evaluateFormula("MAX(A:A)", big, "S", 0, { left: 1e7 })).toBe(199_999);
    expect(() => evaluateFormula("MAX(A:A)", big, "S", 0, { left: 1000 })).toThrow(OutOfBudget);
    expect(() => ev("RANK(C2)")).toThrow(Unsupported);
    expect(() => ev("LARGE()")).toThrow(Unsupported);
  });
});

describe("draft recalculation keeps Excel's results", () => {
  const sheet = (rows: Cell[][], formulas: (Record<number, string> | undefined)[]) =>
    initialState({
      definedNames: [],
      sheets: [{ name: "S", hidden: false, merges: [], formulaCount: formulas.filter(Boolean).length, referencedSheets: [], rowCount: rows.length, colCount: 3, rows, formulas }],
    });

  it("updates a result that changes from text to a number", () => {
    const state = sheet([[150, "高", null]], [{ 1: 'IF(A1>100,"高",A1*0.1)' }]);
    applyOps(state, [{ kind: "setCells", sheet: "S", cells: [{ r: 0, c: 0, v: 50 }] }]);
    expect(state.sheets[0]!.rows[0]![1]).toBe(5);
  });

  it("leaves formulas the edit doesn't affect alone, even where the evaluator would disagree", () => {
    // B1's cached 999 stands in for a value Excel computed that this evaluator wouldn't reproduce.
    const state = sheet([[1, 999, 7], [2, 4, null]], [{ 1: "A1*2" }, { 1: "A2*2" }]);
    applyOps(state, [{ kind: "setCells", sheet: "S", cells: [{ r: 1, c: 0, v: 3 }] }]);
    expect(state.sheets[0]!.rows.map((r) => r[1])).toEqual([999, 6]);
  });

  it("follows chains of formulas", () => {
    const state = sheet([[1, 1, 2], [1, 2, 4]], [{ 1: "A1", 2: "B1*2" }, { 1: "B1+A2", 2: "B2*2" }]);
    applyOps(state, [{ kind: "setCells", sheet: "S", cells: [{ r: 0, c: 0, v: 10 }] }]);
    expect(state.sheets[0]!.rows).toEqual([[10, 10, 20], [1, 11, 22]]);
  });
});
