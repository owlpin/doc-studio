import { describe, expect, it } from "vitest";
import { fillSeries } from "../app/components/preview/fillSeries";
import type { Cell } from "../app/lib/bridge";

/** Values at positions `ks` of the series continuing `src` (null: copied). */
const at = (src: Cell[], ks: number[]) => {
  const s = fillSeries(src);
  return s ? ks.map(s) : null;
};

describe("fillSeries", () => {
  it("continues the linear trend of two or more numbers, forwards and backwards", () => {
    expect(at([1, 2], [2, 3, 4])).toEqual([3, 4, 5]);
    expect(at([10, 8], [2, 3, -1])).toEqual([6, 4, 12]);
    expect(at([0.1, 0.2], [2, 3])).toEqual([0.3, 0.4]);
    // Not evenly spaced: the best-fit line, as Excel does.
    expect(at([1, 2, 4], [3])).toEqual([5.33333333333333]);
  });

  it("copies a single number, plain text, booleans, blanks and mixed kinds", () => {
    expect(fillSeries([5])).toBeNull();
    expect(fillSeries(["北京"])).toBeNull();
    expect(fillSeries([true, false])).toBeNull();
    expect(fillSeries([1, null])).toBeNull();
    expect(fillSeries([1, "a"])).toBeNull();
  });

  it("counts dates on by day, or keeps their step in days or months", () => {
    expect(at(["2026-12-30"], [1, 2, 3])).toEqual(["2026-12-31", "2027-01-01", "2027-01-02"]);
    expect(at(["2026-01-01", "2026-01-08"], [2])).toEqual(["2026-01-15"]);
    expect(at(["2026-01-31", "2026-02-28"], [2])).toEqual(["2026-03-28"]); // 27 days apart, not a month
    expect(at(["2026-01-15", "2026-02-15"], [2, 3, -1])).toEqual(["2026-03-15", "2026-04-15", "2025-12-15"]);
    expect(at(["2026-01-31", "2026-03-31"], [2])).toEqual(["2026-05-31"]);
    expect(at(["2025-12-31", "2026-01-31"], [2])).toEqual(["2026-02-28"]); // no 02-31: the last day
  });

  it("counts on the number at the end of text, keeping leading zeros", () => {
    expect(at(["第1组"], [1, 2])).toEqual(["第2组", "第3组"]);
    expect(at(["A-001"], [1, 9])).toEqual(["A-002", "A-010"]);
    expect(at(["项目2", "项目4"], [2])).toEqual(["项目6"]);
    expect(at(["2026年"], [1])).toEqual(["2027年"]);
    expect(fillSeries(["项目1", "任务2"])).toBeNull();
  });

  it("goes around weekday and month lists", () => {
    expect(at(["周六"], [1, 2])).toEqual(["周日", "周一"]);
    expect(at(["星期一", "星期三"], [2, 3])).toEqual(["星期五", "星期日"]);
    expect(at(["十一月"], [1, 2])).toEqual(["十二月", "一月"]);
    expect(at(["Jan"], [-1])).toEqual(["Dec"]);
  });
});
