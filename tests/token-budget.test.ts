import { describe, expect, it } from "vitest";
import { MODEL_TABLE_CHARS, rowsWithinBudget, toMarkdownTable } from "../agent/lib/excel-context";

describe("rowsWithinBudget", () => {
  const cols = ["A", "B", "C"];
  const wide = Array.from({ length: 500 }, (_, i) => [i, "x".repeat(100), "y".repeat(100)]);

  it("keeps every row of a small table", () => {
    expect(rowsWithinBudget(cols, wide.slice(0, 5))).toBe(5);
  });

  it("cuts a large table so the rendered text stays within the budget", () => {
    const n = rowsWithinBudget(cols, wide);
    expect(n).toBeLessThan(wide.length);
    expect(toMarkdownTable(cols, wide.slice(0, n)).length).toBeLessThanOrEqual(MODEL_TABLE_CHARS);
    expect(toMarkdownTable(cols, wide.slice(0, n + 1)).length).toBeGreaterThan(MODEL_TABLE_CHARS);
  });

  it("always keeps at least one row", () => {
    expect(rowsWithinBudget(["A"], [["z".repeat(20_000)]])).toBe(1);
  });
});
