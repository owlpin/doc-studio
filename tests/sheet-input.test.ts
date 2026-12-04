import { describe, expect, it, vi } from "vitest";

// The bridge reads `window` (the Electron preload) when loaded.
vi.mock("@/lib/bridge", () => ({ bridge: null }));

import { parseInput, sameInput } from "../app/components/preview/sheetShared";

describe("sameInput", () => {
  it("treats re-entering a formula cell's own formula as no change (its value is the computed result)", () => {
    expect(sameInput({ v: 42, f: "SUM(A1:A3)" }, parseInput("=SUM(A1:A3)"))).toBe(true);
  });

  it("sees a changed formula, a formula replaced by a value and a value replaced by a formula", () => {
    expect(sameInput({ v: 42, f: "SUM(A1:A3)" }, parseInput("=SUM(A1:A4)"))).toBe(false);
    expect(sameInput({ v: 42, f: "SUM(A1:A3)" }, parseInput("42"))).toBe(false);
    expect(sameInput({ v: 42 }, parseInput("=42"))).toBe(false);
  });

  it("compares plain values", () => {
    expect(sameInput({ v: 1234 }, parseInput("1,234"))).toBe(true);
    expect(sameInput({ v: "a" }, parseInput("a"))).toBe(true);
    expect(sameInput({ v: null }, parseInput(""))).toBe(true);
    expect(sameInput({ v: "a" }, parseInput("b"))).toBe(false);
  });
});
