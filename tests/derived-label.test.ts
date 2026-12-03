import { describe, expect, it } from "vitest";
import { compareParent, derivedTime, shortDerivedName, splitNameTail, stripKindPrefix } from "../app/lib/derived-label";

describe("shortDerivedName", () => {
  it("keeps only what differs from the original", () => {
    expect(shortDerivedName("20241101_导出_王萌_5（含报告工作表）.xlsx", "20241101_导出_王萌_5.xlsx")).toBe("含报告工作表");
    expect(shortDerivedName("sales-按地区拆分.xlsx", "sales.csv")).toBe("按地区拆分");
    expect(shortDerivedName("sales (副本).xlsx", "sales.xlsx")).toBe("副本");
  });
  it("keeps the full name when nothing is shared or nothing would be left", () => {
    expect(shortDerivedName("奥利司他胶囊分析报告.docx", "20241101_导出.xlsx")).toBe("奥利司他胶囊分析报告.docx");
    expect(shortDerivedName("sales.docx", "sales.xlsx")).toBe("sales.docx");
  });
});

describe("stripKindPrefix", () => {
  it("drops a leading repeat of the tag", () => {
    expect(stripKindPrefix("报告：奥利司他胶囊出库", "报告")).toBe("奥利司他胶囊出库");
    expect(stripKindPrefix("追加报告工作表：奥利司他", "报告")).toBe("追加报告工作表：奥利司他");
    expect(stripKindPrefix("报告：", "报告")).toBe("报告：");
  });
});

describe("derivedTime", () => {
  const now = new Date(2026, 11, 3, 18, 0);
  it("reads as today, a day this year, or a date", () => {
    expect(derivedTime(new Date(2026, 11, 3, 9, 5).toISOString(), now)).toBe("今天 09:05");
    expect(derivedTime(new Date(2026, 10, 30, 14, 32).toISOString(), now)).toBe("11月30日 14:32");
    expect(derivedTime(new Date(2025, 0, 2).toISOString(), now)).toBe("2025年1月2日");
    expect(derivedTime(undefined, now)).toBe("");
  });
});

describe("splitNameTail", () => {
  it("keeps a bracketed suffix and the extension, or the last characters", () => {
    expect(splitNameTail("WL4AnS7O0RpEJNI6PAI0i_lE5XkT（客户端编辑）.xlsx")).toEqual(["WL4AnS7O0RpEJNI6PAI0i_lE5XkT", "（客户端编辑）.xlsx"]);
    expect(splitNameTail("owlpin-credits-catfk-10-20-20261007.csv")).toEqual(["owlpin-credits-catfk-10-20-2026", "1007.csv"]);
    expect(splitNameTail("短名字.xlsx")).toEqual(["短名字.xlsx", ""]);
    expect(splitNameTail("没有扩展名的一个很长很长很长的名字")).toEqual(["没有扩展名的一个很长很长很长的名字", ""]);
  });
});

describe("compareParent", () => {
  const src = { id: "src", format: "excel" };
  const docs = [src, { id: "doc", format: "word" }];
  const derived = (tool: string, format = "excel", parentIds = ["src"]) => ({ id: "d", format, source: { kind: "derived", tool, parentIds } });

  it("a new file the AI made has nothing to compare with its source", () => {
    for (const tool of ["excel_write", "excel_create", "excel_chart", "report_generate"]) expect(compareParent(derived(tool), docs)).toBeUndefined();
    expect(compareParent(derived("word_create", "word", ["doc"]), docs)).toBeUndefined();
  });
  it("another version of the source compares with it", () => {
    for (const tool of ["draft", "version", "copy", "client"]) expect(compareParent(derived(tool), docs)).toBe("src");
  });
  it("only with a source of the same format still in the list", () => {
    expect(compareParent(derived("draft", "word"), docs)).toBeUndefined();
    expect(compareParent(derived("draft", "excel", ["gone"]), docs)).toBeUndefined();
    expect(compareParent({ id: "i", format: "excel", source: { kind: "import" } }, docs)).toBeUndefined();
  });
});
