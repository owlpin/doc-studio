import { describe, expect, it } from "vitest";
import { wrapLines } from "../app/components/preview/cellText";

// One unit per character.
const measure = (s: string) => s.length;

describe("wrapLines", () => {
  it("breaks CJK text anywhere and keeps words whole", () => {
    expect(wrapLines("一二三四五六七", 3, measure)).toEqual(["一二三", "四五六", "七"]);
    expect(wrapLines("hello big world", 9, measure)).toEqual(["hello big", "world"]);
    expect(wrapLines("hello world", 7, measure)).toEqual(["hello", "world"]);
  });
  it("keeps line breaks and splits a word longer than the line", () => {
    expect(wrapLines("ab\ncd", 10, measure)).toEqual(["ab", "cd"]);
    expect(wrapLines("abcdefg", 3, measure)).toEqual(["abc", "def", "g"]);
  });
});
