import { describe, expect, it } from "vitest";
import { matches, replaced } from "../agent/lib/drafts/find";

describe("find / replace rules", () => {
  it("matches anywhere, case-insensitively, unless asked otherwise", () => {
    expect(matches("Apple pie", "apple")).toBe(true);
    expect(matches("Apple pie", "apple", { matchCase: true })).toBe(false);
    expect(matches("Apple pie", "apple", { whole: true })).toBe(false);
    expect(matches("apple", "APPLE", { whole: true })).toBe(true);
    expect(matches(1200, "20")).toBe(true);
    expect(matches(null, "")).toBe(false);
    expect(matches("a.b", ".")).toBe(true);
    expect(matches("ab", ".")).toBe(false);
  });

  it("replaces every occurrence in a value; numbers stay numbers when they still read as one", () => {
    expect(replaced("北京 北京路", "北京", "上海")).toBe("上海 上海路");
    expect(replaced(1200, "2", "3")).toBe(1300);
    expect(replaced(1200, "2", "x")).toBe("1x00");
    expect(replaced("abc", "abc", "")).toBeNull();
    expect(replaced("abc", "x", "y")).toBeUndefined();
    expect(replaced("$1", "$1", "$&")).toBe("$&");
  });
});
