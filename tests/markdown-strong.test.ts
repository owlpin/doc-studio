// @vitest-environment jsdom
import { describe, expect, it } from "vitest";
import { renderMarkdown } from "../app/lib/sanitize-markdown";

describe("bold next to full-width punctuation", () => {
  it("renders **…** that marked 4 leaves as asterisks", () => {
    expect(renderMarkdown("完成率 **86.7%**（`销售目标!E9`）")).toContain("<strong>86.7%</strong>（<code>销售目标!E9</code>）");
    expect(renderMarkdown("是 **264.7%**，好")).toContain("<strong>264.7%</strong>，好");
    expect(renderMarkdown("完成率**86.7%**（x）")).toContain("<strong>86.7%</strong>");
  });
  it("keeps the usual cases", () => {
    expect(renderMarkdown("**孙浩**（华北）")).toContain("<strong>孙浩</strong>（华北）");
    expect(renderMarkdown("a **b *c* d** e")).toContain("<strong>b <em>c</em> d</strong>");
    expect(renderMarkdown("`a **b** c`")).toContain("<code>a **b** c</code>");
    expect(renderMarkdown("2 ** 3 ** 4")).not.toContain("<strong>");
  });
});
