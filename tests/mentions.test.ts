import { describe, expect, it } from "vitest";
import { filterDocs, insertMention, mentionQuery, resolveMentions, splitMentions, startMention } from "../app/lib/mentions";

const docs = [
  { id: "d_a", name: "销售.xlsx", format: "excel", createdAt: "2026-01-01" },
  { id: "d_b", name: "销售（编辑）.xlsx", format: "excel", createdAt: "2026-01-02" },
  { id: "d_c", name: "季度 报告.docx", format: "word", createdAt: "2026-01-03" },
  { id: "d_d", name: "销售.xlsx", format: "excel", createdAt: "2026-01-04" },
];

describe("mentions", () => {
  it("detects the @query being typed", () => {
    expect(mentionQuery("@销", 2)).toEqual({ start: 0, query: "销" });
    expect(mentionQuery("合并 @销售", 6)).toEqual({ start: 3, query: "销售" });
    expect(mentionQuery("a@b.com", 7)).toBeNull(); // e-mail
    expect(mentionQuery("@销售 和", 6)).toBeNull(); // whitespace ends it
    expect(mentionQuery("@", 1)).toEqual({ start: 0, query: "" });
  });

  it("inserts a mention and puts the caret after it", () => {
    expect(insertMention("合并 @销 吧", 3, 5, "销售.xlsx")).toEqual({ text: "合并 @销售.xlsx 吧", caret: 12 });
    expect(startMention("合并", 2)).toEqual({ text: "合并 @", caret: 4 });
    expect(startMention("", 0)).toEqual({ text: "@", caret: 1 });
  });

  it("filters by name: active first, then prefix matches, then newest", () => {
    expect(filterDocs(docs, "销售").map((d) => d.id)).toEqual(["d_d", "d_b", "d_a"]);
    expect(filterDocs(docs, "", "d_c")[0]!.id).toBe("d_c");
    expect(filterDocs(docs, "XLSX").length).toBe(3);
  });

  it("resolves mentions: longest name, picked id for duplicate names, names with spaces, no duplicates", () => {
    const text = "把 @销售（编辑）.xlsx 和 @销售.xlsx 合并，参考 @季度 报告.docx，再看 @销售.xlsx";
    expect(resolveMentions(text, docs).map((r) => r.docId)).toEqual(["d_b", "d_d", "d_c"]);
    expect(resolveMentions(text, docs, new Map([["销售.xlsx", "d_a"]])).map((r) => r.docId)).toEqual(["d_b", "d_a", "d_c"]);
    expect(resolveMentions("没有引用 @不存在.xlsx", docs)).toEqual([]);
    expect(resolveMentions("邮箱 a@销售.xlsx", docs)).toEqual([]);
  });

  it("splits text for rendering", () => {
    expect(splitMentions("看 @销售.xlsx 的数据", docs)).toEqual([
      { text: "看 " },
      { doc: docs[3], text: "@销售.xlsx" },
      { text: " 的数据" },
    ]);
  });
});
