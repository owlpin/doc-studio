import { describe, expect, it } from "vitest";
import { docToken, fileToken, FILE_TOKEN_PATTERN, groupDocs, insertMention, mentionQuery, resolveMentions, resolveTypedTokens, splitMentions, startMention } from "../app/lib/mentions";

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

  it("resolves mentions: longest name, picked id for duplicate names, names with spaces, no duplicates", () => {
    const text = "把 @销售（编辑）.xlsx 和 @销售.xlsx 合并，参考 @季度 报告.docx，再看 @销售.xlsx";
    expect(resolveMentions(text, docs).map((r) => r.docId)).toEqual(["d_b", "d_d", "d_c"]);
    expect(resolveMentions(text, docs, new Map([["销售.xlsx", "d_a"]])).map((r) => r.docId)).toEqual(["d_b", "d_a", "d_c"]);
    expect(resolveMentions("没有引用 @不存在.xlsx", docs)).toEqual([]);
    expect(resolveMentions("邮箱 a@销售.xlsx", docs)).toEqual([]);
    const ext = { id: "d_e", name: "外部.csv", format: "excel", external: true };
    expect(resolveMentions("对照 @外部.csv", [...docs, ext])).toEqual([{ docId: "d_e", name: "外部.csv", format: "excel", external: true }]);
  });

  it("groups picker rows by original, versions indented", () => {
    const tree = [
      { id: "d_1", rootId: "d_1", name: "销售.xlsx", format: "excel", createdAt: "2026-01-01" },
      { id: "d_2", rootId: "d_1", name: "销售（清洗）.xlsx", format: "excel", createdAt: "2026-01-02" },
      { id: "d_3", rootId: "d_3", name: "报告.docx", format: "word", createdAt: "2026-01-03" },
      { id: "d_4", rootId: "d_1", name: "汇总.xlsx", format: "excel", createdAt: "2026-01-04" },
    ];
    const rows = (q: string, active?: string) => groupDocs(tree, q, active).map((r) => `${r.child ? "  " : ""}${r.doc.id}`);
    // Derived files are always listed under their original; the open document's group comes first.
    expect(rows("")).toEqual(["d_3", "d_1", "  d_2", "  d_4"]);
    expect(rows("", "d_4")).toEqual(["d_1", "  d_2", "  d_4", "d_3"]);
    // A matching version brings its original along.
    expect(rows("汇总")).toEqual(["d_1", "  d_4"]);
    expect(rows("报告")).toEqual(["d_3"]);
  });

  it("recognises file tokens by their absolute path", () => {
    const text = `对照 ${fileToken("/Users/me/销售 2026.xlsx")} 和 ${fileToken("C:\\data\\a.csv")}，看 [汇总!A1:B2]`;
    expect([...text.matchAll(FILE_TOKEN_PATTERN)].map((m) => m[0])).toEqual(["[/Users/me/销售 2026.xlsx]", "[C:\\data\\a.csv]"]);
    // Workspace documents by name; selection tokens are not file tokens.
    expect([..."看 [季度 报告.docx] 与 [考勤.xlsx 汇总!A7:B10]".matchAll(FILE_TOKEN_PATTERN)].map((m) => m[0])).toEqual(["[季度 报告.docx]"]);
    expect(docToken({ name: "a.csv", external: true, source: { kind: "import", originalPath: "/x/a.csv" } })).toBe("[/x/a.csv]");
    expect(docToken({ name: "a.csv", source: { kind: "import", originalPath: "/x/a.csv" } })).toBe("[a.csv]");
  });

  it("splits text for rendering", () => {
    expect(splitMentions("看 @销售.xlsx 的数据", docs)).toEqual([
      { text: "看 " },
      { doc: docs[3], text: "@销售.xlsx" },
      { text: " 的数据" },
    ]);
  });
});

describe("resolveTypedTokens", () => {
  it("sends a typed [文件名] naming a document as a reference, the newest of the same name", () => {
    const docs = [
      { id: "d_a", name: "销售.xlsx", format: "excel", createdAt: "2026-01-01" },
      { id: "d_b", name: "销售.xlsx", format: "excel", createdAt: "2026-02-01" },
      { id: "d_c", name: "通知.docx", format: "word" },
      { id: "d_x", name: "外部.csv", format: "excel", external: true },
    ];
    const refs = resolveTypedTokens("[通知.docx] 和 [销售.xlsx] 对一下，[不存在.xlsx] [外部.csv]", docs);
    expect(refs.map((r) => [r.docId, r.token])).toEqual([
      ["d_c", "[通知.docx]"],
      ["d_b", "[销售.xlsx]"],
    ]);
  });
});
