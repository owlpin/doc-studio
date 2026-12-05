import { describe, expect, it } from "vitest";
import { writtenTokens, insertToken, pinSelection, retoken, sentSelections, shortDocName, tokenAt, tokenDelete, tokenRangeAt, tokenSegments, tokenStep, TOKEN_PATTERN, toContextSelection } from "../app/lib/selections";

const doc = { id: "d_a", name: "销售.xlsx" };

describe("selections added to the conversation", () => {
  it("builds the agent reference and chip label", () => {
    const sheet = toContextSelection({ docId: "d_a", sheet: "Q1 数据", sel: { r0: 1, c0: 1, r1: 9, c1: 3 } }, doc);
    expect(sheet).toMatchObject({ key: "d_a|'Q1 数据'!B2:D10", format: "excel", ref: "'Q1 数据'!B2:D10", label: "'Q1 数据'!B2:D10", docName: "销售.xlsx" });
    const word = toContextSelection({ docId: "d_w", word: { from: "b3", to: "b5", text: "第一段\n第二段很长很长很长很长很长很长" } }, { id: "d_w", name: "合同.docx" });
    expect(word.format).toBe("word");
    expect(word.ref).toBe("b3–b5：「第一段 第二段很长很长很长很长很长很长」");
    expect(word.label).toBe("b3–b5 「第一段 第二段很长很长很长很长很…」");
    expect(word.title).toBe("第一段\n第二段很长很长很长很长很长很长");
  });

  it("writes a token per selection, naming the file unless it is the open one", () => {
    const a = toContextSelection({ docId: "d_a", sheet: "汇总", sel: { r0: 6, c0: 0, r1: 9, c1: 1 } }, doc);
    const b = toContextSelection({ docId: "d_b", sheet: "汇总", sel: { r0: 6, c0: 0, r1: 9, c1: 1 } }, { id: "d_b", name: "考勤.xlsx" });
    const w = toContextSelection({ docId: "d_w", word: { from: "b3", to: "b5", text: "甲方应当在合同签订后十日内付款" } }, { id: "d_w", name: "合同.docx" });
    let r = pinSelection([], a, "d_a");
    expect(r.token).toBe("[汇总!A7:B10]");
    r = pinSelection(r.pinned, a, "d_a");
    expect(r.pinned).toHaveLength(1);
    expect(r.token).toBe("[汇总!A7:B10]");
    r = pinSelection(r.pinned, b, "d_a");
    expect(r.token).toBe("[考勤.xlsx 汇总!A7:B10]");
    r = pinSelection(r.pinned, w, "d_w");
    expect(r.token).toBe("[b3–b5「甲方应当在合同签…」]");
    for (const p of r.pinned) expect(p.token.match(TOKEN_PATTERN)?.[0]).toBe(p.token);
  });

  it("shortens long file names, keeping the extension", () => {
    expect(shortDocName("陕西和泰惠健科技控股集团有限公司_月考勤统计_202610(1).xlsx")).toBe("陕西和泰惠健科技控股….xlsx");
    expect(shortDocName("考勤.xlsx")).toBe("考勤.xlsx");
    const long = toContextSelection({ docId: "d_l", sheet: "月考勤汇总", sel: { r0: 0, c0: 1, r1: 990, c1: 1 } }, { id: "d_l", name: "陕西和泰惠健科技控股集团有限公司_月考勤统计_202610(1).xlsx" });
    const t = pinSelection([], long, "d_other").token;
    expect(t).toBe("[陕西和泰惠健科技控股….xlsx 月考勤汇总!B1:B991]");
    expect(t.match(TOKEN_PATTERN)?.[0]).toBe(t);
  });

  it("rewrites the input's tokens when the open document changes", () => {
    const a = toContextSelection({ docId: "d_a", sheet: "S", sel: { r0: 0, c0: 0, r1: 1, c1: 1 } }, doc);
    const w = toContextSelection({ docId: "d_w", word: { from: "b2", to: "b3", text: "出库数据，涵盖全部仓库" } }, { id: "d_w", name: "报告.docx" });
    let pinned = pinSelection([], a, "d_a").pinned;
    pinned = pinSelection(pinned, w, "d_w").pinned;
    const text = "把 [S!A1:B2] 写进 [b2–b3「出库数据，涵盖全…」] 里";
    // Now in the Word document: the sheet's token gets its file name, the caret (at the end) moves along.
    const inWord = retoken(text, text.length, pinned, "d_w")!;
    expect(inWord.text).toBe("把 [销售.xlsx S!A1:B2] 写进 [b2–b3「出库数据，涵盖全…」] 里");
    expect(inWord.caret).toBe(inWord.text.length);
    expect(retoken(inWord.text, 0, inWord.pinned, "d_w")).toBeNull();
    // Back in the workbook: the other way round; a caret inside a renamed token lands after it.
    const back = retoken(inWord.text, 5, inWord.pinned, "d_a")!;
    expect(back.text).toBe("把 [S!A1:B2] 写进 [报告.docx b2–b3「出库数据，涵盖全…」] 里");
    expect(back.caret).toBe(11);
    // Neither open: both named.
    expect(retoken(back.text, 0, back.pinned, null)!.text).toBe("把 [销售.xlsx S!A1:B2] 写进 [报告.docx b2–b3「出库数据，涵盖全…」] 里");
  });

  it("keeps tokens unique when two files have the same range", () => {
    const a = toContextSelection({ docId: "d_a", sheet: "S", sel: { r0: 0, c0: 0, r1: 0, c1: 0 } }, { id: "d_a", name: "同名.xlsx" });
    const b = toContextSelection({ docId: "d_b", sheet: "S", sel: { r0: 0, c0: 0, r1: 0, c1: 0 } }, { id: "d_b", name: "同名.xlsx" });
    let pinned = pinSelection([], a, "d_a").pinned;
    pinned = pinSelection(pinned, b, "d_b").pinned;
    const next = retoken(`${pinned[0]!.token} ${pinned[1]!.token}`, 0, pinned, null)!;
    expect(new Set(next.pinned.map((p) => p.token)).size).toBe(2);
  });

  it("inserts a token at the caret, mid-sentence", () => {
    expect(insertToken("把和对比", 1, "[S!A1]")).toEqual({ text: "把 [S!A1] 和对比", caret: 9 });
    expect(insertToken("", 0, "[S!A1]")).toEqual({ text: "[S!A1] ", caret: 7 });
    expect(insertToken("看 ", 2, "[S!A1]").text).toBe("看 [S!A1] ");
  });

  it("sends the selections whose token is in the text, in text order, plus the live one", () => {
    const a = toContextSelection({ docId: "d_a", sheet: "S", sel: { r0: 0, c0: 0, r1: 1, c1: 1 } }, doc);
    const b = toContextSelection({ docId: "d_b", sheet: "T", sel: { r0: 0, c0: 0, r1: 0, c1: 0 } }, { id: "d_b", name: "b.xlsx" });
    const live = toContextSelection({ docId: "d_c", word: { from: "b1", to: "b1", text: "x" } }, { id: "d_c", name: "c.docx" });
    const pinned = pinSelection(pinSelection([], a, "d_a").pinned, b, "d_b").pinned;
    expect(sentSelections(pinned, "对比 [T!A1] 和 [S!A1:B2]", null).map((s) => s.docId)).toEqual(["d_b", "d_a"]);
    expect(sentSelections(pinned, "只看 [S!A1:B2]", live).map((s) => s.docId)).toEqual(["d_a", "d_c"]);
    expect(sentSelections(pinned, "都删了", null)).toEqual([]);
    expect(sentSelections(pinned, "[S!A1:B2]", { ...a })).toHaveLength(1);
  });

  it("splits the input around tokens for highlighting", () => {
    expect(tokenSegments("把 [S!A1] 填到 [b.xlsx S!A1] [x]", ["[S!A1]", "[b.xlsx S!A1]"])).toEqual([
      { text: "把 ", token: false },
      { text: "[S!A1]", token: true },
      { text: " 填到 ", token: false },
      { text: "[b.xlsx S!A1]", token: true },
      { text: " [x]", token: false },
    ]);
    expect(tokenSegments("无引用", [])).toEqual([{ text: "无引用", token: false }]);
  });

  it("finds the token a click landed inside", () => {
    const text = "把 [S!A1] 填到 [T!B2]";
    const toks = ["[S!A1]", "[T!B2]"];
    expect(tokenAt(text, 4, toks)).toBe("[S!A1]");
    expect(tokenAt(text, 2, toks)).toBeUndefined(); // at its edge: placing the caret, not clicking it
    expect(tokenAt(text, 15, toks)).toBe("[T!B2]");
    expect(tokenRangeAt(text, 4, toks)).toEqual([2, 8]);
    expect(tokenRangeAt(text, 2, toks)).toBeUndefined();
    expect(tokenAt(text, 10, toks)).toBeUndefined();
  });

  it("moves over and deletes a token as one piece", () => {
    const text = "把 [S!A1] 填";
    const toks = ["[S!A1]"];
    expect(tokenStep(text, toks, 8, -1)).toBe(2);
    expect(tokenStep(text, toks, 2, 1)).toBe(8);
    expect(tokenStep(text, toks, 5, 1)).toBe(8);
    expect(tokenStep(text, toks, 2, -1)).toBeUndefined();
    expect(tokenStep(text, toks, 9, -1)).toBeUndefined();
    expect(tokenDelete(text, toks, 8, -1)).toEqual({ text: "把  填", caret: 2 });
    expect(tokenDelete(text, toks, 2, 1)).toEqual({ text: "把  填", caret: 2 });
    expect(tokenDelete(text, toks, 9, -1)).toBeUndefined();
  });

  it("recognizes a token still spelled the old way (a draft carried to another panel)", () => {
    const a = toContextSelection({ docId: "d_a", sheet: "S", sel: { r0: 0, c0: 0, r1: 1, c1: 1 } }, doc);
    const pinned = pinSelection([], a, "d_a").pinned;
    const draft = "看 [S!A1:B2] 这块";
    // The old panel rewrote the tokens for the new document just before going away; its draft kept the old spelling.
    const moved = retoken(draft, 0, pinned, "d_b")!;
    const carried = retoken(draft, draft.length, moved.pinned, "d_b")!;
    expect(carried.text).toBe("看 [销售.xlsx S!A1:B2] 这块");
    expect(carried.caret).toBe(carried.text.length);
    expect(retoken(carried.text, 0, carried.pinned, "d_b")).toBeNull();
  });
});

describe("tokens stay unambiguous", () => {
  it("another document's selection never reuses a token already written", () => {
    const a = toContextSelection({ docId: "d_x1", sheet: "Sheet1", sel: { r0: 0, c0: 0, r1: 1, c1: 1 } }, { id: "d_x1", name: "a.xlsx" });
    const b = toContextSelection({ docId: "d_x2", sheet: "Sheet1", sel: { r0: 0, c0: 0, r1: 1, c1: 1 } }, { id: "d_x2", name: "b.xlsx" });
    const ta = pinSelection([], a, "d_x1").token;
    writtenTokens.set(ta, a);
    const tb = pinSelection([], b, "d_x2").token;
    expect(ta).toBe("[Sheet1!A1:B2]");
    expect(tb).toBe("[b.xlsx Sheet1!A1:B2]");
    // The same selection again gets the same token.
    expect(pinSelection([], a, "d_x1").token).toBe(ta);
  });

  it("an excerpt with 「」 and a paragraph not saved yet still read as chips", () => {
    const w = toContextSelection({ docId: "d_w", word: { from: "b3", to: "b3", text: "他说「好」然后" } }, { id: "d_w", name: "合同.docx" });
    const t = pinSelection([], w, "d_w").token;
    expect(t).toBe("[b3「他说『好』然后」]");
    expect(t.match(TOKEN_PATTERN)?.[0]).toBe(t);
    expect("[n1a2b_0「新段落」]".match(TOKEN_PATTERN)?.[0]).toBe("[n1a2b_0「新段落」]");
  });
});
