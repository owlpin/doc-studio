import { describe, expect, it } from "vitest";
import { alignByContent as alignSheets, alignByOrigin, alignOneSided, mergeByOrigin, type AlignInput } from "../agent/lib/compare/sheet-align";
import { alignByContent as alignBlocks, alignById } from "../agent/lib/compare/word-align";
import { cellPara } from "../agent/lib/formats/word/markdown";
import type { Block } from "../agent/lib/formats/word/model";

const para = (id: string, text: string): Block => cellPara(text, id);
const kinds = (rows: { kind: string }[]) => rows.map((r) => r.kind);

describe("Word alignment", () => {
  it("by id: rewrites, insertions, deletions and moves", () => {
    const before = [para("b0", "标题"), para("b1", "第一段内容"), para("b2", "要删除的段落"), para("b3", "移动的段落"), para("b4", "结尾")];
    const after = [para("b0", "标题"), para("b1", "第一段内容（已改写）"), para("n1", "新段落"), para("b4", "结尾"), para("b3", "移动的段落")];
    const a = alignById(before, after);
    expect(kinds(a.rows)).toEqual(["eq", "changed", "deleted", "moved-from", "inserted", "eq", "moved-to"]);
    expect(a.stats).toMatchObject({ rewritten: 1, inserted: 1, deleted: 1, moved: 1 });
    expect(a.hunks).toEqual([[1, 4], [6, 6]]);
  });

  it("by content: ids don't matter, similar paragraphs pair up as rewrites", () => {
    const before = [para("b0", "一、概述"), para("b1", "本季度收入增长 20%，主要来自华东。"), para("b2", "完全不同的旧内容"), para("b3", "结论")];
    const after = [para("b0", "一、概述"), para("b1", "本季度收入增长 25%，主要来自华东。"), para("b2", "全新的一段说明，和旧的毫无关系 xyz"), para("b3", "结论")];
    const a = alignBlocks(before, after);
    expect(kinds(a.rows)).toEqual(["eq", "changed", "deleted", "inserted", "eq"]);
    expect(a.hunks).toEqual([[1, 3]]);
  });

  it("by content: an inserted paragraph doesn't misalign the rest", () => {
    const texts = ["甲", "乙", "丙", "丁"];
    const before = texts.map((t, i) => para(`b${i}`, t));
    const after = [para("b0", "甲"), para("b1", "新增"), ...texts.slice(1).map((t, i) => para(`b${i + 2}`, t))];
    expect(kinds(alignBlocks(before, after).rows)).toEqual(["eq", "inserted", "eq", "eq", "eq"]);
  });
});

const sheet = (rows: (string | number | null)[][], origin?: { rows?: (number | null)[]; cols?: (number | null)[] }): AlignInput => ({
  rows,
  colCount: Math.max(0, ...rows.map((r) => r.length)),
  formulas: [],
  rowOrigin: origin?.rows,
  colOrigin: origin?.cols,
});

describe("sheet alignment", () => {
  it("mergeByOrigin places removed items where they were", () => {
    // before: 0 1 2 3; after: 0, new, 2, 3 (1 removed)
    expect(mergeByOrigin([0, null, 2, 3], 4)).toEqual([
      [0, 1, -1, 2, 3],
      [0, -1, 1, 2, 3],
    ]);
  });

  it("by origin: changed cells, deleted row and added column", () => {
    const before = sheet([
      ["名称", "数量"],
      ["A", 1],
      ["B", 2],
      ["C", 3],
    ]);
    const after = sheet(
      [
        ["名称", "数量", "备注"],
        ["A", 10, "x"],
        ["C", 3, null],
      ],
      { rows: [0, 1, 3], cols: [0, 1, null] },
    );
    const a = alignByOrigin(before, after);
    expect(a.leftRows).toEqual([0, 1, 2, 3]);
    expect(a.rightRows).toEqual([0, 1, -1, 2]);
    expect(a.leftCols).toEqual([0, 1, -1]);
    expect(a.changed).toEqual([[1, 1]]);
    expect(a.stats).toMatchObject({ changed: 1, removedRows: 1, addedCols: 1 });
    expect(a.hunks).toEqual([[1, 2]]);
  });

  it("by content: columns matched by header, rows by content", () => {
    const before = sheet([
      ["日期", "区域", "金额"],
      ["1-1", "华东", 100],
      ["1-2", "华南", 200],
      ["1-3", "华北", 300],
    ]);
    const after = sheet([
      ["日期", "新列", "区域", "金额"],
      ["1-1", "", "华东", 100],
      ["1-1b", "", "华中", 50],
      ["1-2", "", "华南", 250],
      ["1-3", "", "华北", 300],
    ]);
    const a = alignSheets(before, after);
    expect(a.leftCols).toEqual([0, -1, 1, 2]);
    expect(a.rightCols).toEqual([0, 1, 2, 3]);
    expect(a.leftRows).toEqual([0, 1, -1, 2, 3]);
    expect(a.rightRows).toEqual([0, 1, 2, 3, 4]);
    expect(a.changed).toEqual([[3, 3]]);
    expect(a.stats).toMatchObject({ changed: 1, addedRows: 1, addedCols: 1 });
  });

  it("one-sided sheets", () => {
    const a = alignOneSided(sheet([["a"], ["b"]]), "left");
    expect(a.rightRows).toEqual([-1, -1]);
    expect(a.stats.removedRows).toBe(2);
  });
});

describe("CompareService", async () => {
  const path = await import("node:path");
  const { makeSalesXlsx, makeSampleDocx, tmpDir } = await import("./helpers");
  const dir = await tmpDir();
  const { DocumentStore } = await import("../agent/lib/document-store");
  const { DraftService } = await import("../agent/lib/drafts/service");
  const { WordDraftService } = await import("../agent/lib/drafts/word-service");
  const { CompareService } = await import("../agent/lib/compare/service");
  const { readWorkbook } = await import("../agent/lib/formats/excel/read");
  const store = new DocumentStore(path.join(dir, "ws"));
  const sheets = new DraftService(store, (p) => readWorkbook(p));
  const words = new WordDraftService(store);
  const compare = new CompareService(sheets, words);

  it("Word: draft against its base, then the saved version against its parent", async () => {
    const src = path.join(dir, "报告.docx");
    await makeSampleDocx(src);
    const doc = await store.importFile(src);
    await words.addEntry(doc.id, { author: "user", label: "改写", ops: [{ kind: "rewrite", id: "b2", text: "本季度收入增长 30%。", dropInline: true }] });
    const draft = await compare.word({ kind: "draft", docId: doc.id });
    expect(draft.stats.rewritten).toBe(1);
    const changed = draft.rows.find((r) => r.kind === "changed")!;
    expect(changed.kind === "changed" && changed.textChanged).toBe(true);
    // Sent to the renderer without raw XML.
    expect(JSON.stringify(draft.rows)).not.toContain("<w:");

    const { meta } = await words.commit(doc.id);
    const versions = await compare.word({ kind: "versions", leftId: doc.id, rightId: meta.id });
    expect(versions.stats).toMatchObject({ rewritten: 1, inserted: 0, deleted: 0 });
  });

  it("Excel: draft (review) and versions", async () => {
    const src = path.join(dir, "销售.xlsx");
    await makeSalesXlsx(src);
    const doc = await store.importFile(src);
    await sheets.addEntry(doc.id, { author: "user", label: "改", ops: [{ kind: "setCells", sheet: "销售", cells: [{ r: 2, c: 1, v: "华东区" }] }] });
    await sheets.addEntry(doc.id, { author: "user", label: "删行", ops: [{ kind: "deleteRows", sheet: "销售", at: 4, count: 1 }] });
    const draft = await compare.excel({ kind: "draft", docId: doc.id }, "销售");
    expect(draft.sides.left.stage).toBe("saved");
    expect(draft.align.stats).toMatchObject({ changed: 1, removedRows: 1 });
    expect(draft.left?.rows.length).toBe(draft.left?.rowCount);
    const rows = await compare.rows(draft.sides.left, "销售", 0, 3);
    expect(rows.rows).toHaveLength(3);

    const { meta } = await sheets.commit(doc.id);
    const versions = await compare.excel({ kind: "versions", leftId: doc.id, rightId: meta.id }, "销售");
    expect(versions.align.stats).toMatchObject({ changed: 1, removedRows: 1, addedRows: 0 });
    expect(versions.sheets.map((t) => t.name)).toEqual(["销售", "说明"]);
  });
});
