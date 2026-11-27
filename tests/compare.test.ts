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
    // The added column's header (row 0) and value (row 1) are changes too.
    expect(a.hunks).toEqual([[0, 2]]);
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

describe("listChanges", async () => {
  const { listChanges } = await import("../agent/lib/compare/service");
  it("groups changed cells by row and lists removed rows with their values", () => {
    const before = sheet([
      ["名称", "数量"],
      ["A", 1],
      ["B", 2],
      ["C", 3],
    ]);
    const after = sheet(
      [
        ["名称", "数量"],
        ["A", 10],
        ["C", 3],
      ],
      { rows: [0, 1, 3], cols: [0, 1] },
    );
    const a = alignByOrigin(before, after);
    const c = listChanges(a, before, after);
    expect(c.colNames).toEqual(["名称", "数量"]);
    expect(c.entries).toEqual([
      { kind: "cells", y: 1, leftRow: 1, rightRow: 1, cells: [{ x: 1, leftCol: 1, rightCol: 1, old: 1, new: 10 }] },
      { kind: "removed", y: 2, row: 2, cells: [{ x: 0, col: 0, v: "B" }, { x: 1, col: 1, v: 2 }] },
    ]);
    expect(c.truncated).toBe(false);
  });
});

describe("added columns", async () => {
  const { listChanges } = await import("../agent/lib/compare/service");
  it("are listed with their values and counted as a change to navigate to", () => {
    const before = sheet([
      ["名称", "备注"],
      ["A", "x"],
      [232323, null],
    ]);
    const after = sheet(
      [
        ["名称", "价格", "备注"],
        ["A", 18, "x"],
        [232323, null, null],
      ],
      { rows: [0, 1, 2], cols: [0, null, 1] },
    );
    const a = alignByOrigin(before, after);
    expect(a.stats.addedCols).toBe(1);
    expect(a.hunks).toEqual([[0, 1]]);
    const c = listChanges(a, before, after);
    expect(c.entries).toEqual([
      { kind: "addedCol", y: 0, x: 1, col: 1, cells: [{ y: 0, row: 0, v: "价格" }, { y: 1, row: 1, v: 18 }], more: 0 },
    ]);
  });
});

describe("review fixes", async () => {
  const path = await import("node:path");
  const { makeSalesXlsx, tmpDir } = await import("./helpers");
  const { DocumentStore } = await import("../agent/lib/document-store");
  const { DraftService } = await import("../agent/lib/drafts/service");
  const { WordDraftService } = await import("../agent/lib/drafts/word-service");
  const { CompareService } = await import("../agent/lib/compare/service");
  const { readWorkbook } = await import("../agent/lib/formats/excel/read");

  it("a large block of removed rows aligns in linear time", () => {
    const n = 100_000;
    const t = performance.now();
    const [left, right] = mergeByOrigin([0, n + 1], n + 2);
    expect(left).toHaveLength(n + 2);
    expect(right.filter((r) => r < 0)).toHaveLength(n);
    expect(performance.now() - t).toBeLessThan(1_000);
  });

  it("a long Word draft with two edits isn't shown as moved everywhere", async () => {
    const n = 2_500;
    const before = Array.from({ length: n }, (_, i) => para(`b${i}`, `段落 ${i}`));
    // A block inserted near the top and one deleted near the bottom leave a middle too large for the LCS.
    const after = [before[0]!, para("n1", "新段落"), ...before.slice(1, n - 2), ...before.slice(n - 1)].map((b, i) =>
      i === 5 ? para(b.id, "段落（已改写）") : b,
    );
    const { diffTooLarge } = await import("../agent/lib/formats/word/diff");
    expect(diffTooLarge(before.map((b) => b.id), after.map((b) => b.id))).toBe(true);
    const a = alignById(before, after);
    expect(a.stats).toMatchObject({ rewritten: 1, moved: 0, inserted: 1, deleted: 1 });
    // Moves are still found without the LCS.
    const moved = alignById(before, [...after.slice(1), after[0]!]);
    expect(moved.stats.moved).toBe(1);
  });

  it("a formula-only added row counts as a change", () => {
    const before = sheet([["a"]]);
    const after: AlignInput = { ...sheet([["a"], [null]], { rows: [0, null], cols: [0] }), formulas: [undefined, { 0: "SUM(A1)" }] };
    const a = alignByOrigin(before, after);
    expect(a.stats.addedRows).toBe(1);
    expect(a.hunks).toEqual([[1, 1]]);
  });

  it("a removed sheet and a new one with its name get distinct tabs", async () => {
    const dir = await tmpDir();
    const store = new DocumentStore(path.join(dir, "ws"));
    const sheets = new DraftService(store, (p) => readWorkbook(p));
    const compare = new CompareService(sheets, new WordDraftService(store));
    const src = path.join(dir, "销售.xlsx");
    await makeSalesXlsx(src);
    const doc = await store.importFile(src);
    await sheets.addEntry(doc.id, { author: "user", label: "删", ops: [{ kind: "deleteSheet", sheet: "说明" }] });
    await sheets.addEntry(doc.id, { author: "user", label: "加", ops: [{ kind: "addSheet", sheet: "说明" }] });
    const first = await compare.excel({ kind: "draft", docId: doc.id });
    const same = first.sheets.filter((t) => t.name === "说明");
    expect(same).toHaveLength(2);
    expect(new Set(same.map((t) => t.id)).size).toBe(2);
    const removed = same.find((t) => t.right === null)!;
    const opened = await compare.excel({ kind: "draft", docId: doc.id }, removed.id);
    expect(opened.sheetId).toBe(removed.id);
    expect(opened.right).toBeNull();
    expect(opened.left?.rows[0]?.[0]).toBe("这是说明页");
  });
});

describe("review fixes, round 2", async () => {
  const path = await import("node:path");
  const { makeSalesXlsx, tmpDir } = await import("./helpers");
  const { DocumentStore } = await import("../agent/lib/document-store");
  const { DraftService } = await import("../agent/lib/drafts/service");
  const { WordDraftService } = await import("../agent/lib/drafts/word-service");
  const { CompareService, listChanges } = await import("../agent/lib/compare/service");
  const { readWorkbook } = await import("../agent/lib/formats/excel/read");
  const { visibleKey } = await import("../agent/lib/compare/word-align");
  const ExcelJS = (await import("exceljs")).default;
  const dir = await tmpDir();
  const store = new DocumentStore(path.join(dir, "ws"));
  const sheets = new DraftService(store, (p) => readWorkbook(p));
  const compare = new CompareService(sheets, new WordDraftService(store));

  it("long versions with insertions still align (anchored on unique paragraphs)", () => {
    const n = 3_000;
    const before = Array.from({ length: n }, (_, i) => para(`b${i}`, `第 ${i} 段的内容`));
    const after = [
      before[0]!,
      para("x", "第 1 段的内容（改）"),
      ...Array.from({ length: 5 }, (_, k) => para(`n${k}`, `新增段落 ${k}`)),
      ...before.slice(2, n - 2),
      para("y", `第 ${n - 2} 段的内容（改）`),
      before[n - 1]!,
    ];
    const a = alignBlocks(before, after);
    expect(a.approximate).toBe(true);
    expect(a.stats).toMatchObject({ rewritten: 2, inserted: 5, deleted: 0 });
  });

  it("ignores raw XML noise between versions (run splits, proofing marks, rPr)", () => {
    const p1 = cellPara("本季度收入增长", "b1") as import("../agent/lib/formats/word/model").Para;
    const p2 = { ...p1, id: "b9", pPr: "<w:pPr><w:rPr/></w:pPr>", runs: [{ t: "本季度", m: {}, rPr: "<w:rPr><w:lang/></w:rPr>" }, { marker: "<w:proofErr/>" }, { t: "收入增长", m: {} }] };
    expect(visibleKey(p2)).toBe(visibleKey(p1));
    const bold = { ...p1, runs: [{ t: "本季度收入增长", m: { bold: true } }] };
    expect(visibleKey(bold)).not.toBe(visibleKey(p1));
  });

  it("change list: in row order, and a one-sided sheet listed by rows only", () => {
    const before = sheet([[1, 2], [3, 4], [5, 6]]);
    const after = sheet([[1, 2, null], [9, 4, null], [5, 6, "新"]]);
    const c = listChanges(alignSheets(before, after), before, after);
    expect(c.entries.map((e) => [e.kind, e.y])).toEqual([["cells", 1], ["addedCol", 2]]);
    const s = sheet([["a", "b"], ["c", "d"]]);
    const one = listChanges(alignOneSided(s, "right"), undefined, s);
    expect(one.entries.map((e) => e.kind)).toEqual(["added", "added"]);
  });

  it("a renamed sheet keeps its tab id in a draft comparison", async () => {
    const src = path.join(dir, "改名.xlsx");
    await makeSalesXlsx(src);
    const doc = await store.importFile(src);
    await sheets.addEntry(doc.id, { author: "user", label: "改", ops: [{ kind: "setCells", sheet: "销售", cells: [{ r: 2, c: 1, v: "x" }] }] });
    const before = await compare.excel({ kind: "draft", docId: doc.id }, "o:销售");
    await sheets.addEntry(doc.id, { author: "user", label: "改名", ops: [{ kind: "renameSheet", sheet: "销售", name: "销售2024" }] });
    const after = await compare.excel({ kind: "draft", docId: doc.id }, before.sheetId);
    expect(after.sheetId).toBe(before.sheetId);
    expect(after.sheet).toBe("销售2024");
  });

  it("a sheet only hidden in the newer version isn't shown as removed", async () => {
    const make = async (file: string, hide: boolean) => {
      const wb = new ExcelJS.Workbook();
      wb.addWorksheet("数据").addRow(["a", 1]);
      const backup = wb.addWorksheet("备份");
      backup.addRow(["b", 2]);
      if (hide) backup.state = "hidden";
      await wb.xlsx.writeFile(file);
      return (await store.importFile(file)).id;
    };
    const v1 = await make(path.join(dir, "v1.xlsx"), false);
    const v2 = await make(path.join(dir, "v2.xlsx"), true);
    const c = await compare.excel({ kind: "versions", leftId: v1, rightId: v2 });
    const tab = c.sheets.find((t) => t.name === "备份")!;
    expect(tab).toMatchObject({ left: "备份", right: "备份", hidden: true });
    expect(c.sheets.filter((t) => t.right === null)).toHaveLength(0);
  });
});
