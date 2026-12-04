// Autosave and the document history: every change is written as it is made and kept as one history
// entry (the backup of the content it replaced); undo / redo / restore walk and extend that history.
import path from "node:path";
import { readFile, writeFile } from "node:fs/promises";
import { describe, expect, it } from "vitest";
import { makeSalesXlsx, makeSampleDocx, tmpDir } from "./helpers";

const dir = await tmpDir();
process.env.DOC_STUDIO_WORKSPACE = path.join(dir, "ws");

const { DocumentStore, KEEP_BACKUPS } = await import("../agent/lib/document-store");
const { DraftService } = await import("../agent/lib/drafts/service");
const { WordDraftService } = await import("../agent/lib/drafts/word-service");
const { readWorkbook } = await import("../agent/lib/formats/excel/read");
const { readDocx } = await import("../agent/lib/formats/word/read");
const { paraText } = await import("../agent/lib/formats/word/model");
const { redoHistory, restoreBackup, undoHistory } = await import("../agent/lib/drafts/save-in-place");
type Para = import("../agent/lib/formats/word/model").Para;

const store = new DocumentStore();
const excel = new DraftService(store, (p) => readWorkbook(p), { autosave: true });
const word = new WordDraftService(store, undefined, { autosave: true });

async function importSales(name: string) {
  const src = path.join(dir, name);
  await makeSalesXlsx(src);
  return (await store.importFile(src)).id;
}
const setB3 = (docId: string, v: string, label = `B3 改为${v}`) =>
  excel.addEntry(docId, { author: "agent", label, ops: [{ kind: "setCells", sheet: "销售", cells: [{ r: 2, c: 1, v }] }] });
const b3 = async (docId: string) => (await readWorkbook(store.filePath(await store.get(docId)))).sheets.find((s) => s.name === "销售")!.rows[2]![1];
/** Backups of the document, oldest first. */
const entries = async (docId: string) =>
  (await store.list()).filter((d) => d.backupOf === docId).sort((a, b) => a.createdAt.localeCompare(b.createdAt));

describe("autosave", () => {
  it("writes each change to the file as it is made, one history entry per change", async () => {
    const docId = await importSales("自动保存.xlsx");
    const original = await b3(docId);
    await setB3(docId, "西部");
    expect(await b3(docId)).toBe("西部");
    expect(await excel.drafts.read(docId)).toBeNull();
    await setB3(docId, "北部");
    expect(await b3(docId)).toBe("北部");

    const list = await entries(docId);
    expect(list.map((e) => e.change?.summary)).toEqual(["B3 改为西部", "B3 改为北部"]);
    expect(list.every((e) => e.change?.kind === "edit" && e.change.author === "agent")).toBe(true);
    // Each entry is the content just before its change: the first holds the imported content.
    expect((await readWorkbook(store.filePath(list[0]!))).sheets.find((s) => s.name === "销售")!.rows[2]![1]).toBe(original);
    expect((await readWorkbook(store.filePath(list[1]!))).sheets.find((s) => s.name === "销售")!.rows[2]![1]).toBe("西部");
    expect(await store.history(docId)).toEqual({ undo: list.map((e) => e.id), redo: [] });

    const preview = await excel.preview(docId, "销售");
    expect(preview.draft).toMatchObject({ mode: "clean", canUndo: true, canRedo: false });
  });

  it("manual edits wait in the draft, then are saved together as one history entry", async () => {
    const docId = await importSales("手动编辑.xlsx");
    const original = await b3(docId);
    const edit = (r: number, v: string, label: string) =>
      excel.addEntry(docId, { author: "user", label, ops: [{ kind: "setCells", sheet: "销售", cells: [{ r, c: 1, v }] }] }, { persist: false });
    await edit(2, "西部", "编辑 B3");
    await edit(3, "北部", "编辑 B4");
    // Not in the file yet, but the preview already shows them.
    expect(await b3(docId)).toBe(original);
    expect((await excel.preview(docId, "销售")).draft).toMatchObject({ mode: "draft" });
    expect((await excel.rows(docId, "销售", 2, 4)).rows.map((r) => r[1])).toEqual(["西部", "北部"]);

    await excel.persist(docId);
    expect(await b3(docId)).toBe("西部");
    expect(await excel.drafts.read(docId)).toBeNull();
    const list = await entries(docId);
    expect(list.map((e) => e.change?.summary)).toEqual(["编辑 B3；编辑 B4"]);
    expect(list[0]!.change?.author).toBe("user");

    // One undo takes back the whole batch.
    await undoHistory(store, excel.drafts, docId);
    expect(await b3(docId)).toBe(original);
  });

  it("manual Word edits wait in the draft, then are saved together as one history entry", async () => {
    const src = path.join(dir, "手动编辑.docx");
    await makeSampleDocx(src);
    const docId = (await store.importFile(src)).id;
    const text = async (i: number) => paraText((await readDocx(store.filePath(await store.get(docId)))).blocks[i] as Para);
    const original = await text(2);
    await word.addEntry(docId, { author: "user", label: "编辑段落", ops: [{ kind: "edit", id: "b2", paras: [[{ t: "第一处" }]], prefix: "nu_" }] }, { persist: false });
    await word.addEntry(docId, { author: "user", label: "插入段落", ops: [{ kind: "insert", after: "b2", markdown: "", prefix: "nv_" }] }, { persist: false });
    expect(await text(2)).toBe(original);
    const preview = await word.preview(docId);
    expect(preview.draft.mode).toBe("draft");
    expect(paraText(preview.blocks[2] as Para)).toBe("第一处");

    await word.persist(docId);
    expect(await text(2)).toBe("第一处");
    expect(await word.drafts.read(docId)).toBeNull();
    const list = await entries(docId);
    expect(list.map((e) => e.change?.summary)).toEqual(["编辑段落；插入段落"]);
    expect(list[0]!.change?.author).toBe("user");
    await undoHistory(store, word.drafts, docId);
    expect(await text(2)).toBe(original);
  });

  it("Word edits are saved as they are made too", async () => {
    const src = path.join(dir, "自动保存.docx");
    await makeSampleDocx(src);
    const docId = (await store.importFile(src)).id;
    const { warnings } = await word.addEntry(docId, { author: "agent", label: "改第一段", ops: [{ kind: "rewrite", id: "b2", text: "全新的一段", dropInline: true }] });
    expect(warnings).toEqual([]);
    expect(paraText((await readDocx(store.filePath(await store.get(docId)))).blocks[2] as Para)).toBe("全新的一段");
    expect((await entries(docId)).map((e) => e.change?.summary)).toEqual(["改第一段"]);
  });

  it("an .xls becomes an .xlsx in place, with a warning", async () => {
    const XLSX = await import("xlsx");
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet([["区域", "销量"], ["华东", 1], ["华南", 2]]), "销售");
    const src = path.join(dir, "旧格式.xls");
    await writeFile(src, XLSX.write(wb, { type: "buffer", bookType: "xls" }));
    const docId = (await store.importFile(src)).id;
    const { warnings, logs } = await excel.addEntry(docId, { author: "agent", label: "改", ops: [{ kind: "setCells", sheet: "销售", cells: [{ r: 1, c: 1, v: 10 }] }] });
    expect(warnings.join()).toMatch(/已转为 \.xlsx/);
    expect(logs.join()).toMatch(/注意：/);
    const meta = await store.get(docId);
    expect(meta).toMatchObject({ ext: "xlsx", name: "旧格式.xlsx" });
    expect((await readWorkbook(store.filePath(meta))).sheets[0]!.rows[1]![1]).toBe(10);
    // The entry keeps the old file as it was.
    const [entry] = await entries(docId);
    expect(entry!.ext).toBe("xls");
    // Undo brings the .xls back.
    await undoHistory(store, excel.drafts, docId);
    expect((await store.get(docId)).ext).toBe("xls");
  });
});

describe("undo / redo / restore", () => {
  it("undo goes back one change at a time, redo forward; both are history entries", async () => {
    const docId = await importSales("撤销.xlsx");
    const original = await b3(docId);
    await setB3(docId, "一");
    await setB3(docId, "二");
    await setB3(docId, "三");

    await undoHistory(store, excel.drafts, docId);
    expect(await b3(docId)).toBe("二");
    await undoHistory(store, excel.drafts, docId);
    expect(await b3(docId)).toBe("一");
    expect((await excel.preview(docId, "销售")).draft).toMatchObject({ canUndo: true, canRedo: true });

    await redoHistory(store, excel.drafts, docId);
    expect(await b3(docId)).toBe("二");

    const list = await entries(docId);
    expect(list.map((e) => `${e.change?.kind}:${e.change?.summary}`)).toEqual([
      "edit:B3 改为一",
      "edit:B3 改为二",
      "edit:B3 改为三",
      "undo:撤销：B3 改为三",
      "undo:撤销：B3 改为二",
      "redo:重做：B3 改为二",
    ]);

    // A new change can't be redone over: redo is cleared.
    await setB3(docId, "四");
    expect((await store.history(docId)).redo).toEqual([]);
    await expect(redoHistory(store, excel.drafts, docId)).rejects.toThrow(/没有可以重做/);

    // Undo all the way back to the import.
    for (let i = 0; i < 3; i++) await undoHistory(store, excel.drafts, docId);
    expect(await b3(docId)).toBe(original);
    await expect(undoHistory(store, excel.drafts, docId)).rejects.toThrow(/没有可以撤销/);
  });

  it("manual edits saved together are undone one at a time, and redone the same way", async () => {
    const docId = await importSales("逐步撤销.xlsx");
    const sales = async () => (await readWorkbook(store.filePath(await store.get(docId)))).sheets.find((s) => s.name === "销售")!.rows;
    const before = (await sales()).slice(2, 5).map((r) => r[1]);
    const edit = (r: number, v: string) =>
      excel.addEntry(docId, { author: "user", label: `编辑 B${r + 1}`, ops: [{ kind: "setCells", sheet: "销售", cells: [{ r, c: 1, v }] }] }, { persist: false });
    // Insert a row in the middle: later steps replay on top of it.
    await edit(2, "一");
    await excel.addEntry(docId, { author: "user", label: "插入 1 行", ops: [{ kind: "insertRows", sheet: "销售", at: 3, count: 1 }] }, { persist: false });
    await edit(3, "二");
    await excel.persist(docId);
    const col = async (n: number) => (await sales()).slice(2, 2 + n).map((r) => r[1]);
    expect(await col(3)).toEqual(["一", "二", before[1]]);
    const replay = (id: string, steps: import("../agent/lib/document-store").HistoryStep[], out: (ext: string) => string) => excel.replaySteps(id, steps, out);

    await undoHistory(store, excel.drafts, docId, replay);
    expect(await col(3)).toEqual(["一", null, before[1]]);
    // The batch is still on the undo stack, with the steps left.
    expect((await entries(docId))[0]!.change?.summary).toBe("编辑 B3；插入 1 行");
    await undoHistory(store, excel.drafts, docId, replay);
    expect(await col(2)).toEqual(["一", before[1]]);
    await undoHistory(store, excel.drafts, docId, replay);
    expect(await col(3)).toEqual(before);
    await expect(undoHistory(store, excel.drafts, docId, replay)).rejects.toThrow(/没有可以撤销/);

    await redoHistory(store, excel.drafts, docId);
    expect(await col(2)).toEqual(["一", before[1]]);
    await redoHistory(store, excel.drafts, docId);
    await redoHistory(store, excel.drafts, docId);
    expect(await col(3)).toEqual(["一", "二", before[1]]);

    // Undo after redo goes back one step again.
    await undoHistory(store, excel.drafts, docId, replay);
    expect(await col(3)).toEqual(["一", null, before[1]]);
    await undoHistory(store, excel.drafts, docId, replay);
    expect(await col(2)).toEqual(["一", before[1]]);
    // A new change after undoing: redo is gone, and undo takes back the new change, then the rest.
    await setB3(docId, "新");
    expect((await store.history(docId)).redo).toEqual([]);
    await undoHistory(store, excel.drafts, docId, replay);
    expect(await col(2)).toEqual(["一", before[1]]);
    await undoHistory(store, excel.drafts, docId, replay);
    expect(await col(2)).toEqual(before.slice(0, 2));
  });

  it("restoring an entry is a change of its own, which undo takes back", async () => {
    const docId = await importSales("恢复历史.xlsx");
    await setB3(docId, "一");
    await setB3(docId, "二");
    const [first] = await entries(docId);
    await restoreBackup(store, excel.drafts, docId, first!.id);
    expect(await b3(docId)).not.toBe("一");
    expect((await entries(docId)).at(-1)!.change?.kind).toBe("restore");
    await undoHistory(store, excel.drafts, docId);
    expect(await b3(docId)).toBe("二");
  });

  it("keeps the newest entries only, and the stacks with them", async () => {
    const s = new DocumentStore(path.join(dir, "prune"));
    const src = path.join(dir, "表.csv");
    await writeFile(src, "a\n0\n");
    const docId = (await s.importFile(src)).id;
    for (let i = 1; i <= KEEP_BACKUPS + 3; i++) {
      const next = path.join(dir, `v${i}.csv`);
      await writeFile(next, `a\n${i}\n`);
      await s.overwrite(docId, next, { kind: "edit", summary: `第 ${i} 次` });
    }
    const kept = (await s.list()).filter((d) => d.backupOf === docId);
    expect(kept).toHaveLength(KEEP_BACKUPS);
    const h = await s.history(docId);
    expect(h.undo).toHaveLength(KEEP_BACKUPS);
    expect(new Set(h.undo)).toEqual(new Set(kept.map((k) => k.id)));
    expect(await readFile(s.filePath(await s.get(docId)), "utf8")).toBe(`a\n${KEEP_BACKUPS + 3}\n`);
  });
});

describe("独立为文件", () => {
  it("a derived file becomes a file of its own", async () => {
    const docId = await importSales("独立.xlsx");
    const child = await store.create({ name: "衍生.xlsx", ext: "xlsx", parentIds: [docId], tool: "excel_write", summary: "", write: (out) => makeSalesXlsx(out) });
    expect(child.rootId).toBe(docId);
    expect((await store.detach(child.id)).rootId).toBe(child.id);
  });

  it("a derived file goes under the file whose conversation made it, not its first source", async () => {
    const a = await importSales("来源A.xlsx");
    const b = await importSales("来源B.xlsx");
    const merged = await store.create({ name: "合并.xlsx", ext: "xlsx", parentIds: [a, b], owner: b, tool: "excel_write", summary: "", write: (out) => makeSalesXlsx(out) });
    expect(merged.rootId).toBe(b);
    const grand = await store.create({ name: "再衍生.xlsx", ext: "xlsx", parentIds: [merged.id], owner: merged.id, tool: "excel_write", summary: "", write: (out) => makeSalesXlsx(out) });
    expect(grand.rootId).toBe(b);
  });
});
