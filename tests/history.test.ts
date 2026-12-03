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

  it("Word edits are saved as they are made too", async () => {
    const src = path.join(dir, "自动保存.docx");
    await makeSampleDocx(src);
    const docId = (await store.importFile(src)).id;
    const { warnings } = await word.addEntry(docId, { author: "agent", label: "改第一段", ops: [{ kind: "rewrite", id: "b2", text: "全新的一段", dropInline: true }] });
    expect(warnings).toEqual([]);
    expect(paraText((await readDocx(store.filePath(await store.get(docId)))).blocks[2] as Para)).toBe("全新的一段");
    expect((await entries(docId)).map((e) => e.change?.summary)).toEqual(["改第一段"]);
  });

  it("changes still awaiting review are saved once accepted", async () => {
    const docId = await importSales("待确认.xlsx");
    // A draft from before autosave can still hold pending changes: new edits queue behind them.
    const plain = new DraftService(store, (p) => readWorkbook(p));
    await plain.addEntry(docId, { author: "agent", label: "旧提议", ops: [{ kind: "setCells", sheet: "销售", cells: [{ r: 2, c: 1, v: "旧" }] }] });
    await plain.drafts.update(docId, (d) => {
      for (const e of d.entries) e.status = "pending";
    });
    await setB3(docId, "新");
    expect((await excel.drafts.read(docId))!.entries.map((e) => e.status)).toEqual(["pending", "pending"]);
    expect(await entries(docId)).toHaveLength(0);
    await excel.accept(docId);
    expect(await excel.drafts.read(docId)).toBeNull();
    expect(await b3(docId)).toBe("新");
    expect(await entries(docId)).toHaveLength(1);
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

describe("创建副本", () => {
  it("copies the document as it is now into a new file of its own", async () => {
    const docId = await importSales("副本.xlsx");
    await setB3(docId, "定稿");
    const { meta } = await excel.duplicate(docId);
    expect(meta.name).toBe("副本（副本）.xlsx");
    expect(meta.source).toMatchObject({ kind: "derived", parentIds: [docId], tool: "copy" });
    // Top level: its own conversation and history.
    expect(meta.rootId).toBe(meta.id);
    expect(await b3(meta.id)).toBe("定稿");
    expect(await entries(meta.id)).toHaveLength(0);
    expect((await excel.duplicate(docId, "初稿")).meta.name).toBe("初稿.xlsx");
  });
});

describe("标记此刻", () => {
  it("keeps the content in the history under a name: not undone, never pruned, restorable", async () => {
    const s = new DocumentStore(path.join(dir, "ws-mark"));
    const e = new DraftService(s, (p) => readWorkbook(p), { autosave: true });
    const src = path.join(dir, "标记.xlsx");
    await makeSalesXlsx(src);
    const docId = (await s.importFile(src)).id;
    const set = (v: string) => e.addEntry(docId, { author: "agent", label: `B3 改为${v}`, ops: [{ kind: "setCells", sheet: "销售", cells: [{ r: 2, c: 1, v }] }] });
    const cell = async () => (await readWorkbook(s.filePath(await s.get(docId)))).sheets.find((x) => x.name === "销售")!.rows[2]![1];
    await set("初稿");
    const { meta: mark } = await e.mark(docId, "发给领导");
    expect(mark).toMatchObject({ backupOf: docId, change: { kind: "mark", summary: "发给领导" } });
    expect((await s.history(docId)).undo).not.toContain(mark.id);
    for (let i = 0; i < KEEP_BACKUPS + 2; i++) await set(`v${i}`);
    const kept = (await s.list()).filter((d) => d.backupOf === docId);
    expect(kept.some((d) => d.id === mark.id)).toBe(true);
    expect(kept.filter((d) => d.change?.kind !== "mark")).toHaveLength(KEEP_BACKUPS);
    // Undo never lands on the mark; restoring it brings its content back as a new change.
    await undoHistory(s, e.drafts, docId);
    expect(await cell()).toBe(`v${KEEP_BACKUPS}`);
    await restoreBackup(s, e.drafts, docId, mark.id);
    expect(await cell()).toBe("初稿");
    expect((await s.list()).find((d) => d.backupOf === docId && d.change?.kind === "restore")?.change?.summary).toBe("恢复到标记「发给领导」");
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
