import path from "node:path";
import { existsSync } from "node:fs";
import { mkdir, readFile, rm, writeFile } from "node:fs/promises";
import { describe, expect, it } from "vitest";
import { tmpDir } from "./helpers";

const { DocumentStore } = await import("../agent/lib/document-store");
const { migrateToFolder, repairMigration, MIGRATION_DIR, takeMigrationNotice } = await import("../electron/migrate-to-folder");

/** A workspace of its own per test (the migration runs once per workspace). */
async function setup() {
  const dir = await tmpDir();
  const store = new DocumentStore(path.join(dir, "ws"));
  const folder = path.join(dir, "文件夹");
  const outside = path.join(dir, "下载");
  await mkdir(outside, { recursive: true });
  const made = (name: string, content: string) =>
    store.create({ name, ext: "csv", parentIds: [], tool: "t", summary: "s", write: (f) => writeFile(f, content) });
  /** Imported the old way: a copy, not bound to its original. */
  const imported = async (name: string, content: string) => {
    const p = path.join(outside, name);
    await writeFile(p, content);
    return { doc: await store.importFile(p), original: p };
  };
  return { dir, store, folder, outside, made, imported, into: path.join(folder, MIGRATION_DIR) };
}

describe("migration to the file folder", () => {
  it("skips until a folder is set", async () => {
    const { store } = await setup();
    expect(await migrateToFolder(store)).toMatchObject({ skipped: true });
  });

  it("gives app-only documents a file in 从旧版迁移, leaves bound ones and backups alone, runs once", async () => {
    const { dir, store, folder, made, into } = await setup();
    const a = await made("报告.csv", "a\n1\n");
    const b = await made("报告.csv", "b\n2\n");
    const elsewhere = path.join(dir, "外部");
    await mkdir(elsewhere, { recursive: true });
    await writeFile(path.join(elsewhere, "原件.csv"), "x\n");
    const bound = await store.openFile(path.join(elsewhere, "原件.csv"));
    // A backup (history entry) of a.
    const src = path.join(dir, "next.csv");
    await writeFile(src, "a\n9\n");
    await store.overwrite(a.id, src);

    await store.setFilesFolder(folder);
    expect(await migrateToFolder(store)).toEqual({ moved: 2, rebound: 0, failed: [] });

    expect((await store.get(a.id)).link?.path).toBe(path.join(into, "报告.csv"));
    expect((await store.get(b.id)).link?.path).toBe(path.join(into, "报告（2）.csv"));
    expect(await readFile(path.join(into, "报告.csv"), "utf8")).toBe("a\n9\n");
    expect(await readFile(path.join(into, "报告（2）.csv"), "utf8")).toBe("b\n2\n");
    expect((await store.get(bound.id)).link?.path).toBe(path.join(elsewhere, "原件.csv"));
    expect((await store.list()).filter((d) => d.backupOf === a.id).every((d) => !d.link)).toBe(true);
    expect((await store.history(a.id)).undo).toHaveLength(1);
    expect(existsSync(path.join(store.root, "migration-backup", a.id, "meta.json"))).toBe(true);

    await made("之后.csv", "c\n");
    expect(await migrateToFolder(store)).toMatchObject({ skipped: true });

    // Told once.
    expect(await takeMigrationNotice(store)).toEqual({ moved: 2, rebound: 0, kept: [] });
    expect(await takeMigrationNotice(store)).toBeNull();
  });

  it("binds old imports back to their original when it is still there, copying only the others", async () => {
    const { store, folder, outside, imported, into } = await setup();
    const same = await imported("同样.csv", "a\n1\n");
    const gone = await imported("已删除.csv", "b\n");
    await rm(gone.original);
    // Changed outside since the import, never changed here: the original is taken in.
    const changedOutside = await imported("外面改过.csv", "c\n1\n");
    await writeFile(changedOutside.original, "c\n2\n");
    // Changed here and outside: the app's content isn't put behind; copied instead.
    const both = await imported("两边都改过.csv", "d\n1\n");
    const edit = path.join(outside, "edit.tmp");
    await writeFile(edit, "d\n9\n");
    await store.overwrite(both.doc.id, edit);

    await store.setFilesFolder(folder);
    expect(await migrateToFolder(store)).toEqual({ moved: 2, rebound: 2, failed: [] });
    expect((await store.get(same.doc.id)).link?.path).toBe(same.original);
    expect((await store.get(changedOutside.doc.id)).link).toMatchObject({ path: changedOutside.original, size: -1 });
    expect((await store.get(gone.doc.id)).link?.path).toBe(path.join(into, "已删除.csv"));
    expect((await store.get(both.doc.id)).link?.path).toBe(path.join(into, "两边都改过.csv"));
    expect(existsSync(path.join(into, "同样.csv"))).toBe(false);
  });

  it("repairs version 1: copies of imports whose original is there go to the trash, changed ones stay", async () => {
    const { store, folder, imported, into } = await setup();
    await store.setFilesFolder(folder);
    // What version 1 did: every unbound document copied into 从旧版迁移.
    const a = await imported("甲.csv", "a\n");
    const b = await imported("乙.csv", "b\n");
    for (const d of [a, b]) await store.bindToNewFile(d.doc.id, into);
    await writeFile(path.join(store.root, "migrated.json"), JSON.stringify({ version: 1, moved: 2, noticed: true }));
    // The copy of 乙 was edited afterwards (in Excel, say).
    await writeFile(path.join(into, "乙.csv"), "b\n2\n");
    // 丙 was opened again from its folder since: another document is bound to its original.
    const c = await imported("丙.csv", "c\n");
    await store.bindToNewFile(c.doc.id, into);
    const reopened = await store.openFile(c.original);

    const trashed: string[] = [];
    const r = await repairMigration(store, async (f) => {
      trashed.push(f);
      await rm(f);
    });
    expect(r).toEqual({ rebound: 2, kept: ["乙.csv"] });
    expect(trashed.sort()).toEqual([path.join(into, "丙.csv"), path.join(into, "甲.csv")].sort());
    // The duplicate went; the document reopened since stays bound to the original.
    await expect(store.get(c.doc.id)).rejects.toThrow();
    expect((await store.get(reopened.id)).link?.path).toBe(c.original);
    expect((await store.get(a.doc.id)).link?.path).toBe(a.original);
    expect((await store.get(b.doc.id)).link?.path).toBe(path.join(into, "乙.csv"));

    expect(await takeMigrationNotice(store)).toEqual({ moved: 0, rebound: 2, kept: ["乙.csv"] });
    expect(await takeMigrationNotice(store)).toBeNull();
    // Once.
    expect(await repairMigration(store, async () => {})).toMatchObject({ skipped: true });
  });
});
