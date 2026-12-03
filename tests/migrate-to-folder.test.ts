import path from "node:path";
import { existsSync } from "node:fs";
import { mkdir, readFile, writeFile } from "node:fs/promises";
import { describe, expect, it } from "vitest";
import { tmpDir } from "./helpers";

const dir = await tmpDir();
process.env.DOC_STUDIO_WORKSPACE = path.join(dir, "ws");

const { DocumentStore } = await import("../agent/lib/document-store");
const { migrateToFolder, MIGRATION_DIR, takeMigrationNotice } = await import("../electron/migrate-to-folder");

const store = new DocumentStore();
const folder = path.join(dir, "文件夹");

describe("migration to the file folder", () => {
  it("skips until a folder is set", async () => {
    expect(await migrateToFolder(store)).toMatchObject({ skipped: true });
  });

  it("gives app-only documents a file in 从旧版迁移, leaves bound ones and backups alone, runs once", async () => {
    // Made before the folder existed: no files of their own.
    const made = (name: string, content: string) =>
      store.create({ name, ext: "csv", parentIds: [], tool: "t", summary: "s", write: (f) => writeFile(f, content) });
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
    const r = await migrateToFolder(store);
    expect(r).toEqual({ moved: 2, failed: [] });

    const into = path.join(folder, MIGRATION_DIR);
    expect((await store.get(a.id)).link?.path).toBe(path.join(into, "报告.csv"));
    expect((await store.get(b.id)).link?.path).toBe(path.join(into, "报告（2）.csv"));
    expect(await readFile(path.join(into, "报告.csv"), "utf8")).toBe("a\n9\n");
    expect(await readFile(path.join(into, "报告（2）.csv"), "utf8")).toBe("b\n2\n");
    expect((await store.get(bound.id)).link?.path).toBe(path.join(elsewhere, "原件.csv"));
    // Backups stay inside the app, with their history intact.
    expect((await store.list()).filter((d) => d.backupOf === a.id).every((d) => !d.link)).toBe(true);
    expect((await store.history(a.id)).undo).toHaveLength(1);
    expect(existsSync(path.join(store.root, "migration-backup", a.id, "meta.json"))).toBe(true);

    // Once only.
    await made("之后.csv", "c\n");
    expect(await migrateToFolder(store)).toMatchObject({ skipped: true });

    // The user is told once.
    expect(await takeMigrationNotice(store)).toEqual({ moved: 2, dir: into });
    expect(await takeMigrationNotice(store)).toBeNull();
  });
});
