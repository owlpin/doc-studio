// One-time move to the file folder (docs/plans/file-manager.md, step 6): documents that live only inside
// the app (made by the AI, 存为版本, blank ones, samples) get a real file in 「从旧版迁移」 and are bound
// to it, so they show in the sidebar's tree. Documents already bound to a file stay as they are (inside
// the folder they show in the tree, elsewhere in the window of their own folder when opened). Snapshots and history are not touched;
// meta.json / link.json of every document are copied aside first. No Electron imports (tested in Node).
import { copyFile, mkdir, readdir, readFile, writeFile } from "node:fs/promises";
import path from "node:path";
import type { DocumentStore } from "../agent/lib/document-store";

export const MIGRATION_DIR = "从旧版迁移";
const FLAG = "migrated.json";

export type MigrationResult = { moved: number; failed: string[]; skipped?: true };

/**
 * Once after a migration that moved files: how many and where (the flag then records it was told), so
 * the user learns what 「从旧版迁移」 holds. Null when there is nothing (left) to tell.
 */
export async function takeMigrationNotice(store: DocumentStore): Promise<{ moved: number; dir: string } | null> {
  const flag = path.join(store.root, FLAG);
  let rec: { moved?: number; noticed?: boolean } & Record<string, unknown>;
  try {
    rec = JSON.parse(await readFile(flag, "utf8"));
  } catch {
    return null;
  }
  const folder = await store.filesFolder();
  if (!rec.moved || rec.noticed || !folder) return null;
  await writeFile(flag, JSON.stringify({ ...rec, noticed: true }, null, 2));
  return { moved: rec.moved, dir: path.join(folder, MIGRATION_DIR) };
}

export async function migrateToFolder(store: DocumentStore): Promise<MigrationResult> {
  const flag = path.join(store.root, FLAG);
  if (await readFile(flag).then(() => true, () => false)) return { moved: 0, failed: [], skipped: true };
  const folder = await store.filesFolder();
  if (!folder) return { moved: 0, failed: [], skipped: true };

  const docs = (await store.list()).filter((d) => !d.backupOf && !d.external && !d.link);
  const failed: string[] = [];
  let moved = 0;
  if (docs.length) {
    await backupMetadata(store);
    const dir = path.join(folder, MIGRATION_DIR);
    for (const d of docs) {
      try {
        await store.bindToNewFile(d.id, dir);
        moved++;
      } catch (error) {
        failed.push(`${d.name}：${(error as Error).message}`);
      }
    }
  }
  await writeFile(flag, JSON.stringify({ version: 1, at: new Date().toISOString(), moved, failed }, null, 2));
  return { moved, failed };
}

/** meta.json and link.json of every document, as they were, under `migration-backup/<id>/`. */
async function backupMetadata(store: DocumentStore) {
  const out = path.join(store.root, "migration-backup");
  for (const id of await readdir(store.docsDir).catch(() => [] as string[])) {
    for (const f of ["meta.json", "link.json"]) {
      const src = path.join(store.docsDir, id, f);
      if (!(await readFile(src).then(() => true, () => false))) continue;
      await mkdir(path.join(out, id), { recursive: true });
      await copyFile(src, path.join(out, id, f));
    }
  }
}
