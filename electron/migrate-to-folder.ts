// One-time move to the file folder (docs/plans/file-manager.md, steps 6 and 11). Documents with no file
// of their own get one:
// - imported before documents were bound to their originals: bound back to the original when it is
//   still there (and holds what the app shows, or the app never changed it);
// - anything else that lives only inside the app (made by the AI, 存为版本, blank ones, samples, an
//   import whose original is gone or was edited here since): a real file in 「从旧版迁移」.
// Documents already bound stay as they are. Snapshots and history are not touched; meta.json / link.json
// of every document are copied aside first.
//
// Version 1 of this migration copied old imports into 「从旧版迁移」 even when their original was still
// there: repairMigration binds those back to the original and moves the copy to the trash, when the copy
// is unchanged since. An old import that merely duplicates a document opened again since (bound to the
// same original) and was never changed here goes instead.
//
// No Electron imports (tested in Node).
import { copyFile, mkdir, readdir, readFile, stat, writeFile } from "node:fs/promises";
import path from "node:path";
import { fileSignature, isInside, type DocMeta, type DocumentStore } from "../agent/lib/document-store";

export const MIGRATION_DIR = "从旧版迁移";
const FLAG = "migrated.json";
const VERSION = 2;

export type MigrationResult = { moved: number; rebound: number; failed: string[]; skipped?: true };
export type RepairResult = { rebound: number; kept: string[]; skipped?: true };

type Flag = {
  version?: number;
  moved?: number;
  rebound?: number;
  kept?: string[];
  noticed?: boolean;
  repairNoticed?: boolean;
} & Record<string, unknown>;

async function readFlag(store: DocumentStore): Promise<Flag | null> {
  try {
    return JSON.parse(await readFile(path.join(store.root, FLAG), "utf8")) as Flag;
  } catch {
    return null;
  }
}

const writeFlag = (store: DocumentStore, flag: Flag) => writeFile(path.join(store.root, FLAG), JSON.stringify(flag, null, 2));

const isFile = async (p: string) => (await stat(p).catch(() => null))?.isFile() ?? false;

/**
 * The original an imported document can be bound back to, and whether its content is to be pulled in:
 * null when it's gone, already bound to another document, a .doc (converted on import), or differs from
 * what the app shows while the app changed the document (binding would put the app's changes behind).
 */
async function originalOf(store: DocumentStore, d: DocMeta): Promise<{ file: string; pull: boolean } | null> {
  if (d.source.kind !== "import" || d.source.convertedFrom) return null;
  const file = d.source.originalPath;
  if (!(await isFile(file))) return null;
  const other = await store.findLinked(file);
  if (other && other.id !== d.id) return null;
  if ((await fileSignature(file)) === (await fileSignature(store.filePath(d)))) return { file, pull: false };
  // Changed outside since the import: take it in, unless the app changed the document too.
  return (await store.history(d.id)).undo.length ? null : { file, pull: true };
}

/**
 * Whether `d`, an old import never changed here, merely duplicates another document already bound to its
 * original (opened again since, from its folder): it can go, leaving that one.
 */
async function isDuplicate(store: DocumentStore, d: DocMeta): Promise<boolean> {
  if (d.source.kind !== "import" || d.source.convertedFrom) return false;
  const other = await store.findLinked(d.source.originalPath).catch(() => null);
  return Boolean(other && other.id !== d.id && !other.backupOf) && (await store.history(d.id)).undo.length === 0;
}

/** Take a document out of the workspace with its backups (its file, if any, stays). */
async function drop(store: DocumentStore, id: string) {
  for (const b of (await store.list()).filter((x) => x.backupOf === id)) await store.remove(b.id);
  await store.remove(id);
}

export async function migrateToFolder(store: DocumentStore): Promise<MigrationResult> {
  if (await readFlag(store)) return { moved: 0, rebound: 0, failed: [], skipped: true };
  const folder = await store.filesFolder();
  if (!folder) return { moved: 0, rebound: 0, failed: [], skipped: true };

  const docs = (await store.list()).filter((d) => !d.backupOf && !d.external && !d.link);
  const failed: string[] = [];
  let moved = 0;
  let rebound = 0;
  if (docs.length) {
    await backupMetadata(store);
    const dir = path.join(folder, MIGRATION_DIR);
    for (const d of docs) {
      try {
        const original = await originalOf(store, d);
        if (original) {
          await store.bindToFile(d.id, original.file, { pull: original.pull });
          rebound++;
        } else if (await isDuplicate(store, d)) {
          await drop(store, d.id);
          rebound++;
        } else {
          await store.bindToNewFile(d.id, dir);
          moved++;
        }
      } catch (error) {
        failed.push(`${d.name}：${(error as Error).message}`);
      }
    }
  }
  await writeFlag(store, { version: VERSION, at: new Date().toISOString(), moved, rebound, failed, repairNoticed: true });
  return { moved, rebound, failed };
}

/**
 * Once, after version 1 of the migration: imports it copied into 「从旧版迁移」 though their original
 * was still there go back to the original; the copy goes to the trash when unchanged since (else it
 * stays, named in `kept`).
 */
export async function repairMigration(store: DocumentStore, trash: (file: string) => Promise<void>): Promise<RepairResult> {
  const flag = await readFlag(store);
  if (!flag || (flag.version ?? 1) >= VERSION) return { rebound: 0, kept: [], skipped: true };
  const dirs = (await store.knownFolders()).map((k) => path.join(k, MIGRATION_DIR));
  const kept: string[] = [];
  let rebound = 0;
  for (const d of await store.list()) {
    if (d.backupOf || d.external || !d.link || d.link.missing) continue;
    const copy = d.link.path;
    if (!dirs.some((m) => isInside(m, copy))) continue;
    const original = await originalOf(store, d);
    const duplicate = !original && (await isDuplicate(store, d));
    if (!original && !duplicate) continue;
    // Unchanged since the migration: neither the copy (edited in Excel, say) nor the document here.
    const unchanged = (await fileSignature(copy).catch(() => null)) === d.link.sig && (await fileSignature(store.filePath(d))) === d.link.sig;
    if (!unchanged) {
      kept.push(path.basename(copy));
      continue;
    }
    try {
      await trash(copy);
    } catch {
      kept.push(path.basename(copy));
      continue;
    }
    // Back to its original; or, when another document already is, this one goes.
    if (original) await store.bindToFile(d.id, original.file, { pull: original.pull });
    else await drop(store, d.id);
    rebound++;
  }
  await writeFlag(store, { ...flag, version: VERSION, rebound, kept, repairNoticed: rebound === 0 && kept.length === 0 });
  return { rebound, kept };
}

/**
 * Once: what the migration did, so the user learns what 「从旧版迁移」 holds (and that copies made by
 * its first version went back to their originals). Null when there is nothing (left) to tell.
 */
export async function takeMigrationNotice(store: DocumentStore): Promise<{ moved: number; rebound: number; kept: string[] } | null> {
  const flag = await readFlag(store);
  if (!flag) return null;
  const moved = !flag.noticed ? (flag.moved ?? 0) : 0;
  const repaired = !flag.repairNoticed;
  const rebound = repaired ? (flag.rebound ?? 0) : 0;
  const kept = repaired ? (flag.kept ?? []) : [];
  if (!moved && !rebound && !kept.length) return null;
  await writeFlag(store, { ...flag, noticed: true, repairNoticed: true });
  return { moved, rebound, kept };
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
