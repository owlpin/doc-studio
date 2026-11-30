import { randomBytes } from "node:crypto";
import { rm } from "node:fs/promises";
import path from "node:path";
import type { DocMeta, DocumentStore } from "../document-store";
import type { DraftFile } from "./ops";
import type { DraftStore } from "./store";

/**
 * Write the draft to a temp file next to the document, then — only if the draft didn't change
 * meanwhile — save it over the document (backing up the old file) and clear the draft, under
 * the draft's lock. A draft changed during the write is kept and the document left untouched:
 * its new entries were made against the old file.
 */
export async function saveInPlace<Op>(
  docs: DocumentStore,
  drafts: DraftStore<Op>,
  m: { meta: DocMeta; path: string; draft: DraftFile<Op> | null },
  write: (outPath: string) => Promise<string[]>,
): Promise<{ meta: DocMeta; warnings: string[] }> {
  const tmp = path.join(path.dirname(m.path), `save-${randomBytes(4).toString("hex")}.${m.meta.ext}`);
  try {
    const warnings = await write(tmp);
    let meta = m.meta;
    const saved = await drafts.removeIfUnchanged(m.meta.id, m.draft?.version, async () => {
      meta = await docs.overwrite(m.meta.id, tmp);
    });
    if (!saved) throw new Error("保存期间草稿又有了新的修改，文件未保存，请检查后再保存一次");
    return { meta, warnings };
  } finally {
    await rm(tmp, { force: true });
  }
}

/**
 * Put backup `backupId` (kept by an earlier save of `docId`) back as the document's content. The
 * content being replaced is itself backed up, so a restore can be undone the same way. Refused
 * while the document has unsaved changes: they were made against the current file.
 */
export async function restoreBackup<Op>(docs: DocumentStore, drafts: DraftStore<Op>, docId: string, backupId: string): Promise<DocMeta> {
  const backup = await docs.get(backupId);
  if (backup.backupOf !== docId) throw new Error("这不是该文档的备份");
  const unsaved = new Error("有未保存的修改：请先保存或放弃，再恢复备份");
  const draft = await drafts.read(docId);
  if (draft?.entries.length) throw unsaved;
  let meta: DocMeta | undefined;
  // Under the draft's lock, and only if no change arrived since the check above.
  await drafts.removeIfUnchanged(docId, draft?.version, async () => {
    meta = await docs.overwrite(docId, docs.filePath(backup));
  });
  if (!meta) throw unsaved;
  return meta;
}
