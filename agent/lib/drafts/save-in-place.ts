import { randomBytes } from "node:crypto";
import { rm } from "node:fs/promises";
import path from "node:path";
import type { DocChange, DocHistory, DocMeta, DocumentStore } from "../document-store";
import type { DraftFile } from "./ops";
import type { DraftStore } from "./store";

/**
 * Write the draft to a temp file next to the document, then — only if the draft didn't change
 * meanwhile — save it over the document (backing up the old file, which records `change`) and clear
 * the draft, under the draft's lock. Resolves to null when the draft changed during the write: the
 * document is left untouched and the draft kept (its new entries were made against the old file).
 */
export async function saveInPlace<Op>(
  docs: DocumentStore,
  drafts: DraftStore<Op>,
  m: { meta: DocMeta; path: string; draft: DraftFile<Op> | null },
  write: (outPath: string) => Promise<string[]>,
  change: Omit<DocChange, "at">,
  ext: string = m.meta.ext,
): Promise<{ meta: DocMeta; warnings: string[] } | null> {
  const tmp = path.join(path.dirname(m.path), `save-${randomBytes(4).toString("hex")}.${ext}`);
  try {
    const warnings = await write(tmp);
    let meta = m.meta;
    const saved = await drafts.removeIfUnchanged(m.meta.id, m.draft?.version, async () => {
      meta = await docs.overwrite(m.meta.id, tmp, change, { ext });
    });
    return saved ? { meta, warnings } : null;
  } finally {
    await rm(tmp, { force: true });
  }
}

/**
 * Replace the document's file with `sourcePath` (the old file kept as a backup, recording `change`) only
 * if it has no draft — checked and done under the draft's lock, so a draft added meanwhile is never made
 * against a file that changed under it. null when there is a draft.
 */
export async function overwriteIfNoDraft<Op>(
  docs: DocumentStore,
  drafts: DraftStore<Op>,
  docId: string,
  sourcePath: string,
  change: Omit<DocChange, "at">,
  ext?: string,
): Promise<DocMeta | null> {
  const draft = await drafts.read(docId);
  if (draft?.entries.length) return null;
  let meta: DocMeta | null = null;
  await drafts.removeIfUnchanged(docId, draft?.version, async () => {
    meta = await docs.overwrite(docId, sourcePath, change, { ext });
  });
  return meta;
}

const unsaved = () => new Error("还有没写入文件的修改，请稍后再试");

/**
 * Put backup `backupId` (an earlier state of `docId`) back as the document's content, recorded as a
 * change of kind `change.kind` (so it shows in the history and can itself be undone). Refused while
 * the document has a draft: it was made against the current file.
 */
async function putBack<Op>(
  docs: DocumentStore,
  drafts: DraftStore<Op>,
  docId: string,
  backupId: string,
  change: Omit<DocChange, "at">,
  stack?: (h: DocHistory, newBackup: string) => DocHistory,
): Promise<DocMeta> {
  const backup = await docs.get(backupId);
  if (backup.backupOf !== docId) throw new Error("这不是该文档的历史记录");
  const draft = await drafts.read(docId);
  if (draft?.entries.length) throw unsaved();
  let meta: DocMeta | undefined;
  // Under the draft's lock, and only if no change arrived since the check above.
  await drafts.removeIfUnchanged(docId, draft?.version, async () => {
    meta = await docs.overwrite(docId, docs.filePath(backup), change, { ext: backup.ext, stack });
  });
  if (!meta) throw unsaved();
  return meta;
}

/** "12/3 14:20" */
export function historyTime(iso: string): string {
  return new Date(iso).toLocaleString("zh-CN", { month: "numeric", day: "numeric", hour: "2-digit", minute: "2-digit" });
}

/** 恢复此版本: the content of a history entry becomes the document's content again (a new change). */
export async function restoreBackup<Op>(docs: DocumentStore, drafts: DraftStore<Op>, docId: string, backupId: string): Promise<DocMeta> {
  const backup = await docs.get(backupId);
  return putBack(docs, drafts, docId, backupId, { kind: "restore", summary: `恢复为 ${historyTime(backup.createdAt)} 之前的内容` });
}

/**
 * Undo the latest change: back to the content before it. The undo is recorded too, and redo takes
 * it back. Undoing again goes further back (undos themselves are not undone by undo).
 */
export async function undoHistory<Op>(docs: DocumentStore, drafts: DraftStore<Op>, docId: string): Promise<DocMeta> {
  const h = await docs.history(docId);
  const target = h.undo.at(-1);
  if (!target) throw new Error("没有可以撤销的修改");
  const undone = (await docs.get(target)).change?.summary.replace(/^重做：/, "");
  return putBack(docs, drafts, docId, target, { kind: "undo", summary: undone ? `撤销：${undone}` : "撤销" }, (cur, b) => ({
    undo: cur.undo.filter((id) => id !== target),
    redo: [...cur.redo, b],
  }));
}

/** Redo what the last undo took back. */
export async function redoHistory<Op>(docs: DocumentStore, drafts: DraftStore<Op>, docId: string): Promise<DocMeta> {
  const h = await docs.history(docId);
  const target = h.redo.at(-1);
  if (!target) throw new Error("没有可以重做的修改");
  const redone = (await docs.get(target)).change?.summary.replace(/^撤销：/, "");
  return putBack(docs, drafts, docId, target, { kind: "redo", summary: redone ? `重做：${redone}` : "重做" }, (cur, b) => ({
    undo: [...cur.undo, b],
    redo: cur.redo.filter((id) => id !== target),
  }));
}
