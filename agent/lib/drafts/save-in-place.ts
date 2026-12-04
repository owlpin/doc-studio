import { randomBytes } from "node:crypto";
import { rm } from "node:fs/promises";
import path from "node:path";
import type { DocChange, DocHistory, DocMeta, DocumentStore, HistoryStep } from "../document-store";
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
  /** The change's steps, when it is several (see HistoryStep): undo then takes it back one at a time. */
  steps?: HistoryStep[],
): Promise<{ meta: DocMeta; warnings: string[] } | null> {
  const tmp = path.join(path.dirname(m.path), `save-${randomBytes(4).toString("hex")}.${ext}`);
  try {
    const warnings = await write(tmp);
    let meta = m.meta;
    const saved = await drafts.removeIfUnchanged(m.meta.id, m.draft?.version, async () => {
      meta = await docs.overwrite(m.meta.id, tmp, change, { ext, steps });
    });
    return saved ? { meta, warnings } : null;
  } finally {
    await rm(tmp, { force: true });
  }
}

/**
 * After an edit: a note for the AI when the document's original on the computer was changed elsewhere
 * and not pulled in (the copy it edits had unsaved changes). The user decides which side to keep.
 */
export async function outsideChangeNote(docs: DocumentStore, docId: string): Promise<string[]> {
  const link = await docs.readLink(docId).catch(() => null);
  return link?.outsideChanged
    ? ["电脑上的原文件在别处被修改过，和这里的副本不一致：请提醒用户在预览上方选择「更新副本」或保存覆盖原文件"]
    : [];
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
  if (backup.backupOf !== docId) throw new Error("这不是该文档的变更记录");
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
  const summary = backup.change?.kind === "mark" ? `恢复到标记「${backup.change.summary}」` : `恢复为 ${historyTime(backup.createdAt)} 之前的内容`;
  return putBack(docs, drafts, docId, backupId, { kind: "restore", summary });
}

/**
 * Writes the content of backup `backupId` with `steps` replayed on it to `outPath(ext)` (the extension
 * it chose); returns that path and extension.
 */
export type ReplaySteps = (backupId: string, steps: HistoryStep[], outPath: (ext: string) => string) => Promise<{ path: string; ext: string }>;

/**
 * Undo the latest change: back to the content before it. The undo is recorded too, and redo takes
 * it back. Undoing again goes further back (undos themselves are not undone by undo). With `replay`,
 * a change made of several steps (manual edits saved together) is taken back one step at a time: the
 * content becomes the backup with all but its last step replayed, and the change stays on the undo
 * stack with the steps left.
 */
export async function undoHistory<Op>(docs: DocumentStore, drafts: DraftStore<Op>, docId: string, replay?: ReplaySteps): Promise<DocMeta> {
  const h = await docs.history(docId);
  const target = h.undo.at(-1);
  if (!target) throw new Error("没有可以撤销的修改");
  const steps = replay ? await docs.readSteps(target) : null;
  if (replay && steps) return undoStep(docs, drafts, docId, target, steps, replay);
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

/** Take back the last of the steps of the change on backup `target` (see undoHistory). */
async function undoStep<Op>(
  docs: DocumentStore,
  drafts: DraftStore<Op>,
  docId: string,
  target: string,
  steps: HistoryStep[],
  replay: ReplaySteps,
): Promise<DocMeta> {
  const draft = await drafts.read(docId);
  if (draft?.entries.length) throw unsaved();
  const keep = steps.slice(0, -1);
  const last = steps.at(-1)!;
  const dir = path.dirname(docs.filePath(await docs.get(docId)));
  const tag = randomBytes(4).toString("hex");
  const out = await replay(target, keep, (ext) => path.join(dir, `undo-${tag}.${ext}`));
  try {
    let meta: DocMeta | undefined;
    await drafts.removeIfUnchanged(docId, draft?.version, async () => {
      // The change stays on the undo stack (with the steps left); what it replaced goes on redo.
      meta = await docs.overwrite(docId, out.path, { kind: "undo", summary: `撤销：${last.label}` }, {
        ext: out.ext,
        stack: (cur, b) => ({ undo: cur.undo, redo: [...cur.redo, b] }),
      });
      await docs.keepSteps(target, keep);
    });
    if (!meta) throw unsaved();
    return meta;
  } finally {
    await rm(out.path, { force: true });
  }
}
