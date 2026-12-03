// Spreadsheet work (parsing, draft replay, diffs, saving) runs here, off the Electron main
// thread, so a 2 s parse or a 5 s save never freezes the window. Requests come from
// drafts-client.ts as { id, method, args } and are answered with { id, ok, value | message }.
import path from "node:path";
import { parentPort, workerData } from "node:worker_threads";
import { DocumentStore, type DocChange, type DocMeta } from "../agent/lib/document-store";
import type { DraftStore } from "../agent/lib/drafts/store";
import { DraftService } from "../agent/lib/drafts/service";
import { findSheet, readWorkbook } from "../agent/lib/formats/excel/read";
import { gridToCsv } from "../agent/lib/formats/excel/write";
import { WordDraftService } from "../agent/lib/drafts/word-service";
import { redoHistory, restoreBackup, undoHistory } from "../agent/lib/drafts/save-in-place";
import { CompareService, type CompareSide, type CompareSpec } from "../agent/lib/compare/service";
import { readDocx } from "../agent/lib/formats/word/read";

const store = new DocumentStore((workerData as { root: string }).root);
const drafts = new DraftService(store, (p) => readWorkbook(p, { persist: true }), { autosave: true });
const word = new WordDraftService(store, undefined, { autosave: true });
const compare = new CompareService(drafts, word);

/** The draft service for a document's format. */
async function serviceFor(docId: string) {
  return (await store.get(docId)).format === "word" ? word : drafts;
}

/**
 * Replace the document's file with `sourcePath` (the old file kept as a backup) only if it has no draft —
 * checked and done under the draft's lock, so a draft the agent adds meanwhile is never made against a
 * file that changed under it. null when there is a draft.
 */
async function overwriteIfNoDraft<Op>(ds: DraftStore<Op>, docId: string, sourcePath: string, change: Omit<DocChange, "at">, ext?: string): Promise<DocMeta | null> {
  const draft = await ds.read(docId);
  if (draft?.entries.length) return null;
  let meta: DocMeta | null = null;
  await ds.removeIfUnchanged(docId, draft?.version, async () => {
    meta = await store.overwrite(docId, sourcePath, change, { ext });
  });
  return meta;
}

const api = {
  preview: (docId: string, sheet?: string) => drafts.preview(docId, sheet),
  rows: (docId: string, sheet: string, from: number, to: number) => drafts.rows(docId, sheet, from, to),
  suggestions: (docId: string, sheet?: string) => drafts.suggestions(docId, sheet),
  /** Undo / redo walk the document's history (every change is saved as it is made). */
  undo: async (docId: string) => {
    const s = await serviceFor(docId);
    return s === word ? undoHistory(store, word.drafts, docId) : undoHistory(store, drafts.drafts, docId);
  },
  redo: async (docId: string) => {
    const s = await serviceFor(docId);
    return s === word ? redoHistory(store, word.drafts, docId) : redoHistory(store, drafts.drafts, docId);
  },
  accept: async (docId: string, expected?: string[]) => {
    const s = await serviceFor(docId);
    // Refused when the pending changes differ from `expected` (what the user was shown).
    return s === word ? word.accept(docId, expected) : drafts.accept(docId, expected);
  },
  reject: async (docId: string, entryId?: string, blockId?: string) => {
    const s = await serviceFor(docId);
    return s === word ? word.reject(docId, entryId, blockId) : drafts.reject(docId, entryId);
  },
  /** Delete the draft with its history (the document is being removed). */
  drop: async (docId: string) => (await serviceFor(docId)).drop(docId),
  /** 创建副本: the document as it is now, as a new file of its own. */
  duplicate: async (docId: string, name?: string) => {
    const meta = await store.get(docId);
    if (meta.format !== "word" && meta.format !== "excel") return { meta: await store.duplicate(docId, name), warnings: [] as string[] };
    return (await serviceFor(docId)).duplicate(docId, name);
  },
  /** 标记此刻: the content as it is now, kept in the history under `label`. */
  mark: async (docId: string, label: string) => (await serviceFor(docId)).mark(docId, label),
  restoreBackup: async (docId: string, backupId: string) => {
    const s = await serviceFor(docId);
    return s === word ? restoreBackup(store, word.drafts, docId, backupId) : restoreBackup(store, drafts.drafts, docId, backupId);
  },
  summary: () => drafts.drafts.summary(),
  wordPreview: (docId: string) => word.preview(docId),
  /** Side-by-side comparison (Word: whole document; Excel: one sheet). */
  compare: async (spec: CompareSpec, sheet?: string) => {
    const id = spec.kind === "draft" ? spec.docId : spec.rightId;
    return (await store.get(id)).format === "word" ? compare.word(spec) : compare.excel(spec, sheet);
  },
  compareRows: (side: CompareSide, sheet: string, from: number, to: number) => compare.rows(side, sheet, from, to),
  /** Write the document as previewed (draft included) to `<dir>/<stem>.<ext>`; returns that path. */
  render: async (docId: string, dir: string, stem: string) =>
    (await (await serviceFor(docId)).render(docId, (ext) => path.join(dir, `${stem}.${ext}`))).path,
  /** The draft's version, or null when the document has no unsaved changes. */
  draftVersion: async (docId: string) => {
    const d = await drafts.drafts.read(docId);
    return d?.entries.length ? d.version : null;
  },
  /** Overwrite the document with an external edit unless it has a draft (see overwriteIfNoDraft); null if it has one. */
  overwriteIfNoDraft: async (docId: string, sourcePath: string, change: Omit<DocChange, "at">, ext?: string) => {
    const s = await serviceFor(docId);
    return s === word ? overwriteIfNoDraft(word.drafts, docId, sourcePath, change, ext) : overwriteIfNoDraft(drafts.drafts, docId, sourcePath, change, ext);
  },
  /** Throws if the file at `filePath` isn't a readable document of its type (e.g. still being written). */
  validate: async (filePath: string) => {
    const ext = path.extname(filePath).toLowerCase();
    if (ext === ".docx") await readDocx(filePath);
    else if ([".xlsx", ".xlsm", ".xls", ".csv"].includes(ext)) await readWorkbook(filePath);
  },
  /** One sheet of the saved file as CSV text (for "save as CSV"). */
  sheetCsv: async (docId: string, sheet?: string) =>
    gridToCsv(findSheet(await readWorkbook(store.filePath(await store.get(docId))), sheet).rows),
};

export type DraftsApi = typeof api;

parentPort!.on("message", async ({ id, method, args }: { id: number; method: keyof DraftsApi; args: unknown[] }) => {
  try {
    const value = await (api[method] as (...a: unknown[]) => unknown)(...args);
    parentPort!.postMessage({ id, ok: true, value });
  } catch (error) {
    parentPort!.postMessage({ id, ok: false, message: (error as Error)?.message ?? String(error) });
  }
});
