// Spreadsheet work (parsing, draft replay, diffs, saving) runs here, off the Electron main
// thread, so a 2 s parse or a 5 s save never freezes the window. Requests come from
// drafts-client.ts as { id, method, args } and are answered with { id, ok, value | message }.
import { parentPort, workerData } from "node:worker_threads";
import { DocumentStore } from "../agent/lib/document-store";
import type { DraftOp } from "../agent/lib/drafts/ops";
import { RecipeStore, recipeFromDraft } from "../agent/lib/drafts/recipes";
import { DraftService } from "../agent/lib/drafts/service";
import { findSheet, readWorkbook } from "../agent/lib/formats/excel/read";
import { gridToCsv } from "../agent/lib/formats/excel/write";
import { previewBlocks, previewImages } from "../agent/lib/formats/word/preview";
import { readDocx } from "../agent/lib/formats/word/read";

const store = new DocumentStore((workerData as { root: string }).root);
const drafts = new DraftService(store, (p) => readWorkbook(p, { persist: true }));
const recipes = new RecipeStore(store.root);

const api = {
  preview: (docId: string, sheet?: string) => drafts.preview(docId, sheet),
  rows: (docId: string, sheet: string, from: number, to: number) => drafts.rows(docId, sheet, from, to),
  apply: async (docId: string, label: string, ops: DraftOp[]) =>
    (await drafts.addEntry(docId, { author: "user", label, ops })).entry.id,
  undo: (docId: string) => drafts.undo(docId),
  redo: (docId: string) => drafts.redo(docId),
  accept: (docId: string) => drafts.accept(docId),
  reject: (docId: string, entryId?: string) => drafts.reject(docId, entryId),
  discard: (docId: string) => drafts.discard(docId),
  commit: (docId: string, name?: string) => drafts.commit(docId, name),
  summary: () => drafts.drafts.summary(),
  recipeSave: async (docId: string, name: string) => {
    const { steps, skipped, source } = await recipeFromDraft(drafts, docId);
    const r = await recipes.save({ name: name.trim(), source, steps });
    return { name: r.name, steps: r.steps.length, skipped };
  },
  wordPreview: async (docId: string) => {
    const path = store.filePath(await store.get(docId));
    const doc = await readDocx(path);
    return {
      blocks: previewBlocks(doc.blocks),
      images: await previewImages(path, doc.blocks),
      diff: null,
      draft: { mode: "clean" as const, entries: [], canUndo: false, canRedo: false },
    };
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
