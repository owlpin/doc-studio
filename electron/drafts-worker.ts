// Spreadsheet work (parsing, draft replay, diffs, saving) runs here, off the Electron main
// thread, so a 2 s parse or a 5 s save never freezes the window. Requests come from
// drafts-client.ts as { id, method, args } and are answered with { id, ok, value | message }.
import { parentPort, workerData } from "node:worker_threads";
import { DocumentStore } from "../agent/lib/document-store";
import { draftOpSchema } from "../agent/lib/drafts/ops";
import { RecipeStore, recipeFromDraft } from "../agent/lib/drafts/recipes";
import { DraftService } from "../agent/lib/drafts/service";
import { findSheet, readWorkbook } from "../agent/lib/formats/excel/read";
import { gridToCsv } from "../agent/lib/formats/excel/write";
import { wordOpSchema } from "../agent/lib/drafts/word-ops";
import { WordDraftService } from "../agent/lib/drafts/word-service";

const store = new DocumentStore((workerData as { root: string }).root);
const drafts = new DraftService(store, (p) => readWorkbook(p, { persist: true }));
const recipes = new RecipeStore(store.root);
const word = new WordDraftService(store);

/** The draft service for a document's format. */
async function serviceFor(docId: string) {
  return (await store.get(docId)).format === "word" ? word : drafts;
}

const api = {
  preview: (docId: string, sheet?: string) => drafts.preview(docId, sheet),
  rows: (docId: string, sheet: string, from: number, to: number) => drafts.rows(docId, sheet, from, to),
  /** A manual edit from the preview; ops are validated here, against the document's format. */
  apply: async (docId: string, label: string, ops: unknown) => {
    if ((await serviceFor(docId)) === word)
      return (await word.addEntry(docId, { author: "user", label, ops: wordOpSchema.array().min(1).parse(ops) })).entry.id;
    return (await drafts.addEntry(docId, { author: "user", label, ops: draftOpSchema.array().min(1).parse(ops) })).entry.id;
  },
  undo: async (docId: string) => (await serviceFor(docId)).undo(docId),
  redo: async (docId: string) => (await serviceFor(docId)).redo(docId),
  accept: async (docId: string) => (await serviceFor(docId)).accept(docId),
  reject: async (docId: string, entryId?: string, blockId?: string) => {
    const s = await serviceFor(docId);
    return s === word ? word.reject(docId, entryId, blockId) : drafts.reject(docId, entryId);
  },
  discard: async (docId: string) => (await serviceFor(docId)).discard(docId),
  commit: async (docId: string, name?: string) => (await serviceFor(docId)).commit(docId, name),
  summary: () => drafts.drafts.summary(),
  recipeSave: async (docId: string, name: string) => {
    const { steps, skipped, source } = await recipeFromDraft(drafts, docId);
    const r = await recipes.save({ name: name.trim(), source, steps });
    return { name: r.name, steps: r.steps.length, skipped };
  },
  wordPreview: (docId: string) => word.preview(docId),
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
