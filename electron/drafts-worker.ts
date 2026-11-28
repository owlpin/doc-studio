// Spreadsheet work (parsing, draft replay, diffs, saving) runs here, off the Electron main
// thread, so a 2 s parse or a 5 s save never freezes the window. Requests come from
// drafts-client.ts as { id, method, args } and are answered with { id, ok, value | message }.
import path from "node:path";
import { parentPort, workerData } from "node:worker_threads";
import { DocumentStore } from "../agent/lib/document-store";
import { applyRecipe, applyRecipeToMany, matchRecipes, RecipeStore, recipeFits, recipeFromDraft } from "../agent/lib/drafts/recipes";
import { DraftService } from "../agent/lib/drafts/service";
import { findSheet, readWorkbook } from "../agent/lib/formats/excel/read";
import { gridToCsv } from "../agent/lib/formats/excel/write";
import { WordDraftService } from "../agent/lib/drafts/word-service";
import { CompareService, type CompareSide, type CompareSpec } from "../agent/lib/compare/service";
import { readDocx } from "../agent/lib/formats/word/read";

const store = new DocumentStore((workerData as { root: string }).root);
const drafts = new DraftService(store, (p) => readWorkbook(p, { persist: true }));
const recipes = new RecipeStore(store.root);
const word = new WordDraftService(store);
const compare = new CompareService(drafts, word);

/** The draft service for a document's format. */
async function serviceFor(docId: string) {
  return (await store.get(docId)).format === "word" ? word : drafts;
}

const api = {
  preview: (docId: string, sheet?: string) => drafts.preview(docId, sheet),
  rows: (docId: string, sheet: string, from: number, to: number) => drafts.rows(docId, sheet, from, to),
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
  recipeList: () => recipes.list(),
  /** Spreadsheets the recipe fits (newest first, at most 200 checked), with what would stop a batch run. */
  recipeTargets: async (id: string) => {
    const r = await recipes.get(id);
    const docs = (await store.list()).filter((d) => d.format === "excel").sort((a, b) => b.createdAt.localeCompare(a.createdAt)).slice(0, 200);
    const out: { docId: string; name: string; sheet: string; createdAt: string; blocked?: string }[] = [];
    for (const d of docs) {
      try {
        const m = await drafts.load(d.id);
        const sheet = recipeFits(r, m.current);
        if (!sheet) continue;
        const blocked = m.pending.length ? "有待确认的 AI 修改" : m.draft?.entries.length ? "有未保存的修改" : undefined;
        out.push({ docId: d.id, name: d.name, sheet, createdAt: d.createdAt, ...(blocked ? { blocked } : {}) });
      } catch {
        // unreadable workbook: not a target
      }
    }
    return out;
  },
  recipeApplyMany: (id: string, docIds: string[], save: boolean) => applyRecipeToMany(drafts, recipes, id, docIds, { save }),
  recipeMatches: async (docId: string) => {
    const m = await drafts.load(docId);
    return matchRecipes(await recipes.all(), m.current, m.meta.name);
  },
  recipeRename: (id: string, name: string) => recipes.rename(id, name),
  recipeDelete: (id: string) => recipes.remove(id),
  recipeApply: async (docId: string, id: string, sheet?: string) => {
    const r = await applyRecipe(drafts, recipes, docId, id, sheet);
    return { name: r.recipe.name, status: r.entry.status, notes: r.notes };
  },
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
