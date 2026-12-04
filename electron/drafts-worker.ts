// Spreadsheet work (parsing, draft replay, diffs, saving) runs here, off the Electron main
// thread, so a 2 s parse or a 5 s save never freezes the window. Requests come from
// drafts-client.ts as { id, method, args } and are answered with { id, ok, value | message }.
import path from "node:path";
import { parentPort, workerData } from "node:worker_threads";
import { DocumentStore, fileSignature, type DocChange, type DocMeta } from "../agent/lib/document-store";
import { draftOpSchema } from "../agent/lib/drafts/ops";
import type { DraftStore } from "../agent/lib/drafts/store";
import { DraftService } from "../agent/lib/drafts/service";
import { findSheet, readWorkbook } from "../agent/lib/formats/excel/read";
import { gridToCsv } from "../agent/lib/formats/excel/write";
import { WordDraftService } from "../agent/lib/drafts/word-service";
import { blockRenames, renameWordOp, type WordOp, wordOpSchema, type WordRenames } from "../agent/lib/drafts/word-ops";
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
 * file that changed under it. null when there is a draft. With `ifSig`, also null when the document's
 * file no longer has that signature (e.g. an AI edit was saved since the caller looked).
 */
async function overwriteIfNoDraft<Op>(
  ds: DraftStore<Op>,
  docId: string,
  sourcePath: string,
  change: Omit<DocChange, "at">,
  ext?: string,
  ifSig?: string,
): Promise<DocMeta | null> {
  const draft = await ds.read(docId);
  if (draft?.entries.length) return null;
  let meta: DocMeta | null = null;
  await ds.removeIfUnchanged(docId, draft?.version, async () => {
    if (ifSig !== undefined && (await fileSignature(store.filePath(await store.get(docId)))) !== ifSig) return;
    meta = await store.overwrite(docId, sourcePath, change, { ext });
  });
  return meta;
}

/**
 * Manual edits are written to the file in batches: each one lands in the draft at once (the preview
 * shows it), and the file is saved once the user pauses — one history entry for the whole batch.
 */
const SAVE_AFTER_MS = 1500;
const timers = new Map<string, NodeJS.Timeout>();
const flushing = new Map<string, Promise<void>>();

function schedule(docId: string) {
  clearTimeout(timers.get(docId));
  timers.set(
    docId,
    setTimeout(() => void flush(docId).catch((e) => console.error("[doc-studio] saving edits:", e)), SAVE_AFTER_MS),
  );
}

/**
 * Per document, manual edits, saves of them and file replacements run one at a time: a Word save
 * renumbers the blocks, so an edit must not translate its ids before a save and land after it.
 */
const locks = new Map<string, Promise<unknown>>();
function serial<T>(docId: string, fn: () => Promise<T>): Promise<T> {
  const run = (locks.get(docId) ?? Promise.resolve()).then(fn);
  const tail = run.catch(() => {});
  locks.set(docId, tail);
  void tail.then(() => locks.get(docId) === tail && locks.delete(docId));
  return run;
}

/** Write pending manual edits of `docId` now (a no-op when there are none). */
async function flush(docId: string): Promise<void> {
  clearTimeout(timers.get(docId));
  timers.delete(docId);
  // Marked as saving at once (previews wait for it); runs after the manual edits already sent.
  const p = serial(docId, async () => {
    const meta = await store.get(docId).catch(() => null);
    const s = meta?.format === "excel" ? drafts : meta?.format === "word" ? word : null;
    if (!s) return;
    const d = await s.drafts.read(docId);
    if (!d?.entries.length) return;
    if (s === word) await persistWord(docId);
    else await s.persist(docId);
  });
  flushing.set(docId, p);
  try {
    await p;
  } finally {
    if (flushing.get(docId) === p) flushing.delete(docId);
  }
}

/**
 * Block ids of Word documents change when their edits are saved: the file read back numbers its
 * blocks by position (an inserted paragraph's `n…` id becomes `b11`, the blocks after it move up by
 * one). Per document, the renames of each save, oldest first (null: not known, the blocks didn't
 * line up). The preview says how many it has seen (`gen`), so an edit made on ids from before a save
 * is translated instead of landing on whatever block has that id now.
 */
const wordRenames = new Map<string, WordRenames[]>();
const wordGen = (docId: string) => wordRenames.get(docId)?.length ?? 0;

/** Warnings of saves of manual edits, until a preview takes them (see wordPreview). */
const wordNotices = new Map<string, string[]>();

async function persistWord(docId: string): Promise<void> {
  const loaded = await word.load(docId);
  const before = loaded.current.map((b) => b.id);
  const saved = loaded.initial.blocks.map((b) => b.id);
  // What the save did that the user should know (tracked changes accepted): shown with the next preview.
  const warnings = await word.persist(docId);
  if (warnings.length) wordNotices.set(docId, [...new Set([...(wordNotices.get(docId) ?? []), ...warnings])]);
  const after = (await word.load(docId)).current.map((b) => b.id);
  // Blocks the edits deleted are marked in the map: their ids are other blocks' from here on.
  const map = blockRenames(before, after, saved);
  if (map !== undefined) wordRenames.set(docId, [...(wordRenames.get(docId) ?? []), map]);
}

/**
 * Run `fn`, which replaces a Word document's file another way (undo, redo, restore, an edit saved in
 * Word): its blocks are numbered again with no known renames, so edits made on the ids from before
 * are refused instead of landing on another block. Previews wait for it (see wordPreview).
 */
async function renumberWord<T>(docId: string, fn: () => Promise<T>): Promise<T> {
  if ((await store.get(docId).catch(() => null))?.format !== "word") return fn();
  const p = serial(docId, async () => {
    const out = await fn();
    // Only a replaced file is numbered again: null / a throw means nothing was replaced (e.g. it has a draft).
    if (out != null) wordRenames.set(docId, [...(wordRenames.get(docId) ?? []), null]);
    return out;
  });
  const done = p.then(
    () => {},
    () => {},
  );
  replacing.set(docId, done);
  try {
    return await p;
  } finally {
    if (replacing.get(docId) === done) replacing.delete(docId);
  }
}
/** Word documents whose file is being replaced by renumberWord. */
const replacing = new Map<string, Promise<void>>();

/** `ops` with the block ids of generation `gen` translated to today's. */
function renameWordOps(docId: string, ops: WordOp[], gen: number): WordOp[] {
  const maps = (wordRenames.get(docId) ?? []).slice(gen);
  return ops.map((op) => {
    const renamed = renameWordOp(op, maps);
    if (!renamed) throw new Error("文档刚刚保存过、段落有变化，这次修改没有生效，请再试一次");
    return renamed;
  });
}

/** Every document with changes not yet in its file (pending edits, or left over from a crash). */
async function flushAll(): Promise<void> {
  // Word and spreadsheet drafts share the drafts folder: one summary lists both.
  const ids = new Set([...timers.keys(), ...Object.keys(await drafts.drafts.summary())]);
  for (const id of ids) await flush(id).catch((e) => console.error("[doc-studio] saving edits:", e));
}

const api = {
  preview: (docId: string, sheet?: string) => drafts.preview(docId, sheet),
  rows: (docId: string, sheet: string, from: number, to: number) => drafts.rows(docId, sheet, from, to),
  find: (docId: string, sheet: string, query: string, opts: { matchCase?: boolean; whole?: boolean }) => drafts.find(docId, sheet, query, opts),
  filterValues: (docId: string, sheet: string, col: number) => drafts.filterValues(docId, sheet, col),
  suggestions: (docId: string, sheet?: string) => drafts.suggestions(docId, sheet),
  /** A manual edit from the spreadsheet or document preview; ops are validated here. Returns the entry id. */
  apply: async (docId: string, label: string, ops: unknown, gen?: number) => {
    // In turn with saves (which rename Word blocks): the ids are translated with every rename before it.
    // Queued before anything is awaited: an undo sent right after this edit must find it in the draft
    // (its flush queues behind it), not overtake it.
    const { entry } = await serial<{ entry: { id: string } }>(docId, async () =>
      (await serviceFor(docId)) === word
        ? word.addEntry(
            docId,
            { author: "user", label, ops: renameWordOps(docId, wordOpSchema.array().min(1).parse(ops), typeof gen === "number" ? gen : wordGen(docId)) },
            { persist: false },
          )
        : drafts.addEntry(docId, { author: "user", label, ops: draftOpSchema.array().min(1).parse(ops) }, { persist: false }),
    );
    schedule(docId);
    return entry.id;
  },
  flush: (docId: string) => flush(docId),
  flushAll,
  /** Undo / redo walk the document's history (every change is saved as it is made). */
  undo: async (docId: string) => {
    await flush(docId);
    const s = await serviceFor(docId);
    // A spreadsheet's manual edits saved together are taken back one at a time (see undoHistory).
    return s === word
      ? renumberWord(docId, () => undoHistory(store, word.drafts, docId))
      : undoHistory(store, drafts.drafts, docId, (id, steps, out) => drafts.replaySteps(id, steps, out));
  },
  redo: async (docId: string) => {
    await flush(docId);
    const s = await serviceFor(docId);
    return s === word ? renumberWord(docId, () => redoHistory(store, word.drafts, docId)) : redoHistory(store, drafts.drafts, docId);
  },
  /** Delete the draft with its history (the document is being removed). */
  drop: async (docId: string) => {
    clearTimeout(timers.get(docId));
    timers.delete(docId);
    await flushing.get(docId)?.catch(() => {});
    return (await serviceFor(docId)).drop(docId);
  },
  restoreBackup: async (docId: string, backupId: string) => {
    await flush(docId);
    const s = await serviceFor(docId);
    return s === word
      ? renumberWord(docId, () => restoreBackup(store, word.drafts, docId, backupId))
      : restoreBackup(store, drafts.drafts, docId, backupId);
  },
  summary: () => drafts.drafts.summary(),
  /** `gen`: the block ids it shows are those after this many saves of manual edits (see wordRenames). */
  wordPreview: async (docId: string) => {
    for (;;) {
      // A save or file replacement in progress may already show in the file before its renames are
      // recorded: wait for it, and read again when one ran meanwhile.
      await flushing.get(docId)?.catch(() => {});
      await replacing.get(docId);
      const gen = wordGen(docId);
      const preview = await word.preview(docId);
      if (gen !== wordGen(docId) || flushing.has(docId) || replacing.has(docId)) continue;
      const notices = wordNotices.get(docId);
      wordNotices.delete(docId);
      return { ...preview, gen, renames: wordRenames.get(docId) ?? [], ...(notices ? { notices } : {}) };
    }
  },
  /** Side-by-side comparison (Word: whole document; Excel: one sheet). */
  compare: async (spec: CompareSpec, sheet?: string) => {
    const id = spec.kind === "draft" ? spec.docId : spec.rightId;
    return (await store.get(id)).format === "word" ? compare.word(spec) : compare.excel(spec, sheet);
  },
  compareRows: (side: CompareSide, sheet: string, from: number, to: number) => compare.rows(side, sheet, from, to),
  /** Write the document as previewed (draft included) to `<dir>/<stem>.<ext>`; returns that path. */
  render: async (docId: string, dir: string, stem: string) => {
    await flush(docId);
    return (await (await serviceFor(docId)).render(docId, (ext) => path.join(dir, `${stem}.${ext}`))).path;
  },
  /** The draft's version, or null when the document has no unsaved changes. */
  draftVersion: async (docId: string) => {
    await flush(docId);
    const d = await (await serviceFor(docId)).drafts.read(docId);
    return d?.entries.length ? d.version : null;
  },
  /** Overwrite the document with an external edit unless it has a draft (see overwriteIfNoDraft); null if it has one. */
  overwriteIfNoDraft: async (docId: string, sourcePath: string, change: Omit<DocChange, "at">, ext?: string, ifSig?: string) => {
    await flush(docId);
    const s = await serviceFor(docId);
    return s === word
      ? renumberWord(docId, () => overwriteIfNoDraft(word.drafts, docId, sourcePath, change, ext, ifSig))
      : overwriteIfNoDraft(drafts.drafts, docId, sourcePath, change, ext, ifSig);
  },
  /** Throws if the file at `filePath` isn't a readable document of its type (e.g. still being written). */
  validate: async (filePath: string) => {
    const ext = path.extname(filePath).toLowerCase();
    if (ext === ".docx") await readDocx(filePath);
    else if ([".xlsx", ".xlsm", ".xls", ".csv"].includes(ext)) await readWorkbook(filePath);
  },
  /** One sheet of the saved file as CSV text (for "save as CSV"). */
  sheetCsv: async (docId: string, sheet?: string) => {
    await flush(docId);
    return gridToCsv(findSheet(await readWorkbook(store.filePath(await store.get(docId))), sheet).rows);
  },
};

// Changes left in a draft by a crash or a quit mid-batch go into their files.
void flushAll().catch(() => {});

export type DraftsApi = typeof api;

parentPort!.on("message", async ({ id, method, args }: { id: number; method: keyof DraftsApi; args: unknown[] }) => {
  try {
    const value = await (api[method] as (...a: unknown[]) => unknown)(...args);
    parentPort!.postMessage({ id, ok: true, value });
  } catch (error) {
    parentPort!.postMessage({ id, ok: false, message: (error as Error)?.message ?? String(error) });
  }
});
