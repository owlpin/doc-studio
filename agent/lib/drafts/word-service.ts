import { randomBytes } from "node:crypto";
import { derivedName, type DocMeta, type DocumentStore } from "../document-store";
import type { Block, Para, WordDoc } from "../formats/word/model";
import { previewBlocks, previewImages } from "../formats/word/preview";
import { readDocx } from "../formats/word/read";
import { writeDocx } from "../formats/word/write";
import { canRedo, canUndo, discardDraft, redoDraft, startOver, undoDraft } from "./history";
import type { DraftEntry, DraftFile } from "./ops";
import type { DraftMode } from "./service";
import { outsideChangeNote, saveInPlace } from "./save-in-place";
import { DraftStore } from "./store";
import { applyWordOps, diffBlocks, type WordDiff } from "./word-engine";
import { blockRenames, type WordOp, type WordRenames } from "./word-ops";

export type WordMaterialized = {
  meta: DocMeta;
  path: string;
  draft: DraftFile<WordOp> | null;
  /** The saved document as parsed. */
  initial: WordDoc;
  /** Saved document + the draft's changes: what the agent and the preview see. */
  current: Block[];
};

export type WordEntryResult = {
  entry: DraftEntry<WordOp>;
  logs: string[];
  diff: WordDiff;
  after: Block[];
  warnings: string[];
  /**
   * Set when saving the change renumbered blocks (the file read back numbers them by position):
   * old id -> new id, or null when they aren't known. `diff` and `after` keep the ids from before.
   */
  renames?: WordRenames;
};

const KEEP_DOCS = 4;

function replay(base: Block[], entries: DraftEntry<WordOp>[]): Block[] {
  const state = [...base];
  for (const e of entries) applyWordOps(state, e.ops);
  return state;
}

/**
 * Drafts of Word documents: same lifecycle as spreadsheet drafts (entries applied directly,
 * autosave, undo) over the block model. Documents are small, so states are replayed
 * from the parsed file instead of checkpointed.
 */
export class WordDraftService {
  readonly drafts: DraftStore<WordOp>;
  private cache = new Map<string, { base: WordDoc; version: number; value: WordMaterialized }>();

  constructor(
    readonly docs: DocumentStore,
    private readonly read: (path: string) => Promise<WordDoc> = readDocx,
    /** Write every change to the file as it is made (one history entry each); the draft only buffers it. */
    private readonly opts: { autosave?: boolean } = {},
  ) {
    this.drafts = new DraftStore<WordOp>(docs.root);
  }

  async load(docId: string, draft?: DraftFile<WordOp> | null): Promise<WordMaterialized> {
    const meta = await this.docs.get(docId);
    if (meta.format !== "word") throw new Error(`文档「${meta.name}」不是 Word 文档（格式：${meta.format}）`);
    const path = this.docs.filePath(meta);
    const initial = await this.read(path);
    const d = draft === undefined ? await this.drafts.read(docId) : draft;
    const version = d?.version ?? -1;
    const hit = this.cache.get(docId);
    if (hit && hit.base === initial && hit.version === version && draft === undefined) return { ...hit.value, meta, draft: d };
    const current = replay(initial.blocks, d?.entries ?? []);
    const value: WordMaterialized = { meta, path, draft: d, initial, current };
    if (draft === undefined) {
      this.cache.delete(docId);
      this.cache.set(docId, { base: initial, version, value });
      while (this.cache.size > KEEP_DOCS) this.cache.delete(this.cache.keys().next().value!);
    }
    return value;
  }

  /**
   * Append a change. Throws (and records nothing) if an op doesn't apply. With autosave the file is
   * written right away unless `persist: false` (manual edits: the caller batches them into one save).
   */
  async addEntry(
    docId: string,
    input: { author: DraftEntry["author"]; label: string; ops: WordOp[] },
    opts: { persist?: boolean } = {},
  ): Promise<WordEntryResult> {
    const result = await this.drafts.update(docId, async (draft) => {
      const m = await this.load(docId, draft);
      if (m.meta.external) throw new Error(`「${m.meta.name}」是从电脑临时引用的文件，只能读取，不能修改。需要修改时请让用户先把它导入工作区。`);
      const before = m.current;
      const after = [...before];
      const logs = applyWordOps(after, input.ops);
      const diff = diffBlocks(before, after);
      const entry: DraftEntry<WordOp> = {
        id: `e_${Date.now().toString(36)}${randomBytes(3).toString("hex")}`,
        author: input.author,
        label: input.label,
        ops: input.ops,
        at: new Date().toISOString(),
      };
      draft.entries.push(entry);
      startOver(draft);
      return { entry, logs, diff, after, warnings: [] as string[] } as WordEntryResult;
    });
    if (this.opts.autosave && opts.persist !== false) {
      result.warnings = await this.persist(docId);
      result.logs.push(...result.warnings.map((w) => `注意：${w}`));
      const renames = blockRenames(
        result.after.map((b) => b.id),
        (await this.load(docId)).current.map((b) => b.id),
      );
      if (renames !== undefined) result.renames = renames;
    }
    return result;
  }

  async undo(docId: string): Promise<void> {
    await this.drafts.update(docId, (d) => undoDraft(d));
  }

  async redo(docId: string): Promise<void> {
    await this.drafts.update(docId, (d) => redoDraft(d));
  }

  /** 放弃: set every unsaved change aside; undo brings them back. */
  async discard(docId: string): Promise<void> {
    await this.drafts.update(docId, (d) => discardDraft(d));
  }

  /** Delete the draft and its history (the document is being removed). */
  drop(docId: string): Promise<void> {
    return this.drafts.remove(docId);
  }

  /** Write the document as the preview shows it (with the draft's changes), without saving a version or touching the draft. */
  async render(docId: string, outPath: (ext: string) => string): Promise<{ path: string; ext: string; warnings: string[] }> {
    const m = await this.load(docId);
    const out = outPath("docx");
    await writeDocx({ base: m.path, initial: m.initial, final: m.current, outPath: out });
    return { path: out, ext: "docx", warnings: [] };
  }

  /** Save the draft's changes as a new document; the draft is cleared. */
  async commit(docId: string, name?: string): Promise<{ meta: DocMeta; warnings: string[] }> {
    const m = await this.load(docId);
    const entries = m.draft?.entries ?? [];
    if (!entries.length) throw new Error("没有需要保存的修改");
    const warnings: string[] = [];
    const lostRevisions = revisionsLost(m.initial.blocks, m.current);
    if (lostRevisions) warnings.push("改写过的段落中原有的修订标记已按「接受修订」处理");
    const meta = await this.docs.create({
      name: name ? withExt(name, "docx") : derivedName(m.meta.name, "编辑", "docx"),
      ext: "docx",
      parentIds: [docId],
      tool: "draft",
      summary: summarize(entries),
      write: async (outPath) => {
        await writeDocx({ base: m.path, initial: m.initial, final: m.current, outPath });
      },
    });
    // Changes made while the file was being written aren't in it: keep the draft for those.
    if (!(await this.drafts.removeIfUnchanged(docId, m.draft?.version)))
      warnings.push("保存期间草稿又有了新的修改，草稿已保留，请检查后再保存一次");
    return { meta, warnings };
  }

  /**
   * Write the draft's changes over the document itself (the old file is kept as a backup:
   * one history entry) and clear the draft. Resolves to null when the draft changed during the write.
   */
  async save(docId: string): Promise<{ meta: DocMeta; warnings: string[] } | null> {
    const m = await this.load(docId);
    const entries = m.draft?.entries ?? [];
    if (!entries.length) throw new Error("没有需要保存的修改");
    const lostRevisions = revisionsLost(m.initial.blocks, m.current);
    const out = await saveInPlace(
      this.docs,
      this.drafts,
      m,
      async (outPath) => {
        await writeDocx({ base: m.path, initial: m.initial, final: m.current, outPath });
        return [];
      },
      { kind: "edit", summary: summarize(entries), author: entries.at(-1)!.author },
    );
    if (out && lostRevisions) out.warnings.push("改写过的段落中原有的修订标记已按「接受修订」处理");
    return out;
  }

  /** Autosave: write whatever the draft holds now (retrying when a change arrives during the write). */
  async persist(docId: string): Promise<string[]> {
    for (let attempt = 0; attempt < 5; attempt++) {
      const m = await this.load(docId);
      if (!m.draft?.entries.length) return [];
      const out = await this.save(docId);
      if (out) return [...out.warnings, ...(await outsideChangeNote(this.docs, docId))];
    }
    return [];
  }

  /** Everything the preview needs: the current content and the draft's state. */
  async preview(docId: string) {
    const m = await this.load(docId);
    const mode: DraftMode = m.draft?.entries.length ? "draft" : "clean";
    const entries = m.draft?.entries ?? [];
    const history = this.opts.autosave ? await this.docs.history(docId) : null;
    return {
      blocks: previewBlocks(m.current),
      images: await previewImages(m.path, m.initial.blocks),
      draft: {
        mode,
        entries: entries.map((e) => ({ id: e.id, label: e.label, author: e.author })),
        // With autosave, undo and redo walk the document's history instead of the draft.
        canUndo: history ? history.undo.length > 0 : canUndo(m.draft),
        canRedo: history ? history.redo.length > 0 : canRedo(m.draft),
      },
    };
  }
}

/**
 * Whether saving rewrites a paragraph that had tracked changes (the writer regenerates it from
 * the model, which reads revisions as accepted): top-level paragraphs, and paragraphs in table cells.
 */
export function revisionsLost(initial: Block[], applied: Block[]): boolean {
  const now = new Map(applied.map((b) => [b.id, b]));
  return initial.some((b) => {
    const after = now.get(b.id);
    if (b.type === "p") return !!b.revisions && after !== b;
    if (b.type !== "table" || after === b || after?.type !== "table") return false;
    const paras = new Map<string, Para>();
    for (const r of after.rows) for (const c of r.cells) for (const p of c.paras) paras.set(p.id, p);
    return b.rows.some((r) =>
      r.cells.some((c) =>
        c.paras.some((p) => {
          if (!p.revisions) return false;
          const q = paras.get(p.id);
          return !!q && q !== p && JSON.stringify(q) !== JSON.stringify(p);
        }),
      ),
    );
  });
}

/** A change's summary: its entries' labels, each once (typing in the preview adds many alike). */
const summarize = (entries: DraftEntry<WordOp>[]) => [...new Set(entries.map((e) => e.label))].join("；").slice(0, 300);

function withExt(name: string, ext: string) {
  return new RegExp(`\\.${ext}$`, "i").test(name) ? name : `${name.replace(/\.[^.]+$/, "")}.${ext}`;
}
