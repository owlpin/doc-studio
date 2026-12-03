import { randomBytes } from "node:crypto";
import { spliceAll } from "../array";
import { derivedName, type DocMeta, type DocumentStore } from "../document-store";
import type { Block, Para, WordDoc } from "../formats/word/model";
import { previewBlocks, previewImages } from "../formats/word/preview";
import { readDocx } from "../formats/word/read";
import { writeDocx } from "../formats/word/write";
import { canRedo, canUndo, discardDraft, redoDraft, startOver, undoDraft } from "./history";
import type { DraftEntry, DraftFile } from "./ops";
import type { DraftMode } from "./service";
import { saveInPlace } from "./save-in-place";
import { DraftStore } from "./store";
import { applyWordOps, diffBlocks, moveAffected, type WordDiff } from "./word-engine";
import { withoutBlock, type WordOp } from "./word-ops";

export type WordMaterialized = {
  meta: DocMeta;
  path: string;
  draft: DraftFile<WordOp> | null;
  /** The saved document as parsed. */
  initial: WordDoc;
  /** Saved document + accepted changes. */
  applied: Block[];
  /** What the agent and the preview see: applied + pending. */
  current: Block[];
  pending: DraftEntry<WordOp>[];
};

export type WordEntryResult = { entry: DraftEntry<WordOp>; logs: string[]; diff: WordDiff; after: Block[]; warnings: string[] };

const KEEP_DOCS = 4;

function replay(base: Block[], entries: DraftEntry<WordOp>[]): Block[] {
  const state = [...base];
  for (const e of entries) applyWordOps(state, e.ops);
  return state;
}

/**
 * Drafts of Word documents: same lifecycle as spreadsheet drafts (entries, review, undo,
 * save as a new version) over the block model. Documents are small, so states are replayed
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
    const entries = d?.entries ?? [];
    const applied = replay(initial.blocks, entries.filter((e) => e.status === "applied"));
    const pending = entries.filter((e) => e.status === "pending");
    const current = pending.length ? replay(applied, pending) : applied;
    const value: WordMaterialized = { meta, path, draft: d, initial, applied, current, pending };
    if (draft === undefined) {
      this.cache.delete(docId);
      this.cache.set(docId, { base: initial, version, value });
      while (this.cache.size > KEEP_DOCS) this.cache.delete(this.cache.keys().next().value!);
    }
    return value;
  }

  /** Append a change. Throws (and records nothing) if an op doesn't apply. */
  async addEntry(docId: string, input: { author: DraftEntry["author"]; label: string; ops: WordOp[]}): Promise<WordEntryResult> {
    const result = await this.drafts.update(docId, async (draft) => {
      const m = await this.load(docId, draft);
      if (m.meta.external) throw new Error(`「${m.meta.name}」是从电脑临时引用的文件，只能读取，不能修改。需要修改时请让用户先把它导入工作区。`);
      const before = m.current;
      const after = [...before];
      const logs = applyWordOps(after, input.ops);
      const diff = diffBlocks(before, after);
      // Edits apply directly (undo takes one back; 放弃 sets them all aside, undoably). They only queue as
      // pending behind changes still awaiting review in drafts made before that: applied entries replay first.
      const status = m.pending.length ? "pending" : "applied";
      const entry: DraftEntry<WordOp> = {
        id: `e_${Date.now().toString(36)}${randomBytes(3).toString("hex")}`,
        author: input.author,
        label: input.label,
        ops: input.ops,
        status,
        at: new Date().toISOString(),
      };
      draft.entries.push(entry);
      startOver(draft);
      return { entry, logs, diff, after, warnings: [] as string[] };
    });
    if (this.opts.autosave && result.entry.status === "applied") {
      result.warnings = await this.persist(docId);
      result.logs.push(...result.warnings.map((w) => `注意：${w}`));
    }
    return result;
  }

  /** Accept every pending entry; with `expected` (what the user was shown), refused if they differ. */
  async accept(docId: string, expected?: string[]): Promise<void> {
    await this.drafts.update(docId, (d) => {
      if (expected) {
        const pending = new Set(d.entries.filter((e) => e.status === "pending").map((e) => e.id));
        const want = new Set(expected);
        if (pending.size !== want.size || [...want].some((id) => !pending.has(id))) throw new Error("AI 又提出了新的修改，请先查看后再接受");
      }
      for (const e of d.entries) e.status = "applied";
    });
    if (this.opts.autosave) await this.persist(docId);
  }

  /**
   * Reject a pending entry (or all of them), or only the part of the pending changes that
   * touches `blockId`. Later pending entries that no longer apply are dropped too.
   */
  async reject(docId: string, entryId?: string, blockId?: string): Promise<{ dropped: string[] }> {
    return this.drafts.update(docId, async (d) => {
      let kept: DraftEntry<WordOp>[];
      /** Ops narrowed by this rejection: if one no longer finds anything, only it goes. */
      const narrowed = new Set<WordOp>();
      if (blockId) {
        kept = [];
        let found = false;
        const undoMoves = await this.movesBehind(docId, d, blockId, entryId);
        for (const e of d.entries) {
          if (e.status !== "pending" || (entryId && e.id !== entryId)) {
            kept.push(e);
            continue;
          }
          const ops: WordOp[] = [];
          for (const o of e.ops) {
            const next = undoMoves.has(o) ? null : withoutBlock(o, blockId);
            if (next !== o) found = true;
            if (next && next !== o) narrowed.add(next);
            if (next) ops.push(next);
          }
          if (ops.length) kept.push({ ...e, ops });
        }
        if (!found) throw new Error("这处没有待确认的修改");
      } else {
        const idx = entryId ? d.entries.findIndex((e) => e.id === entryId && e.status === "pending") : -1;
        if (entryId && idx < 0) throw new Error("找不到这条待确认的修改");
        kept = d.entries.filter((e, i) => (entryId ? i !== idx : e.status !== "pending"));
      }
      // Re-validate the remaining pending entries in order.
      const m = await this.load(docId, { ...d, version: -2, entries: kept.filter((e) => e.status === "applied") });
      const state = [...m.applied];
      const dropped: string[] = [];
      d.entries = [];
      for (const e of kept) {
        if (e.status === "applied") {
          d.entries.push(e);
          continue;
        }
        const trial = [...state];
        const ops: WordOp[] = [];
        let ok = true;
        for (const op of e.ops) {
          const step = [...trial];
          try {
            applyWordOps(step, [op]);
            spliceAll(trial, 0, trial.length, step);
            ops.push(op);
          } catch {
            // A narrowed op whose remaining targets match nothing (e.g. a replace that only hit the
            // rejected block) is dropped alone; any other failure drops the entry.
            if (narrowed.has(op)) continue;
            ok = false;
            break;
          }
        }
        if (!ok) {
          dropped.push(e.label);
          continue;
        }
        spliceAll(state, 0, state.length, trial);
        if (ops.length) d.entries.push(ops.length === e.ops.length ? e : { ...e, ops });
      }
      return { dropped };
    });
  }

  /**
   * Move ops to undo when `blockId` is rejected as moved. Which block the preview reports as
   * moved is inferred by diff and may be one the op jumped over (moving b0–b2 after b3 shows b3
   * as moved): such a rejection undoes every pending move that reordered it.
   */
  private async movesBehind(docId: string, d: DraftFile<WordOp>, blockId: string, entryId?: string): Promise<Set<WordOp>> {
    const out = new Set<WordOp>();
    const pending = d.entries.filter((e) => e.status === "pending");
    if (!pending.some((e) => e.ops.some((o) => o.kind === "move"))) return out;
    const m = await this.load(docId, { ...d, version: -2 });
    if (!diffBlocks(m.applied, m.current).moved.includes(blockId)) return out;
    const state = [...m.applied];
    for (const e of pending)
      for (const op of e.ops) {
        if (op.kind === "move" && !op.ids.includes(blockId) && (!entryId || e.id === entryId) && moveAffected(state, op).has(blockId)) out.add(op);
        try {
          applyWordOps(state, [op]);
        } catch {
          // Leaves the state as far as it applied; later positions are best effort.
        }
      }
    return out;
  }

  async undo(docId: string): Promise<void> {
    await this.drafts.update(docId, (d) => {
      if (d.entries.some((e) => e.status === "pending")) throw new Error("请先接受或拒绝 AI 提议的修改");
      undoDraft(d);
    });
  }

  async redo(docId: string): Promise<void> {
    await this.drafts.update(docId, (d) => {
      if (d.entries.some((e) => e.status === "pending")) throw new Error("请先接受或拒绝 AI 提议的修改");
      redoDraft(d);
    });
  }

  /** 放弃: set every unsaved change aside; undo brings them back. */
  async discard(docId: string): Promise<void> {
    await this.drafts.update(docId, (d) => discardDraft(d));
  }

  /** Delete the draft and its history (the document is being removed). */
  drop(docId: string): Promise<void> {
    return this.drafts.remove(docId);
  }

  /** Save accepted changes as a new version; the draft is cleared. */
  /** Write the document as the preview shows it (applied and pending changes), without saving a version or touching the draft. */
  async render(docId: string, outPath: (ext: string) => string): Promise<{ path: string; ext: string; warnings: string[] }> {
    const m = await this.load(docId);
    const out = outPath("docx");
    await writeDocx({ base: m.path, initial: m.initial, final: m.current, outPath: out });
    return { path: out, ext: "docx", warnings: [] };
  }

  async commit(docId: string, name?: string): Promise<{ meta: DocMeta; warnings: string[] }> {
    const m = await this.load(docId);
    if (m.pending.length) throw new Error("还有待确认的 AI 修改，请先接受或拒绝后再保存");
    const entries = m.draft?.entries ?? [];
    if (!entries.length) throw new Error("没有需要保存的修改");
    const warnings: string[] = [];
    const lostRevisions = revisionsLost(m.initial.blocks, m.applied);
    if (lostRevisions) warnings.push("改写过的段落中原有的修订标记已按「接受修订」处理");
    const meta = await this.docs.create({
      name: name ? withExt(name, "docx") : derivedName(m.meta.name, "编辑", "docx"),
      ext: "docx",
      parentIds: [docId],
      tool: "draft",
      summary: entries.map((e) => e.label).join("；").slice(0, 300),
      write: async (outPath) => {
        await writeDocx({ base: m.path, initial: m.initial, final: m.applied, outPath });
      },
    });
    // Changes made while the file was being written aren't in it: keep the draft for those.
    if (!(await this.drafts.removeIfUnchanged(docId, m.draft?.version)))
      warnings.push("保存期间草稿又有了新的修改，草稿已保留，请检查后再保存一次");
    return { meta, warnings };
  }

  /**
   * Write the draft's accepted changes over the document itself (the old file is kept as a backup:
   * one history entry) and clear the draft. Resolves to null when the draft changed during the write.
   */
  async save(docId: string): Promise<{ meta: DocMeta; warnings: string[] } | null> {
    const m = await this.load(docId);
    if (m.pending.length) throw new Error("还有待确认的 AI 修改，请先接受或拒绝后再保存");
    const entries = m.draft?.entries ?? [];
    if (!entries.length) throw new Error("没有需要保存的修改");
    const lostRevisions = revisionsLost(m.initial.blocks, m.applied);
    const out = await saveInPlace(
      this.docs,
      this.drafts,
      m,
      async (outPath) => {
        await writeDocx({ base: m.path, initial: m.initial, final: m.applied, outPath });
        return [];
      },
      { kind: "edit", summary: entries.map((e) => e.label).join("；").slice(0, 300), author: entries.at(-1)!.author },
    );
    if (out && lostRevisions) out.warnings.push("改写过的段落中原有的修订标记已按「接受修订」处理");
    return out;
  }

  /** Autosave: write whatever the draft holds now (retrying when a change arrives during the write). */
  async persist(docId: string): Promise<string[]> {
    for (let attempt = 0; attempt < 5; attempt++) {
      const m = await this.load(docId);
      if (!m.draft?.entries.length || m.pending.length) return [];
      const out = await this.save(docId);
      if (out) return out.warnings;
    }
    return [];
  }

  /** 创建副本: the document as it is now (changes not yet written are saved first), as a new file of its own. */
  async duplicate(docId: string, name?: string): Promise<{ meta: DocMeta; warnings: string[] }> {
    const warnings = await this.persist(docId);
    return { meta: await this.docs.duplicate(docId, name), warnings };
  }

  /** 标记此刻: the content as it is now (changes not yet written are saved first), kept in the history under `label`. */
  async mark(docId: string, label: string): Promise<{ meta: DocMeta; warnings: string[] }> {
    const warnings = await this.persist(docId);
    if ((await this.drafts.read(docId))?.entries.length) throw new Error("还有待确认或没写入文件的修改，请稍后再标记");
    return { meta: await this.docs.markHistory(docId, label.trim() || "标记"), warnings };
  }

  /** Everything the preview needs: the current content, highlights and the draft's state. */
  async preview(docId: string) {
    const m = await this.load(docId);
    const mode: DraftMode = m.pending.length ? "review" : m.draft?.entries.length ? "draft" : "clean";
    let diff: WordDiff | null = null;
    // Applied changes show as the result only; marks are for changes still awaiting review.
    if (mode === "review") {
      diff = diffBlocks(m.applied, m.current);
      diff = {
        ...diff,
        changed: diff.changed.map((c) => ({ ...c, before: previewBlocks([c.before])[0]! })),
        deleted: diff.deleted.map((x) => ({ ...x, block: previewBlocks([x.block])[0]! })),
      };
    }
    const entries = m.draft?.entries ?? [];
    const history = this.opts.autosave ? await this.docs.history(docId) : null;
    return {
      blocks: previewBlocks(m.current),
      images: await previewImages(m.path, m.initial.blocks),
      diff,
      draft: {
        mode,
        entries: entries.map((e) => ({ id: e.id, label: e.label, author: e.author, status: e.status })),
        // With autosave, undo and redo walk the document's history instead of the draft.
        canUndo: mode !== "review" && (history ? history.undo.length > 0 : canUndo(m.draft)),
        canRedo: mode !== "review" && (history ? history.redo.length > 0 : canRedo(m.draft)),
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

function withExt(name: string, ext: string) {
  return new RegExp(`\\.${ext}$`, "i").test(name) ? name : `${name.replace(/\.[^.]+$/, "")}.${ext}`;
}
