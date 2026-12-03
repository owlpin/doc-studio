import { randomBytes } from "node:crypto";
import { derivedName, type DocChange, type DocMeta, type DocumentStore } from "../document-store";
import type { Cell, WorkbookGrid } from "../formats/excel/read";
import { writeDraft } from "./commit";
import {
  applyOps,
  cloneState,
  composeOrigins,
  diffSheet,
  initialState,
  originSheet,
  reorigin,
  type DraftState,
  type SheetDiff,
} from "./engine";
import { canRedo, canUndo, discardDraft, redoDraft, startOver, undoDraft } from "./history";
import type { CellStyle, DraftEntry, DraftFile, DraftOp } from "./ops";
import { DraftStore } from "./store";
import { saveInPlace } from "./save-in-place";
import { suggestQuestions } from "../suggest";

export type Materialized = {
  meta: DocMeta;
  path: string;
  draft: DraftFile | null;
  /** The saved document as parsed. */
  initial: DraftState;
  /** Saved document + accepted/manual changes (origins index into `initial`). */
  applied: DraftState;
  /** `applied` with fresh origins: what pending changes are diffed against. */
  reviewBase: DraftState;
  /** What the agent and the preview see: applied + pending (origins index into `reviewBase`). */
  current: DraftState;
  pending: DraftEntry[];
};

export type DraftMode = "clean" | "draft" | "review";

export type EntryResult = {
  entry: DraftEntry;
  logs: string[];
  diffs: (SheetDiff & { sheet: string })[];
  after: DraftState;
  /** With autosave: notes about writing the file (e.g. an .xls saved as .xlsx). */
  warnings: string[];
};

/** Rows sent with the first preview; the grid fetches the rest on demand with `rows()`. */
const PREVIEW_WINDOW = 500;
const MAX_ROWS_PER_FETCH = 20_000;
const baseIds = new WeakMap<WorkbookGrid, number>();
let nextBaseId = 1;

/**
 * Snapshot of the applied state after a prefix of entries (by id). Loading after a change
 * resumes from the longest matching snapshot instead of replaying the whole history, so an
 * edit after an expensive transform costs only the edit. Snapshots share unchanged rows.
 */
type Checkpoint = { ids: string[]; state: DraftState; heavy: boolean };
const KEEP_HEAVY = 4;
const KEEP_LIGHT = 2;
const KEEP_DOCS = 2;
/** Ops worth a checkpoint: expensive to replay (cell edits, formatting and renames are cheap). */
const HEAVY = new Set<DraftOp["kind"]>(["transform", "sortRows", "insertRows", "deleteRows", "insertCols", "deleteCols", "duplicateSheet"]);
const isHeavy = (ops: DraftOp[]) => ops.some((o) => HEAVY.has(o.kind));

/** Rows touched by cell-only ops (null when an op can move rows or columns). */
function touchedRows(ops: DraftOp[]): number[] | null {
  const rows: number[] = [];
  for (const o of ops) {
    if (o.kind === "setCells") for (const c of o.cells) rows.push(c.r);
    else if (o.kind === "clearRange") for (let r = o.r0; r <= o.r1; r++) rows.push(r);
    else if (o.kind === "format" || o.kind === "freeze" || o.kind === "addConditional" || o.kind === "clearConditional" || o.kind === "addValidation" || o.kind === "clearValidation") continue; // never changes values
    else return null;
  }
  return rows;
}

/**
 * Drafts: every document has at most one working copy. Manual edits and agent changes append
 * entries and apply directly (undo, or 放弃 then undo, brings things back). Saving writes a new version.
 */
export class DraftService {
  readonly drafts: DraftStore;
  private cache = new Map<string, { base: WorkbookGrid; version: number; value: Materialized }>();
  private checkpoints = new Map<string, { base: WorkbookGrid; list: Checkpoint[] }>();
  /** The result of the latest pending agent change, so reading it back doesn't recompute it. */
  private proposals = new Map<string, { base: WorkbookGrid; key: string; current: DraftState }>();

  constructor(
    readonly docs: DocumentStore,
    private readonly read: (path: string) => Promise<WorkbookGrid>,
    /** Write every change to the file as it is made (one history entry each); the draft only buffers it. */
    private readonly opts: { autosave?: boolean } = {},
  ) {
    this.drafts = new DraftStore(docs.root);
  }

  async load(docId: string, draft?: DraftFile | null): Promise<Materialized> {
    const { meta, base, d } = draft === undefined ? await this.readConsistent(docId) : { ...(await this.readDoc(docId)), d: draft };
    const path = this.docs.filePath(meta);
    const version = d?.version ?? -1;
    const hit = this.cache.get(docId);
    if (hit && hit.base === base && hit.version === version) {
      this.cache.delete(docId);
      this.cache.set(docId, hit); // LRU bump
      return { ...hit.value, meta, draft: d };
    }

    const initial = hit && hit.base === base ? hit.value.initial : initialState(base);
    const entries = d?.entries ?? [];
    const appliedEntries = entries.filter((e) => e.status === "applied");
    const applied = this.replay(docId, base, initial, appliedEntries);
    const pending = entries.filter((e) => e.status === "pending");
    const reviewBase = reorigin(applied);
    let current = applied;
    if (pending.length) {
      const key = entries.map((e) => e.id).join(",");
      const proposal = this.proposals.get(docId);
      if (proposal && proposal.base === base && proposal.key === key) current = proposal.current;
      else {
        current = cloneState(reviewBase);
        for (const e of pending) applyOps(current, e.ops);
      }
      // Accepting turns these into applied entries: remember the result so that's instant.
      this.remember(docId, base, [...appliedEntries, ...pending].map((e) => e.id), composeOrigins(current, applied), true);
    }
    const value: Materialized = { meta, path, draft: d, initial, applied, reviewBase, current, pending };
    this.cache.delete(docId);
    this.cache.set(docId, { base, version, value });
    // A big sheet's states hold ~150 MB; reloading an evicted one is cheap (parsed-grid cache).
    if (this.cache.size > KEEP_DOCS) this.cache.delete(this.cache.keys().next().value!);
    return value;
  }

  private async readDoc(docId: string) {
    const meta = await this.docs.get(docId);
    if (meta.format !== "excel") throw new Error(`文档「${meta.name}」不是表格（格式：${meta.format}）`);
    return { meta, base: await this.read(this.docs.filePath(meta)) };
  }

  /**
   * The document and its draft as one consistent pair. Saving in place overwrites the file and
   * then removes the draft, both under the draft's lock: reading the new file with the old draft
   * would apply the saved changes twice. Lock-free: the draft read before and after the file must
   * match, and no replacement may be in progress once the file was read (its marker exists from
   * before the file is overwritten until after the draft is gone). Falls back to the lock.
   */
  private async readConsistent(docId: string) {
    for (let attempt = 0; attempt < 20; attempt++) {
      const before = await this.drafts.read(docId);
      const doc = await this.readDoc(docId);
      const busy = await this.drafts.isReplacing(docId);
      const d = await this.drafts.read(docId);
      if (!busy && (before?.version ?? -1) === (d?.version ?? -1)) return { ...doc, d };
      await new Promise((r) => setTimeout(r, 25));
    }
    return this.drafts.locked(docId, async () => {
      const d = await this.drafts.read(docId);
      return { ...(await this.readDoc(docId)), d };
    });
  }

  private checkpointsFor(docId: string, base: WorkbookGrid) {
    let cps = this.checkpoints.get(docId);
    if (!cps || cps.base !== base) {
      cps = { base, list: [] };
      this.checkpoints.set(docId, cps);
    }
    this.checkpoints.delete(docId);
    this.checkpoints.set(docId, cps); // LRU bump
    while (this.checkpoints.size > KEEP_DOCS) this.checkpoints.delete(this.checkpoints.keys().next().value!);
    return cps;
  }

  private remember(docId: string, base: WorkbookGrid, ids: string[], state: DraftState, heavy: boolean) {
    const cps = this.checkpointsFor(docId, base);
    const key = ids.join(",");
    cps.list = cps.list.filter((c) => c.ids.join(",") !== key);
    cps.list.push({ ids, state, heavy });
    for (const kind of [true, false]) {
      const same = cps.list.filter((c) => c.heavy === kind);
      const drop = new Set(same.slice(0, Math.max(0, same.length - (kind ? KEEP_HEAVY : KEEP_LIGHT))));
      cps.list = cps.list.filter((c) => !drop.has(c));
    }
  }

  /** Applied state for these entries: resume from the longest matching checkpoint. */
  private replay(docId: string, base: WorkbookGrid, initial: DraftState, applied: DraftEntry[]): DraftState {
    if (!applied.length) return initial;
    const cps = this.checkpointsFor(docId, base);
    let best: Checkpoint | undefined;
    for (const cp of cps.list)
      if (cp.ids.length <= applied.length && (!best || cp.ids.length > best.ids.length) && cp.ids.every((id, i) => id === applied[i]!.id))
        best = cp;
    if (best && best.ids.length === applied.length) return best.state;
    let state = cloneState(best?.state ?? initial);
    for (let i = best?.ids.length ?? 0; i < applied.length; i++) {
      const e = applied[i]!;
      applyOps(state, e.ops);
      const last = i === applied.length - 1;
      if (last || isHeavy(e.ops)) {
        this.remember(docId, base, applied.slice(0, i + 1).map((x) => x.id), state, isHeavy(e.ops));
        if (!last) state = cloneState(state); // the snapshot must not be mutated by later entries
      }
    }
    return state;
  }

  /** Append a change. Throws (and records nothing) if an op doesn't apply. */
  async addEntry(docId: string, input: { author: DraftEntry["author"]; label: string; ops: DraftOp[]}): Promise<EntryResult> {
    const result = await this.drafts.update(docId, async (draft) => {
      const m = await this.load(docId, draft);
      if (m.meta.external) throw new Error(`「${m.meta.name}」是从电脑临时引用的文件，只能读取，不能修改。需要修改时请让用户先把它导入工作区。`);
      if (input.author === "user" && m.pending.length) throw new Error("请先接受或拒绝 AI 提议的修改");
      const before = reorigin(m.current);
      const after = cloneState(before);
      const logs = applyOps(after, input.ops);
      // Manual edits are always applied, so they need no diff (the preview computes its own).
      let diffs: EntryResult["diffs"] = [];
      if (input.author !== "user") {
        const rows = touchedRows(input.ops);
        diffs = after.sheets
          .filter((s) => input.ops.some((o) => o.sheet === s.name))
          .map((s) => {
            const b = originSheet(before, s);
            const inPlace = rows && b && b.rows.length === s.rows.length && b.colCount === s.colCount;
            return { sheet: s.name, ...diffSheet(b, s, undefined, inPlace ? rows : undefined) };
          });
      }
      // Edits apply directly (undo takes one back; 放弃 sets them all aside, undoably). They only queue as
      // pending behind changes still awaiting review in drafts made before that: applied entries replay first.
      const status = m.pending.length && input.author !== "user" ? "pending" : "applied";
      const entry: DraftEntry = {
        id: `e_${Date.now().toString(36)}${randomBytes(3).toString("hex")}`,
        author: input.author,
        label: input.label,
        ops: input.ops,
        status,
        at: new Date().toISOString(),
      };
      draft.entries.push(entry);
      startOver(draft);
      if (status === "pending" && !m.pending.length) {
        // `after` is diffed against reorigin(applied): exactly the shape load() builds for review.
        const base = this.cache.get(docId)?.base;
        if (base) this.proposals.set(docId, { base, key: draft.entries.map((e) => e.id).join(","), current: after });
        while (this.proposals.size > KEEP_DOCS) this.proposals.delete(this.proposals.keys().next().value!);
      }
      if (status === "applied" && !m.pending.length) {
        // The next load (after this write) resumes from here instead of replaying.
        const base = this.cache.get(docId)?.base;
        const ids = draft.entries.filter((e) => e.status === "applied").map((e) => e.id);
        if (base) this.remember(docId, base, ids, composeOrigins(after, m.applied), isHeavy(input.ops));
      }
      return { entry, logs, diffs, after, warnings: [] as string[] };
    });
    if (this.opts.autosave && result.entry.status === "applied") {
      result.warnings = await this.persist(docId);
      result.logs.push(...result.warnings.map((w) => `注意：${w}`));
    }
    return result;
  }

  /**
   * Accept every pending change. With `expected` (the pending entry ids the user was shown), refuse
   * and change nothing if the pending set differs: the agent proposed something not yet seen.
   */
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

  /** Reject one pending entry (or all). Later pending entries that no longer apply are dropped too. */
  async reject(docId: string, entryId?: string): Promise<{ dropped: string[] }> {
    return this.drafts.update(docId, async (d) => {
      const dropped: string[] = [];
      const idx = entryId ? d.entries.findIndex((e) => e.id === entryId && e.status === "pending") : -1;
      if (entryId && idx < 0) throw new Error("找不到这条待确认的修改");
      const kept = d.entries.filter((e, i) => (entryId ? i !== idx : e.status !== "pending"));
      // Re-validate the remaining pending entries in order.
      const m = await this.load(docId, { ...d, version: -2, entries: kept.filter((e) => e.status === "applied") });
      const state = cloneState(m.applied);
      // Sheets whose rows/columns a rejected (or dropped) entry moved: later changes there were
      // made at positions that no longer hold the same content, so they go too.
      const moved = new Set<string>();
      d.entries = d.entries.filter((e, i) => {
        if (i === idx) {
          for (const s of structuralSheets(e.ops)) moved.add(s);
          return false;
        }
        if (!kept.includes(e)) return false;
        if (e.status === "applied") return true;
        const drop = () => {
          dropped.push(e.label);
          for (const s of structuralSheets(e.ops)) moved.add(s);
          return false;
        };
        if (e.ops.some((o) => moved.has(o.sheet.toLowerCase()))) return drop();
        try {
          applyOps(state, e.ops);
          return true;
        } catch {
          return drop();
        }
      });
      return { dropped };
    });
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
  /**
   * Write the document as the preview shows it (applied and pending changes) to `outPath`,
   * without saving a version or touching the draft. Returns the extension the content needs.
   */
  async render(docId: string, outPath: (ext: string) => string): Promise<{ path: string; ext: string; warnings: string[] }> {
    const m = await this.load(docId);
    const ext = m.meta.ext === "csv" && m.current.sheets.length === 1 ? "csv" : "xlsx";
    const out = outPath(ext);
    // With pending changes, `current`'s origins index into `reviewBase`, not `initial`: map them back
    // so the writer keeps the saved file's formatting, merges and charts (as commit() does).
    const final = m.pending.length ? composeOrigins(m.current, m.applied) : m.current;
    const warnings = await writeDraft({ basePath: m.path, baseExt: m.meta.ext, base: m.initial, final, outPath: out, outExt: ext });
    return { path: out, ext, warnings };
  }

  async commit(docId: string, name?: string): Promise<{ meta: DocMeta; warnings: string[] }> {
    const m = await this.load(docId);
    if (m.pending.length) throw new Error("还有待确认的 AI 修改，请先接受或拒绝后再保存");
    const entries = m.draft?.entries ?? [];
    if (!entries.length) throw new Error("没有需要保存的修改");
    // A CSV holds one sheet: once sheets were added, save a workbook instead.
    const ext = m.meta.ext === "csv" && m.applied.sheets.length === 1 ? "csv" : "xlsx";
    const warnings: string[] = [];
    if (m.meta.ext === "xlsm") warnings.push("宏（VBA）不会保留，保存为 .xlsx");
    if (m.meta.ext === "xls") warnings.push(".xls 另存为 .xlsx，原有格式不会保留");
    if (m.meta.ext === "csv" && ext === "xlsx") warnings.push("CSV 只能保存一个工作表，已保存为 .xlsx 工作簿");
    const meta = await this.docs.create({
      name: name ? withExt(name, ext) : derivedName(m.meta.name, "编辑", ext),
      ext,
      parentIds: [docId],
      tool: "draft",
      summary: entries.map((e) => e.label).join("；").slice(0, 300),
      write: async (outPath) => {
        warnings.push(
          ...(await writeDraft({ basePath: m.path, baseExt: m.meta.ext, base: m.initial, final: m.applied, outPath, outExt: ext })),
        );
      },
    });
    // Changes made while the file was being written aren't in it: keep the draft for those.
    if (!(await this.drafts.removeIfUnchanged(docId, m.draft?.version)))
      warnings.push("保存期间草稿又有了新的修改，草稿已保留，请检查后再保存一次");
    return { meta, warnings };
  }

  /**
   * Write the draft's accepted changes over the document itself (the old file is kept as a backup:
   * one history entry) and clear the draft. A file that can't keep its type (.xls, .xlsm, a CSV that
   * now has several sheets) becomes an .xlsx. Throws when there is nothing to save or changes await
   * review; resolves to null when the draft changed during the write (nothing saved).
   */
  async save(docId: string): Promise<{ meta: DocMeta; warnings: string[] } | null> {
    const m = await this.load(docId);
    if (m.pending.length) throw new Error("还有待确认的 AI 修改，请先接受或拒绝后再保存");
    const entries = m.draft?.entries ?? [];
    if (!entries.length) throw new Error("没有需要保存的修改");
    const ext = m.meta.ext === "csv" && m.applied.sheets.length === 1 ? "csv" : "xlsx";
    const warnings: string[] = [];
    if (ext !== m.meta.ext) {
      if (m.meta.ext === "xlsm") warnings.push("宏（VBA）不会保留，已转为 .xlsx");
      if (m.meta.ext === "xls") warnings.push("已转为 .xlsx，.xls 原有格式不会保留");
      if (m.meta.ext === "csv") warnings.push("CSV 只能保存一个工作表，已转为 .xlsx 工作簿");
      if (m.meta.link) warnings.push("文件类型变了，不再同步到电脑上的原文件，需要时用「另存为」导出");
    }
    const last = entries.at(-1)!;
    const out = await saveInPlace(
      this.docs,
      this.drafts,
      m,
      (outPath) => writeDraft({ basePath: m.path, baseExt: m.meta.ext, base: m.initial, final: m.applied, outPath, outExt: ext }),
      { kind: "edit", summary: entries.map((e) => e.label).join("；").slice(0, 300), author: last.author },
      ext,
    );
    return out && { meta: out.meta, warnings: [...warnings, ...out.warnings] };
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

  /**
   * Replace the file with what `write` produces (a workbook with sheets appended, which the draft
   * engine can't express), as one change in the document's history: undo takes it back, and a bound
   * original gets it too. `what` names the action in the refusal while changes are not yet written.
   */
  async replaceWith(
    docId: string,
    write: (outPath: string) => Promise<void>,
    change: Omit<DocChange, "at">,
    opts: { ext?: string; what: string },
  ): Promise<DocMeta> {
    const m = await this.load(docId);
    if (m.draft?.entries.length)
      throw new Error(
        m.pending.length
          ? `「${m.meta.name}」有待用户确认的修改，请先让用户在预览中接受或拒绝，再${opts.what}。`
          : `「${m.meta.name}」有未保存的修改，请稍后再${opts.what}。`,
      );
    const out = await saveInPlace(this.docs, this.drafts, m, async (p) => (await write(p), []), change, opts.ext ?? m.meta.ext);
    if (!out) throw new Error(`「${m.meta.name}」刚有新的修改，请稍后再${opts.what}。`);
    return out.meta;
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

  /** Identifies the content a preview/rows response came from (changes on every draft or file change). */
  private rev(m: Materialized, base: WorkbookGrid | undefined) {
    let id = base ? baseIds.get(base) : undefined;
    if (base && id === undefined) baseIds.set(base, (id = nextBaseId++));
    return `${id ?? 0}:${m.draft?.version ?? -1}`;
  }

  private pickSheet(state: DraftState, sheet?: string) {
    const s =
      (sheet !== undefined && state.sheets.find((x) => x.name === sheet)) ||
      state.sheets.find((x) => !x.hidden) ||
      state.sheets[0];
    if (!s) throw new Error("工作簿中没有工作表。");
    return s;
  }

  slice(s: DraftState["sheets"][number], from: number, to: number) {
    const rows = s.rows.slice(from, to) as Cell[][];
    const formulas: [number, number, string][] = [];
    const styles: [number, number, CellStyle][] = [];
    for (let r = from; r < to; r++) {
      const f = s.formulas[r];
      if (f) for (const [c, text] of Object.entries(f)) formulas.push([r, Number(c), text]);
      const st = s.styles[r];
      if (st) for (const [c, style] of Object.entries(st)) styles.push([r, Number(c), style]);
    }
    return { rows, formulas, styles };
  }

  /** Questions to offer for this sheet on an empty chat (current content; empty when nothing fits). */
  async suggestions(docId: string, sheet?: string): Promise<string[]> {
    const m = await this.load(docId);
    return suggestQuestions(this.pickSheet(m.current, sheet));
  }

  /** A window of rows [from, to) of the current (draft) content, for lazy loading in the grid. */
  async rows(docId: string, sheet: string, from: number, to: number) {
    const m = await this.load(docId);
    const s = this.pickSheet(m.current, sheet);
    const start = Math.max(0, Math.floor(from));
    const end = Math.min(s.rows.length, Math.max(start, Math.floor(to)), start + MAX_ROWS_PER_FETCH);
    return { sheet: s.name, from: start, rowCount: s.rows.length, rev: this.rev(m, this.cache.get(docId)?.base), ...this.slice(s, start, end) };
  }

  /** Everything the preview needs for one sheet (rows: only the first window). */
  async preview(docId: string, sheet?: string) {
    const m = await this.load(docId);
    const mode: DraftMode = m.pending.length ? "review" : m.draft?.entries.length ? "draft" : "clean";
    const state = m.current;
    const s = this.pickSheet(state, sheet);
    const before = mode === "review" ? m.reviewBase : m.initial;
    const diff = mode === "clean" ? null : diffSheet(originSheet(before, s), s);
    if (diff && mode === "draft") diff.removedRows = []; // ghosts only while reviewing
    const { rows, formulas, styles } = this.slice(s, 0, PREVIEW_WINDOW);
    const entries = m.draft?.entries ?? [];
    const history = this.opts.autosave ? await this.docs.history(docId) : null;
    return {
      sheets: state.sheets.map((x) => ({ name: x.name, hidden: x.hidden, rowCount: x.rowCount, colCount: x.colCount })),
      sheet: s.name,
      rows,
      rowCount: s.rows.length,
      rev: this.rev(m, this.cache.get(docId)?.base),
      colCount: s.colCount,
      freeze: s.freeze ?? null,
      conditional: s.conditional ?? [],
      validations: s.validations ?? [],
      formulas,
      styles,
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

/** Ops that move rows or columns around (positions after them mean something else). */
const STRUCTURAL = new Set<DraftOp["kind"]>(["insertRows", "deleteRows", "insertCols", "deleteCols", "sortRows", "transform"]);

/** Lower-cased names of the sheets whose rows/columns these ops insert, delete or reorder. */
function structuralSheets(ops: DraftOp[]): string[] {
  return ops.filter((o) => STRUCTURAL.has(o.kind)).map((o) => o.sheet.toLowerCase());
}

function withExt(name: string, ext: string) {
  return new RegExp(`\\.${ext}$`, "i").test(name) ? name : `${name.replace(/\.[^.]+$/, "")}.${ext}`;
}
