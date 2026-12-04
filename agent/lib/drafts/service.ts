import { randomBytes } from "node:crypto";
import { derivedName, type DocChange, type DocMeta, type DocumentStore, type HistoryStep } from "../document-store";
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
import { outsideChangeNote, saveInPlace } from "./save-in-place";
import { suggestQuestions } from "../suggest";
import { cellText, matches, type FindOptions } from "./find";
import { detectHeaderRow } from "../formats/excel/table";

export type Materialized = {
  meta: DocMeta;
  path: string;
  draft: DraftFile | null;
  /** The saved document as parsed. */
  initial: DraftState;
  /** Saved document + the draft's changes (origins index into `initial`): what the agent and the preview see. */
  current: DraftState;
};

/** "draft": changes not yet written to the file (autosave is writing them). */
export type DraftMode = "clean" | "draft";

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
    else if (o.kind === "format" && o.grow) return null; // may add rows and columns
    else if (o.kind === "format" || o.kind === "freeze" || o.kind === "colWidth" || o.kind === "unmerge" || o.kind === "hideRows" || o.kind === "hideCols" || o.kind === "addConditional" || o.kind === "clearConditional" || o.kind === "addValidation" || o.kind === "clearValidation") continue; // never changes values
    else return null;
  }
  return rows;
}

/**
 * Drafts: every document has at most one working copy. Changes append entries and apply directly;
 * with autosave each one is written to the file right away (undo walks the document's history).
 */
export class DraftService {
  readonly drafts: DraftStore;
  private cache = new Map<string, { base: WorkbookGrid; version: number; value: Materialized }>();
  private checkpoints = new Map<string, { base: WorkbookGrid; list: Checkpoint[] }>();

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
    const current = this.replay(docId, base, initial, d?.entries ?? []);
    const value: Materialized = { meta, path, draft: d, initial, current };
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

  /**
   * Append a change. Throws (and records nothing) if an op doesn't apply. With autosave the file is
   * written right away unless `persist: false` (manual edits: the caller batches them into one save).
   */
  async addEntry(
    docId: string,
    input: { author: DraftEntry["author"]; label: string; ops: DraftOp[] },
    opts: { persist?: boolean } = {},
  ): Promise<EntryResult> {
    const result = await this.drafts.update(docId, async (draft) => {
      const m = await this.load(docId, draft);
      if (m.meta.external) throw new Error(`「${m.meta.name}」是从电脑临时引用的文件，只能读取，不能修改。需要修改时请让用户先把它导入工作区。`);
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
      const entry: DraftEntry = {
        id: `e_${Date.now().toString(36)}${randomBytes(3).toString("hex")}`,
        author: input.author,
        label: input.label,
        ops: input.ops,
        at: new Date().toISOString(),
      };
      draft.entries.push(entry);
      startOver(draft);
      // The next load (after this write) resumes from here instead of replaying.
      const base = this.cache.get(docId)?.base;
      if (base) this.remember(docId, base, draft.entries.map((e) => e.id), composeOrigins(after, m.current), isHeavy(input.ops));
      return { entry, logs, diffs, after, warnings: [] as string[] };
    });
    if (this.opts.autosave && opts.persist !== false) {
      result.warnings = await this.persist(docId);
      result.logs.push(...result.warnings.map((w) => `注意：${w}`));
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

  /**
   * Write the document as the preview shows it (with the draft's changes) to `outPath`,
   * without saving a version or touching the draft. Returns the extension the content needs.
   */
  async render(docId: string, outPath: (ext: string) => string): Promise<{ path: string; ext: string; warnings: string[] }> {
    const m = await this.load(docId);
    const ext = outExt(m);
    const out = outPath(ext);
    const warnings = await writeDraft({ basePath: m.path, baseExt: m.meta.ext, base: m.initial, final: m.current, outPath: out, outExt: ext });
    return { path: out, ext, warnings };
  }

  /** Save the draft's changes as a new document; the draft is cleared. */
  async commit(docId: string, name?: string): Promise<{ meta: DocMeta; warnings: string[] }> {
    const m = await this.load(docId);
    const entries = m.draft?.entries ?? [];
    if (!entries.length) throw new Error("没有需要保存的修改");
    // A CSV holds one sheet: once sheets were added, save a workbook instead.
    const ext = outExt(m);
    const warnings: string[] = [];
    if (m.meta.ext === "xlsm") warnings.push("宏（VBA）不会保留，保存为 .xlsx");
    if (m.meta.ext === "xls") warnings.push(".xls 另存为 .xlsx，原有格式不会保留");
    if (m.meta.ext === "csv" && ext === "xlsx") warnings.push(`${csvReason(m)}，已保存为 .xlsx 工作簿`);
    const meta = await this.docs.create({
      name: name ? withExt(name, ext) : derivedName(m.meta.name, "编辑", ext),
      ext,
      parentIds: [docId],
      tool: "draft",
      summary: entries.map((e) => e.label).join("；").slice(0, 300),
      write: async (outPath) => {
        warnings.push(
          ...(await writeDraft({ basePath: m.path, baseExt: m.meta.ext, base: m.initial, final: m.current, outPath, outExt: ext })),
        );
      },
    });
    // Changes made while the file was being written aren't in it: keep the draft for those.
    if (!(await this.drafts.removeIfUnchanged(docId, m.draft?.version)))
      warnings.push("保存期间草稿又有了新的修改，草稿已保留，请检查后再保存一次");
    return { meta, warnings };
  }

  /**
   * Write the draft's changes over the document itself (the old file is kept as a backup:
   * one history entry) and clear the draft. A file that can't keep its type (.xls, .xlsm, a CSV that
   * now has several sheets) becomes an .xlsx. Throws when there is nothing to save; resolves to null when the draft changed during the write (nothing saved).
   */
  async save(docId: string): Promise<{ meta: DocMeta; warnings: string[] } | null> {
    const m = await this.load(docId);
    const entries = m.draft?.entries ?? [];
    if (!entries.length) throw new Error("没有需要保存的修改");
    const ext = outExt(m);
    const warnings: string[] = [];
    if (ext !== m.meta.ext) {
      if (m.meta.ext === "xlsm") warnings.push("宏（VBA）不会保留，已转为 .xlsx");
      if (m.meta.ext === "xls") warnings.push("已转为 .xlsx，.xls 原有格式不会保留");
      if (m.meta.ext === "csv") warnings.push(`${csvReason(m)}，已转为 .xlsx 工作簿`);
      if (m.meta.link) warnings.push(`原文件是 .${m.meta.ext}：点「保存」会在它旁边另存一份 .${ext} 并改为关联它，原文件保持不动`);
    }
    const last = entries.at(-1)!;
    const out = await saveInPlace(
      this.docs,
      this.drafts,
      m,
      (outPath) => writeDraft({ basePath: m.path, baseExt: m.meta.ext, base: m.initial, final: m.current, outPath, outExt: ext }),
      { kind: "edit", summary: entries.map((e) => e.label).join("；").slice(0, 300), author: last.author },
      ext,
      historySteps(entries),
    );
    return out && { meta: out.meta, warnings: [...warnings, ...out.warnings] };
  }

  /**
   * Write backup `backupId` with `steps` (the steps of the change recorded on it) replayed, to
   * `outPath(ext)`: undo uses it to take a change of several steps back one at a time.
   */
  async replaySteps(backupId: string, steps: HistoryStep[], outPath: (ext: string) => string): Promise<{ path: string; ext: string }> {
    // A version of its own: the cache must not take a replay of other steps for this one.
    const draft: DraftFile = { baseDocId: backupId, version: -2 - replays++, entries: steps.map((s) => ({ ...s, author: "user", at: "" }) as DraftEntry), redo: [] };
    const m = await this.load(backupId, draft);
    const ext = outExt(m);
    const out = outPath(ext);
    await writeDraft({ basePath: m.path, baseExt: m.meta.ext, base: m.initial, final: m.current, outPath: out, outExt: ext });
    // Not looked at again: keep the cache for the documents being worked on.
    this.cache.delete(backupId);
    this.checkpoints.delete(backupId);
    return { path: out, ext };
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
    if (m.draft?.entries.length) throw new Error(`「${m.meta.name}」有未保存的修改，请稍后再${opts.what}。`);
    const out = await saveInPlace(this.docs, this.drafts, m, async (p) => (await write(p), []), change, opts.ext ?? m.meta.ext);
    if (!out) throw new Error(`「${m.meta.name}」刚有新的修改，请稍后再${opts.what}。`);
    return out.meta;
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

  /**
   * Rows [from, to) for the preview. A cell's style is the file's own (fill, number format: found
   * through the cell's origin, so it follows moved rows and columns) with the draft's formatting on top.
   */
  slice(s: DraftState["sheets"][number], from: number, to: number) {
    const rows = s.rows.slice(from, to) as Cell[][];
    const formulas: [number, number, string][] = [];
    const styles: [number, number, CellStyle][] = [];
    // Column of the current sheet each origin column ended up in.
    const colAt = s.fileStyles ? new Map(s.colOrigin.flatMap((o, c) => (o === null ? [] : [[o, c] as const]))) : undefined;
    for (let r = from; r < to; r++) {
      const f = s.formulas[r];
      if (f) for (const [c, text] of Object.entries(f)) formulas.push([r, Number(c), text]);
      const ro = s.rowOrigin[r];
      const file = colAt && ro !== null && ro !== undefined ? s.fileStyles![ro] : undefined;
      const own = s.styles[r];
      if (!file && !own) continue;
      const row = new Map<number, CellStyle>();
      if (file)
        for (const [co, style] of Object.entries(file)) {
          const c = colAt!.get(Number(co));
          if (c !== undefined) row.set(c, style);
        }
      if (own)
        for (const [c, style] of Object.entries(own)) {
          // 清除格式 hides the file's formatting too.
          const { clear, ...rest } = style;
          const file = row.get(Number(c));
          row.set(
            Number(c),
            clear ? rest : { ...file, ...rest, ...(rest.border && file?.border ? { border: { ...file.border, ...rest.border } } : {}) },
          );
        }
      for (const [c, style] of row) if (Object.keys(style).length) styles.push([r, c, style]);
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

  /**
   * Cells of `sheet` whose value matches `query` (see find.ts), row by row; at most `limit`
   * (`total` counts them all).
   */
  async find(docId: string, sheet: string, query: string, opts: FindOptions = {}, limit = 10_000) {
    const m = await this.load(docId);
    const s = this.pickSheet(m.current, sheet);
    const hits: [number, number][] = [];
    let total = 0;
    if (query)
      for (let r = 0; r < s.rows.length; r++) {
        const row = s.rows[r]!;
        for (let c = 0; c < row.length; c++)
          if (matches(row[c] ?? null, query, opts)) {
            total++;
            if (hits.length < limit) hits.push([r, c]);
          }
      }
    return { hits, total, rev: this.rev(m, this.cache.get(docId)?.base) };
  }

  /**
   * The values in column `col` of the filter's rows (of the table below the detected header when the
   * sheet has no filter yet), with how many rows have each; "" for blank. Values are
   * sorted like Excel's list (numbers, then text, blank last). At most `limit` values.
   */
  async filterValues(docId: string, sheet: string, col: number, limit = 5000) {
    const m = await this.load(docId);
    const s = this.pickSheet(m.current, sheet);
    const r0 = s.filter ? s.filter.r0 : detectHeaderRow(s);
    const r1 = s.filter ? Math.max(s.filter.r1, s.rows.length - 1) : s.rows.length - 1;
    const counts = new Map<string, { n: number; v: Cell }>();
    for (let r = r0 + 1; r <= r1 && r < s.rows.length; r++) {
      const v = s.rows[r]![col] ?? null;
      const t = cellText(v);
      const x = counts.get(t);
      if (x) x.n++;
      else counts.set(t, { n: 1, v });
    }
    const values = [...counts.entries()]
      .sort(([a, x], [b, y]) => {
        if (a === "" || b === "") return a === "" ? 1 : b === "" ? -1 : 0;
        if (typeof x.v === "number" && typeof y.v === "number") return x.v - y.v;
        if (typeof x.v === "number" || typeof y.v === "number") return typeof x.v === "number" ? -1 : 1;
        return a.localeCompare(b, "zh-CN");
      })
      .slice(0, limit)
      .map(([text, { n }]) => ({ text, count: n }));
    return { values, total: counts.size, header: s.rows[r0]?.[col] ?? null, selected: s.filter?.criteria[col] ?? null };
  }

  /** Everything the preview needs for one sheet (rows: only the first window). */
  async preview(docId: string, sheet?: string) {
    const m = await this.load(docId);
    const mode: DraftMode = m.draft?.entries.length ? "draft" : "clean";
    const state = m.current;
    const s = this.pickSheet(state, sheet);
    const diff = mode === "clean" ? null : diffSheet(originSheet(m.initial, s), s);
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
      colWidths: s.colWidths ?? [],
      hiddenRows: (s.rowHidden ?? []).flatMap((x, r) => (x ? [r] : [])),
      hiddenCols: (s.colHidden ?? []).flatMap((x, c) => (x ? [c] : [])),
      filter: s.filter ?? null,
      // [row, points] of the rows the file sets a height for, where they are now.
      rowHeights: s.rowHeights ? s.rowOrigin.flatMap((o, r) => (o !== null && s.rowHeights![o] ? [[r, s.rowHeights![o]!] as [number, number]] : [])) : [],
      merges: s.merges,
      conditional: s.conditional ?? [],
      validations: s.validations ?? [],
      formulas,
      styles,
      diff,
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

let replays = 0;

/**
 * What a sheet has that a CSV can't keep: formatting, merges, sizes, hidden rows / columns, frozen
 * panes, rules, a filter (a CSV holds values only).
 */
function hasFormatting(s: DraftState["sheets"][number]): boolean {
  return Boolean(
    s.styles.some((r) => r && Object.keys(r).length) ||
      (s.mergesEdited && s.merges.length) ||
      s.colWidths?.some((w) => w !== null) ||
      s.rowHidden?.length ||
      s.colHidden?.length ||
      s.freeze ||
      s.conditional?.length ||
      s.validations?.length ||
      s.filter,
  );
}

/**
 * The type the document is written as: a CSV stays one while it is a single sheet of values; once it
 * has more sheets or formatting it becomes an .xlsx (a CSV would silently lose them).
 */
function outExt(m: Materialized): "csv" | "xlsx" {
  return m.meta.ext === "csv" && m.current.sheets.length === 1 && !hasFormatting(m.current.sheets[0]!) ? "csv" : "xlsx";
}

/** Why a CSV became an .xlsx (for the warning). */
function csvReason(m: Materialized): string {
  return m.current.sheets.length > 1 ? "CSV 只能保存一个工作表" : "CSV 不能保存格式";
}

/** Steps recorded with a change of several entries (undo takes it back one at a time); none when too large to keep. */
const MAX_STEPS_JSON = 4 * 1024 * 1024;
function historySteps(entries: DraftEntry[]): HistoryStep[] | undefined {
  if (entries.length < 2) return undefined;
  const steps = entries.map((e) => ({ id: e.id, label: e.label, ops: e.ops }));
  return JSON.stringify(steps).length <= MAX_STEPS_JSON ? steps : undefined;
}

function withExt(name: string, ext: string) {
  return new RegExp(`\\.${ext}$`, "i").test(name) ? name : `${name.replace(/\.[^.]+$/, "")}.${ext}`;
}
