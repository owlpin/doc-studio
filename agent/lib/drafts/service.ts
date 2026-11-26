import { randomBytes } from "node:crypto";
import { derivedName, type DocMeta, type DocumentStore } from "../document-store";
import type { Cell, WorkbookGrid } from "../formats/excel/read";
import { writeDraft } from "./commit";
import { applyOps, cloneState, diffSheet, initialState, isMinor, reorigin, type DraftState, type SheetDiff } from "./engine";
import type { DraftEntry, DraftFile, DraftOp } from "./ops";
import { DraftStore } from "./store";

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

export type EntryResult = { entry: DraftEntry; logs: string[]; diffs: (SheetDiff & { sheet: string })[]; after: DraftState };

/** Rows sent with the first preview; the grid fetches the rest on demand with `rows()`. */
const PREVIEW_WINDOW = 500;
const MAX_ROWS_PER_FETCH = 20_000;
const baseIds = new WeakMap<WorkbookGrid, number>();
let nextBaseId = 1;

/**
 * Drafts: every document has at most one working copy. Manual edits and agent changes append
 * entries; agent changes wait for review unless they are minor. Saving writes a new version.
 */
export class DraftService {
  readonly drafts: DraftStore;
  private cache = new Map<string, { base: WorkbookGrid; version: number; value: Materialized }>();

  constructor(
    readonly docs: DocumentStore,
    private readonly read: (path: string) => Promise<WorkbookGrid>,
  ) {
    this.drafts = new DraftStore(docs.root);
  }

  async load(docId: string, draft?: DraftFile | null): Promise<Materialized> {
    const meta = await this.docs.get(docId);
    if (meta.format !== "excel") throw new Error(`文档「${meta.name}」不是表格（格式：${meta.format}）`);
    const path = this.docs.filePath(meta);
    const base = await this.read(path);
    const d = draft === undefined ? await this.drafts.read(docId) : draft;
    const version = d?.version ?? -1;
    const hit = this.cache.get(docId);
    if (hit && hit.base === base && hit.version === version) return { ...hit.value, meta, draft: d };

    const initial = initialState(base);
    const applied = cloneState(initial);
    const entries = d?.entries ?? [];
    for (const e of entries) if (e.status === "applied") applyOps(applied, e.ops);
    const pending = entries.filter((e) => e.status === "pending");
    const reviewBase = reorigin(applied);
    let current = applied;
    if (pending.length) {
      current = cloneState(reviewBase);
      for (const e of pending) applyOps(current, e.ops);
    }
    const value: Materialized = { meta, path, draft: d, initial, applied, reviewBase, current, pending };
    this.cache.set(docId, { base, version, value });
    if (this.cache.size > 8) this.cache.delete(this.cache.keys().next().value!);
    return value;
  }

  /** Append a change. Throws (and records nothing) if an op doesn't apply. */
  async addEntry(docId: string, input: { author: DraftEntry["author"]; label: string; ops: DraftOp[] }): Promise<EntryResult> {
    return this.drafts.update(docId, async (draft) => {
      const m = await this.load(docId, draft);
      if (input.author === "user" && m.pending.length) throw new Error("请先接受或拒绝 AI 提议的修改");
      const before = reorigin(m.current);
      const after = cloneState(before);
      const logs = applyOps(after, input.ops);
      const diffs = after.sheets
        .filter((s) => input.ops.some((o) => o.sheet === s.name))
        .map((s) => ({ sheet: s.name, ...diffSheet(before.sheets.find((b) => b.name === s.name), s) }));
      const status = input.author === "user" || (m.pending.length === 0 && isMinor(diffs)) ? "applied" : "pending";
      const entry: DraftEntry = {
        id: `e_${Date.now().toString(36)}${randomBytes(3).toString("hex")}`,
        author: input.author,
        label: input.label,
        ops: input.ops,
        status,
        at: new Date().toISOString(),
      };
      draft.entries.push(entry);
      draft.redo = [];
      return { entry, logs, diffs, after };
    });
  }

  async accept(docId: string): Promise<void> {
    await this.drafts.update(docId, (d) => {
      for (const e of d.entries) e.status = "applied";
    });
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
      d.entries = kept.filter((e) => {
        if (e.status === "applied") return true;
        try {
          applyOps(state, e.ops);
          return true;
        } catch {
          dropped.push(e.label);
          return false;
        }
      });
      return { dropped };
    });
  }

  async undo(docId: string): Promise<void> {
    await this.drafts.update(docId, (d) => {
      if (d.entries.some((e) => e.status === "pending")) throw new Error("请先接受或拒绝 AI 提议的修改");
      const last = d.entries.pop();
      if (last) d.redo.push(last);
    });
  }

  async redo(docId: string): Promise<void> {
    await this.drafts.update(docId, (d) => {
      if (d.entries.some((e) => e.status === "pending")) throw new Error("请先接受或拒绝 AI 提议的修改");
      const next = d.redo.pop();
      if (next) d.entries.push({ ...next, status: "applied" });
    });
  }

  discard(docId: string): Promise<void> {
    return this.drafts.remove(docId);
  }

  /** Save accepted changes as a new version; the draft is cleared. */
  async commit(docId: string, name?: string): Promise<{ meta: DocMeta; warnings: string[] }> {
    const m = await this.load(docId);
    if (m.pending.length) throw new Error("还有待确认的 AI 修改，请先接受或拒绝后再保存");
    const entries = m.draft?.entries ?? [];
    if (!entries.length) throw new Error("没有需要保存的修改");
    const ext = m.meta.ext === "csv" ? "csv" : "xlsx";
    const warnings: string[] = [];
    if (m.meta.ext === "xlsm") warnings.push("宏（VBA）不会保留，保存为 .xlsx");
    if (m.meta.ext === "xls") warnings.push(".xls 另存为 .xlsx，原有格式不会保留");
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
    await this.drafts.remove(docId);
    return { meta, warnings };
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

  private slice(s: DraftState["sheets"][number], from: number, to: number) {
    const rows = s.rows.slice(from, to) as Cell[][];
    const formulas: [number, number, string][] = [];
    for (let r = from; r < Math.min(to, s.formulas.length); r++) {
      const f = s.formulas[r];
      if (f) for (const [c, text] of Object.entries(f)) formulas.push([r, Number(c), text]);
    }
    return { rows, formulas };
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
    const diff = mode === "clean" ? null : diffSheet(before.sheets.find((b) => b.name === s.name), s);
    if (diff && mode === "draft") diff.removedRows = []; // ghosts only while reviewing
    const { rows, formulas } = this.slice(s, 0, PREVIEW_WINDOW);
    const entries = m.draft?.entries ?? [];
    return {
      sheets: state.sheets.map((x) => ({ name: x.name, hidden: x.hidden, rowCount: x.rowCount, colCount: x.colCount })),
      sheet: s.name,
      rows,
      rowCount: s.rows.length,
      rev: this.rev(m, this.cache.get(docId)?.base),
      colCount: s.colCount,
      formulas,
      diff,
      draft: {
        mode,
        entries: entries.map((e) => ({ id: e.id, label: e.label, author: e.author, status: e.status })),
        canUndo: mode !== "review" && entries.length > 0,
        canRedo: mode !== "review" && (m.draft?.redo.length ?? 0) > 0,
      },
    };
  }
}

function withExt(name: string, ext: string) {
  return new RegExp(`\\.${ext}$`, "i").test(name) ? name : `${name.replace(/\.[^.]+$/, "")}.${ext}`;
}
