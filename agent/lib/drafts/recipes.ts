import { randomBytes } from "node:crypto";
import { mkdir, readdir, readFile, rename, rm, writeFile } from "node:fs/promises";
import path from "node:path";
import { detectHeaderRow, resolveColumn, tableFromGrid } from "../formats/excel/table";
import { applyOp, cloneState, type DraftState, type SheetState } from "./engine";
import type { DraftOp } from "./ops";
import type { DraftService } from "./service";

/**
 * A recipe is a reusable list of steps captured from a draft: cleaning (transform), sorting,
 * formatting, conditional formats, data validation, freezing. Steps tied to particular data
 * (typed cell values, inserted/deleted rows, sheet changes) are left out.
 *
 * Steps are made portable, so a table with a title row above the header, more rows or reordered
 * columns still gets the same treatment:
 * - rows are stored relative to the header row (0 = the header), and a range that ran to the last
 *   row is stored as "to the end" (r1 = END);
 * - columns are stored by header name (with the original positions as a fallback);
 * - transforms re-detect the header row when applied.
 */
export const END = -1;

type Ranged = { r0: number; r1: number; c0: number; c1: number };
/** A ranged step: rows relative to the header; `columns` = header names of c0..c1 when known. */
type RangedStep = Extract<DraftOp, { kind: "format" | "addConditional" | "clearConditional" | "addValidation" | "clearValidation" }> & {
  columns?: string[];
};
export type RecipeStep =
  | { kind: "transform"; sheet: string; ops: Extract<DraftOp, { kind: "transform" }>["ops"] }
  | { kind: "sortRows"; sheet: string; column: string; col: number; desc: boolean }
  | RangedStep
  /**
   * fromHeader: frozen rows relative to the header row (1 = through the header, 0 = only the rows
   * above it); null = no frozen rows. Recipes saved before this field stored that in `rows`.
   */
  | (Extract<DraftOp, { kind: "freeze" }> & { fromHeader?: number | null });

export type Recipe = {
  id: string;
  name: string;
  description?: string;
  createdAt: string;
  /** Document the recipe was captured from (for display). */
  source: string;
  steps: RecipeStep[];
};

export type RecipeInfo = Pick<Recipe, "id" | "name" | "description" | "createdAt" | "source"> & { steps: string[] };

const PORTABLE = new Set<DraftOp["kind"]>([
  "transform", "sortRows", "format", "addConditional", "clearConditional", "addValidation", "clearValidation", "freeze",
]);
const ID = /^r_[a-z0-9]{8,32}$/;

export function describeStep(s: RecipeStep): string {
  const span = (x: RangedStep) => {
    const cols = x.columns?.length ? `「${x.columns.join("、")}」列` : "";
    const rows =
      x.r0 === 0 && x.r1 === 0
        ? "表头"
        : x.r0 === 1 && x.r1 === END
          ? "全部数据行"
          : x.r1 === END
            ? `表头下第 ${x.r0} 行起`
            : x.r0 < 0
              ? "表头上方"
              : `表头下第 ${x.r0}-${x.r1} 行`;
    return cols ? `${cols} · ${rows}` : rows;
  };
  switch (s.kind) {
    case "transform":
      return `清洗：${s.ops.map((o) => o.op).join("、")}`;
    case "sortRows":
      return `按「${s.column}」${s.desc ? "降序" : "升序"}排序`;
    case "format":
      return `格式（${span(s)}）`;
    case "addConditional":
      return `条件格式（${span(s)}）`;
    case "addValidation":
      return `数据验证（${span(s)}）`;
    case "clearConditional":
    case "clearValidation":
      return "清除规则";
    case "freeze":
    {
      const rel = s.fromHeader === undefined ? (s.rows ? s.rows : null) : s.fromHeader;
      const cols = s.cols ? `前 ${s.cols} 列` : "";
      if (rel === null) return cols ? `冻结${cols}` : "取消冻结";
      const rows = rel <= 0 ? "冻结表头上方的行" : rel === 1 ? "冻结到表头" : `冻结到表头下 ${rel - 1} 行`;
      return cols ? `${rows}、${cols}` : rows;
    }
  }
}

export class RecipeStore {
  readonly dir: string;

  constructor(workspaceRoot: string) {
    this.dir = path.join(path.resolve(workspaceRoot), "recipes");
  }

  private file(id: string) {
    if (!ID.test(id)) throw new Error(`无效的配方 ID：${id}`);
    return path.join(this.dir, `${id}.json`);
  }

  async list(): Promise<RecipeInfo[]> {
    let names: string[];
    try {
      names = await readdir(this.dir);
    } catch {
      return [];
    }
    const out: RecipeInfo[] = [];
    for (const n of names) {
      if (!n.endsWith(".json")) continue;
      try {
        const r = JSON.parse(await readFile(path.join(this.dir, n), "utf8")) as Recipe;
        out.push({ id: r.id, name: r.name, description: r.description, createdAt: r.createdAt, source: r.source, steps: r.steps.map(describeStep) });
      } catch {
        // skip unreadable files
      }
    }
    return out.sort((a, b) => b.createdAt.localeCompare(a.createdAt));
  }

  async get(idOrName: string): Promise<Recipe> {
    if (ID.test(idOrName)) {
      try {
        return JSON.parse(await readFile(this.file(idOrName), "utf8")) as Recipe;
      } catch {
        // fall through to a name lookup
      }
    }
    const hit = (await this.list()).find((r) => r.name === idOrName.trim());
    if (!hit) throw new Error(`找不到配方「${idOrName}」`);
    return JSON.parse(await readFile(this.file(hit.id), "utf8")) as Recipe;
  }

  async save(recipe: Omit<Recipe, "id" | "createdAt">): Promise<Recipe> {
    await mkdir(this.dir, { recursive: true });
    // Same name replaces the old recipe.
    const old = (await this.list()).find((r) => r.name === recipe.name);
    const full: Recipe = { ...recipe, id: old?.id ?? `r_${randomBytes(6).toString("hex")}`, createdAt: new Date().toISOString() };
    const file = this.file(full.id);
    const tmp = `${file}.${process.pid}.tmp`;
    await writeFile(tmp, JSON.stringify(full, null, 2));
    await rename(tmp, file);
    return full;
  }

  async remove(id: string): Promise<void> {
    await rm(this.file(id), { force: true });
  }

  /** Every recipe in full, newest first. */
  async all(): Promise<Recipe[]> {
    const out: Recipe[] = [];
    for (const info of await this.list()) {
      try {
        out.push(JSON.parse(await readFile(this.file(info.id), "utf8")) as Recipe);
      } catch {
        // removed meanwhile
      }
    }
    return out;
  }

  /** Rename a recipe; names stay unique. */
  async rename(id: string, name: string): Promise<RecipeInfo> {
    const next = name.trim().slice(0, 40);
    if (!next) throw new Error("配方名称不能为空");
    const r = JSON.parse(await readFile(this.file(id), "utf8")) as Recipe;
    if ((await this.list()).some((o) => o.id !== id && o.name === next)) throw new Error(`已有名为「${next}」的配方`);
    const file = this.file(id);
    const tmp = `${file}.${process.pid}.tmp`;
    await writeFile(tmp, JSON.stringify({ ...r, name: next }, null, 2));
    await rename(tmp, file);
    return (await this.list()).find((o) => o.id === id)!;
  }
}

/** Header name of column `col` in a sheet (for portable steps). */
function headerName(s: SheetState, col: number): string {
  const t = tableFromGrid(s);
  return t.columns[col] ?? "";
}

/** Header names for columns c0..c1 (undefined when any of them has no real header). */
function headerNames(s: SheetState, c0: number, c1: number): string[] | undefined {
  const t = tableFromGrid(s);
  const out: string[] = [];
  for (let c = c0; c <= c1; c++) {
    const n = t.columns[c];
    if (!n || /^列[A-Z]+$/.test(n)) return undefined;
    out.push(n);
  }
  return out;
}

/** Capture the accepted steps of a document's draft as a recipe (not saved yet). */
export async function recipeFromDraft(service: DraftService, docId: string): Promise<{ steps: RecipeStep[]; skipped: number; source: string }> {
  const m = await service.load(docId);
  if (m.pending.length) throw new Error("还有待确认的 AI 修改，请先接受或拒绝");
  const entries = m.draft?.entries.filter((e) => e.status === "applied") ?? [];
  if (!entries.length) throw new Error("这个文档还没有修改，没有可以存为配方的步骤");
  // Replay to know each step's sheet state (row counts for "to the end", header names for sorting).
  const state: DraftState = cloneState(m.initial);
  const steps: RecipeStep[] = [];
  let skipped = 0;
  for (const e of entries) {
    for (const op of e.ops) {
      const sheet = state.sheets.find((s) => s.name === op.sheet);
      if (PORTABLE.has(op.kind) && sheet) {
        const last = sheet.rows.length - 1;
        const h = detectHeaderRow(sheet);
        if (op.kind === "transform") steps.push({ kind: "transform", sheet: op.sheet, ops: op.ops });
        else if (op.kind === "sortRows") steps.push({ kind: "sortRows", sheet: op.sheet, column: headerName(sheet, op.col), col: op.col, desc: op.desc });
        else if (op.kind === "freeze") steps.push({ ...op, fromHeader: op.rows ? op.rows - h : null });
        else {
          const x = op as RangedStep;
          steps.push({
            ...x,
            r0: x.r0 - h,
            r1: x.r1 >= last && x.r0 <= last ? END : x.r1 - h,
            columns: headerNames(sheet, x.c0, x.c1),
          });
        }
      } else skipped++;
      applyOp(state, op);
    }
  }
  if (!steps.length) throw new Error("草稿里只有改单元格、增删行之类与具体数据绑定的修改，没有可复用的步骤");
  return { steps, skipped, source: m.meta.name };
}

/**
 * Turn a recipe into draft ops for a document. Sheets are matched by name; a recipe that only
 * touches one sheet is applied to `sheet` (default: the first visible sheet) when names differ.
 */
export function recipeOps(recipe: Recipe, state: DraftState, sheet?: string): { ops: DraftOp[]; notes: string[] } {
  const names = [...new Set(recipe.steps.map((s) => s.sheet))];
  const fallback = sheet ?? state.sheets.find((s) => !s.hidden)?.name ?? state.sheets[0]?.name;
  if (sheet !== undefined && !state.sheets.some((s) => s.name === sheet)) throw new Error(`这个文档里没有名为「${sheet}」的工作表`);
  const mapSheet = (n: string) => {
    if (sheet && names.length === 1) return sheet;
    if (state.sheets.some((s) => s.name === n)) return n;
    if (names.length === 1 && fallback) return fallback;
    throw new Error(`配方用到的工作表「${n}」在这个文档里不存在`);
  };
  const notes: string[] = [];
  // Replay as we go so header detection and "to the end" use the state each step will see.
  const work = cloneState(state);
  const ops: DraftOp[] = [];
  for (const step of recipe.steps) {
    const target = mapSheet(step.sheet);
    const s = work.sheets.find((x) => x.name === target)!;
    let op: DraftOp;
    if (step.kind === "transform") op = { kind: "transform", sheet: target, headerRow: detectHeaderRow(s), ops: step.ops };
    else if (step.kind === "sortRows") {
      let col = step.col;
      try {
        col = resolveColumn(tableFromGrid(s), step.column);
      } catch {
        notes.push(`没有找到列「${step.column}」，按原来的第 ${step.col + 1} 列排序`);
      }
      op = { kind: "sortRows", sheet: target, col, desc: step.desc };
    } else if (step.kind === "freeze") {
      const h = detectHeaderRow(s);
      const { fromHeader, ...freeze } = step;
      const rows =
        fromHeader === undefined
          ? step.rows ? Math.max(0, step.rows + h) : 0 // older recipes
          : fromHeader === null ? 0 : Math.max(1, fromHeader + h);
      op = { ...freeze, sheet: target, rows };
    } else {
      const h = detectHeaderRow(s);
      const { columns, ...rest } = step;
      let c0 = step.c0;
      let c1 = step.c1;
      if (columns?.length) {
        try {
          const t = tableFromGrid(s);
          const idx = columns.map((n) => resolveColumn(t, n));
          const lo = Math.min(...idx);
          const hi = Math.max(...idx);
          if (hi - lo === idx.length - 1) [c0, c1] = [lo, hi];
          else notes.push(`「${columns.join("、")}」在这张表里不相邻，按原来的列位置设置`);
        } catch {
          notes.push(`没有找到列「${columns.join("、")}」，按原来的列位置设置`);
        }
      }
      const r0 = Math.max(0, step.r0 + h);
      const r1 = step.r1 === END ? Math.max(r0, s.rows.length - 1) : Math.max(r0, step.r1 + h);
      op = { ...rest, sheet: target, r0, r1, c0, c1 } as DraftOp;
    }
    applyOp(work, op); // throws (with a clear message) if a step doesn't fit this table
    ops.push(op);
  }
  return { ops, notes };
}

/** Apply a saved recipe to a document's draft (the AI tool and the recipe menu both use this). */
export async function applyRecipe(service: DraftService, store: RecipeStore, docId: string, recipe: string, sheet?: string) {
  const r = await store.get(recipe);
  const m = await service.load(docId);
  const { ops, notes } = recipeOps(r, m.current, sheet);
  const result = await service.addEntry(docId, { author: "agent", label: `套用配方「${r.name}」`, ops });
  return { recipe: r, name: m.meta.name, notes, ...result };
}

/**
 * Header names a recipe reads (columns it creates itself don't count): what a table needs for the
 * recipe to fit it.
 */
export function recipeColumns(recipe: Recipe): Set<string> {
  const need = new Set<string>();
  const made = new Set<string>();
  const use = (c: unknown) => {
    if (typeof c === "string" && c.trim() && !made.has(c)) need.add(c);
  };
  for (const s of recipe.steps) {
    if (s.kind === "transform") {
      for (const op of s.ops as Record<string, unknown>[]) {
        use(op.column);
        use(op.from);
        for (const c of (op.columns as unknown[] | undefined) ?? []) use(c);
        for (const w of (op.where as { column?: unknown }[] | undefined) ?? []) use(w.column);
        for (const b of (op.by as { column?: unknown }[] | undefined) ?? []) use(b.column);
        if (typeof op.expr === "string") for (const [, c] of op.expr.matchAll(/\[([^\]]+)\]/g)) use(c);
        for (const out of [op.to, op.name, ...(Array.isArray(op.into) ? op.into : [op.into])]) if (typeof out === "string") made.add(out);
      }
    } else if (s.kind === "sortRows") use(s.column);
    else if ("columns" in s) for (const c of s.columns ?? []) use(c);
  }
  return need;
}

/**
 * Recipes that fit a workbook: every column the recipe reads is a header of one of its sheets
 * (recipes reading fewer than two named columns are too generic to suggest). Recipes captured from
 * a document of the same name are left out.
 */
export function matchRecipes(recipes: Recipe[], state: DraftState, docName: string): { id: string; name: string; sheet: string }[] {
  const out: { id: string; name: string; sheet: string }[] = [];
  for (const r of recipes) {
    if (r.source === docName || recipeColumns(r).size < 2) continue;
    const sheet = recipeFits(r, state);
    if (sheet) out.push({ id: r.id, name: r.name, sheet });
  }
  return out;
}

/**
 * The sheet a recipe fits (has every column it reads; a sheet of the recipe's own name first), or
 * null. A recipe that reads no named columns fits the first visible sheet.
 */
export function recipeFits(recipe: Recipe, state: DraftState): string | null {
  const need = [...recipeColumns(recipe)];
  const own = new Set(recipe.steps.map((s) => s.sheet));
  const fits = state.sheets.filter((s) => !s.hidden).filter((s) => {
    if (!need.length) return true;
    const cols = new Set(tableFromGrid(s).columns);
    return need.every((c) => cols.has(c));
  });
  return (fits.find((s) => own.has(s.name)) ?? fits[0])?.name ?? null;
}

export type BatchResult = {
  docId: string;
  name: string;
  ok: boolean;
  /** Draft status after applying (pending = waits for review). */
  status?: "applied" | "pending";
  /** The saved version when `save` was asked for. */
  saved?: { docId: string; name: string };
  notes: string[];
  error?: string;
};

/**
 * Apply a recipe to several documents, each on the sheet it fits. With `save`, each result is
 * accepted and saved as a new version right away (the originals stay). One document failing doesn't
 * stop the others.
 */
export async function applyRecipeToMany(
  service: DraftService,
  store: RecipeStore,
  recipe: string,
  docIds: string[],
  opts: { save?: boolean } = {},
): Promise<{ recipe: string; results: BatchResult[] }> {
  const r = await store.get(recipe);
  const results: BatchResult[] = [];
  for (const docId of [...new Set(docIds)]) {
    let name = docId;
    try {
      const m = await service.load(docId);
      name = m.meta.name;
      if (m.pending.length) throw new Error("有待确认的 AI 修改，已跳过");
      if (opts.save && m.draft?.entries.length) throw new Error("有未保存的修改，已跳过（请先保存或放弃）");
      const sheet = recipeFits(r, m.current);
      if (!sheet) throw new Error("表头和配方不一致，已跳过");
      const out = await applyRecipe(service, store, docId, r.id, sheet);
      const result: BatchResult = { docId, name, ok: true, status: out.entry.status, notes: out.notes };
      if (opts.save) {
        if (out.entry.status === "pending") await service.accept(docId);
        const { meta, warnings } = await service.commit(docId);
        result.saved = { docId: meta.id, name: meta.name };
        result.notes.push(...warnings);
      }
      results.push(result);
    } catch (e) {
      results.push({ docId, name, ok: false, notes: [], error: (e as Error).message });
    }
  }
  return { recipe: r.name, results };
}
