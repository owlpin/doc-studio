import { compareTextNumeric, spliceAll } from "../array";
import { colLetter } from "../formats/excel/a1";
import { dateSerial, evaluateFormula, formulaRefs, OutOfBudget, Unsupported, type Workbook } from "../formats/excel/formula-eval";
import type { Cell, SheetGrid, WorkbookGrid } from "../formats/excel/read";
import { applyTransforms, detectHeaderRow, resolveFormula, rowSource, tableFooter, tableFromGrid } from "../formats/excel/table";
import { cellText, replaced } from "./find";
import type { CellStyle, ConditionalFormat, DataValidation, DraftOp, SheetFilter } from "./ops";

/**
 * A sheet inside a draft. Besides the values it tracks provenance: rowOrigin[r] / colOrigin[c]
 * is the row / column of the *starting* state this cell came from (null = inserted). The diff
 * view and the style-preserving writer are both built on these.
 *
 * Invariant: every row array has exactly `colCount` cells.
 */
export type SheetState = SheetGrid & {
  /** `merges` were changed by merge / unmerge ops: the saved file gets exactly these merges. */
  mergesEdited?: boolean;
  /** `filter` was changed by filter ops: the saved file gets exactly this AutoFilter. */
  filterEdited?: boolean;
  formulas: (Record<number, string> | undefined)[];
  /** Formatting overrides (on top of the file's style), row-aligned and moving with rows like formulas. */
  styles: (Record<number, CellStyle> | undefined)[];
  rowOrigin: (number | null)[];
  colOrigin: (number | null)[];
  /** Name of this sheet in the starting state (null = sheet added since). Survives renames. */
  sheetOrigin: string | null;
  /** For a duplicated sheet: the starting-state sheet it was copied from (rows/cols index into it). */
  copiedFrom?: string | null;
  /** Frozen panes: the file's, or as set in the draft (undefined: none). */
  freeze?: { rows: number; cols: number };
  /**
   * Conditional formats: the file's (of the kinds the draft can add) and the draft's. Ranges follow
   * row/column inserts and deletes. Written back only when they differ from the starting state's.
   */
  conditional?: ConditionalFormat[];
  /** Data validations, like `conditional`. */
  validations?: DataValidation[];
};

/** The sheet of `before` that `s` descends from (by identity, not by its current name). */
export function originSheet(before: DraftState, s: SheetState): SheetState | undefined {
  return s.sheetOrigin === null ? undefined : before.sheets.find((b) => b.name === s.sheetOrigin);
}

/**
 * A workbook-level name. `from` is its reference in the starting state (set once a sheet
 * rename/delete or a row/column insert/delete rewrote `ref`), so the writer can find it in the file.
 */
export type DefinedName = WorkbookGrid["definedNames"][number] & { from?: string };

export type DraftState = { sheets: SheetState[]; definedNames: DefinedName[] };

/**
 * Copy-on-write, at two levels: a sheet's arrays are copied (shallowly) the first time a state
 * mutates it, and each row / formula record is copied the first time it is written. Editing one
 * cell of a large sheet therefore costs O(rows) pointer copies, not a copy of every cell.
 * `owned` maps a sheet this module copied to the rows/records it has copied for it.
 */
const owned = new WeakMap<SheetState, WeakSet<object>>();

/** Wrap a parsed workbook as a draft starting point (shares arrays until first mutation). */
export function initialState(wb: WorkbookGrid): DraftState {
  const state: DraftState = {
    definedNames: wb.definedNames,
    sheets: wb.sheets.map((g) => ({
      ...g,
      formulas: g.formulas ?? [],
      styles: [],
      rowOrigin: g.rows.map((_, i) => i),
      colOrigin: Array.from({ length: g.colCount }, (_, i) => i),
      sheetOrigin: g.name,
    })),
  };
  // Formulas saved without a cached result (written by other tools) show their value too.
  recalc(state, "missing");
  return state;
}

/** Same content, provenance reset to identity (diff a later step against this one). */
export function reorigin(state: DraftState): DraftState {
  return {
    definedNames: state.definedNames,
    sheets: state.sheets.map((s) => ({
      ...s,
      rowOrigin: s.rows.map((_, i) => i),
      colOrigin: Array.from({ length: s.colCount }, (_, i) => i),
      sheetOrigin: s.name,
      copiedFrom: undefined,
      // Indexed by the old origins: dropped rather than shown on the wrong cells.
      fileStyles: undefined,
    })),
  };
}

/**
 * `state`'s origins index into `base` (e.g. a reorigin()ed snapshot); return the same content
 * with origins pointing into whatever `base`'s origins point into.
 */
export function composeOrigins(state: DraftState, base: DraftState): DraftState {
  return {
    definedNames: state.definedNames,
    sheets: state.sheets.map((s) => {
      // Rows of a copy index into the sheet it was copied from.
      const via = s.copiedFrom ?? s.sheetOrigin;
      const b = via === null || via === undefined ? undefined : base.sheets.find((x) => x.name === via);
      const mapped = {
        sheetOrigin: s.sheetOrigin === null ? null : (base.sheets.find((x) => x.name === s.sheetOrigin)?.sheetOrigin ?? null),
        copiedFrom: s.copiedFrom ? (b?.copiedFrom ?? b?.sheetOrigin ?? null) : b?.copiedFrom,
      };
      if (!b) return { ...s, ...mapped, rowOrigin: s.rowOrigin.map(() => null), colOrigin: s.colOrigin.map(() => null), fileStyles: undefined };
      return {
        ...s,
        ...mapped,
        // The file's styles are indexed like `b`'s origins, which the composed origins now point into.
        fileStyles: b.fileStyles,
        rowOrigin: s.rowOrigin.map((o) => (o === null ? null : (b.rowOrigin[o] ?? null))),
        colOrigin: s.colOrigin.map((o) => (o === null ? null : (b.colOrigin[o] ?? null))),
      };
    }),
  };
}

function own(state: DraftState, i: number): SheetState {
  const s = state.sheets[i]!;
  if (owned.has(s)) return s;
  const copy: SheetState = {
    ...s,
    rows: [...s.rows],
    formulas: [...s.formulas],
    styles: [...s.styles],
    rowOrigin: [...s.rowOrigin],
    colOrigin: [...s.colOrigin],
    merges: [...s.merges],
  };
  owned.set(copy, new WeakSet());
  state.sheets[i] = copy;
  return copy;
}

/** Row `r` of an owned sheet, copied (and padded to colCount) before its first write. */
function rowW(s: SheetState, r: number): Cell[] {
  const mine = owned.get(s)!;
  const row = s.rows[r]!;
  if (mine.has(row)) return row;
  const copy = row.length >= s.colCount ? [...row] : Array.from({ length: s.colCount }, (_, c) => row[c] ?? null);
  mine.add(copy);
  s.rows[r] = copy;
  return copy;
}

/** Per-row record (formulas / styles) of row `r`, copied before its first write (created when `create`). */
function recordW<K extends "formulas" | "styles">(s: SheetState, key: K, r: number, create: boolean): NonNullable<SheetState[K][number]> | undefined {
  type Rec = NonNullable<SheetState[K][number]>;
  const list = s[key] as (Rec | undefined)[];
  const mine = owned.get(s)!;
  while (list.length <= r) list.push(undefined);
  const rec = list[r];
  if (!rec) {
    if (!create) return undefined;
    const fresh = {} as Rec;
    mine.add(fresh);
    return (list[r] = fresh);
  }
  if (mine.has(rec)) return rec;
  const copy = { ...rec } as Rec;
  mine.add(copy);
  return (list[r] = copy);
}
const formulasW = (s: SheetState, r: number, create: boolean) => recordW(s, "formulas", r, create);

/** Merge a style change into an override (null removes an attribute; clear resets). */
function mergeStyle(prev: CellStyle | undefined, change: CellStyle): CellStyle | undefined {
  const out: CellStyle = change.clear ? { clear: true } : { ...prev };
  for (const [k, v] of Object.entries(change) as [keyof CellStyle, unknown][]) {
    if (k === "clear") continue;
    if (v === null) delete out[k];
    // Border sides add up: setting the bottom keeps the top set before.
    else if (k === "border") out.border = { ...out.border, ...(v as CellStyle["border"]) };
    else if (v !== undefined) (out as Record<string, unknown>)[k] = v;
  }
  return Object.keys(out).length ? out : undefined;
}

/** A row's per-column record re-keyed through `origins` (new column c came from origins[c]). */
function remapRecord<T>(src: Record<number, T> | undefined, origins: (number | undefined)[]): Record<number, T> | undefined {
  if (!src) return undefined;
  let out: Record<number, T> | undefined;
  origins.forEach((oc, c) => {
    if (oc !== undefined && src[oc] !== undefined) (out ??= {})[c] = src[oc]!;
  });
  return out;
}

/** Mark freshly built rows/records as owned so later writes don't copy them again. */
function adopt(s: SheetState, items: Iterable<object | undefined>) {
  const mine = owned.get(s)!;
  for (const x of items) if (x) mine.add(x);
}

function sheetIndex(state: DraftState, name: string): number {
  const i = state.sheets.findIndex((s) => s.name === name);
  if (i < 0) throw new Error(`工作表「${name}」不存在`);
  return i;
}

function recount(s: SheetState) {
  s.rowCount = s.rows.length;
  let n = 0;
  for (const f of s.formulas) if (f) n += Object.keys(f).length;
  s.formulaCount = n;
}

function growCols(s: SheetState, width: number) {
  if (width <= s.colCount) return;
  s.colCount = width;
  for (let r = 0; r < s.rows.length; r++) {
    const row = rowW(s, r);
    while (row.length < width) row.push(null);
  }
  while (s.colOrigin.length < width) s.colOrigin.push(null);
}

function growRows(s: SheetState, count: number) {
  while (s.rows.length < count) {
    const row = new Array<Cell>(s.colCount).fill(null);
    adopt(s, [row]);
    s.rows.push(row);
    s.rowOrigin.push(null);
  }
}

/** How far a `grow` format may extend the sheet past its data. */
const GROW_ROWS = 1000;
const GROW_COLS = 100;

/** Apply one op in place. Returns a human-readable log line. */
export function applyOp(state: DraftState, op: DraftOp): string {
  switch (op.kind) {
    case "addSheet":
    case "renameSheet":
    case "deleteSheet":
    case "duplicateSheet":
    case "moveSheet":
      return applySheetOp(state, op);
  }
  const i = sheetIndex(state, op.sheet);
  const s = own(state, i);
  switch (op.kind) {
    case "setCells": {
      for (const cell of op.cells) {
        growCols(s, cell.c + 1);
        growRows(s, cell.r + 1);
        rowW(s, cell.r)[cell.c] = cell.v === "" ? null : cell.v;
        if (cell.f) {
          const f = normalizeFormula(cell.f.replace(/^=/, ""));
          formulasW(s, cell.r, true)![cell.c] = cell.from ? translateFormula(f, cell.r - cell.from.r, cell.c - cell.from.c) : f;
        }
        else if (s.formulas[cell.r]?.[cell.c] !== undefined) delete formulasW(s, cell.r, false)![cell.c];
      }
      recount(s);
      return `修改 ${op.cells.length} 个单元格`;
    }
    case "clearRange": {
      let n = 0;
      const r1 = Math.min(op.r1, s.rows.length - 1);
      const c1 = Math.min(op.c1, s.colCount - 1);
      for (let r = op.r0; r <= r1; r++) {
        const row0 = s.rows[r]!;
        const f0 = s.formulas[r];
        let dirty = false;
        for (let c = op.c0; c <= c1; c++) if ((row0[c] ?? null) !== null || f0?.[c] !== undefined) dirty = true;
        if (!dirty) continue;
        const row = rowW(s, r);
        const f = f0 ? formulasW(s, r, false) : undefined;
        for (let c = op.c0; c <= c1; c++) {
          if (row[c] !== null || f?.[c] !== undefined) n++;
          row[c] = null;
          if (f) delete f[c];
        }
      }
      recount(s);
      return `清除 ${n} 个单元格`;
    }
    case "insertRows":
    case "deleteRows": {
      const at = Math.min(op.at, s.rows.length);
      while (s.formulas.length < at) s.formulas.push(undefined);
      if (op.kind === "insertRows") {
        const blank = Array.from({ length: op.count }, () => new Array<Cell>(s.colCount).fill(null));
        adopt(s, blank);
        spliceAll(s.rows, at, 0, blank);
        spliceAll(s.formulas, at, 0, new Array(op.count).fill(undefined));
        while (s.styles.length < at) s.styles.push(undefined);
        spliceAll(s.styles, at, 0, new Array(op.count).fill(undefined));
        spliceAll(s.rowOrigin, at, 0, new Array<null>(op.count).fill(null));
      } else {
        s.rows.splice(at, op.count);
        s.formulas.splice(at, op.count);
        s.styles.splice(at, op.count);
        s.rowOrigin.splice(at, op.count);
      }
      s.rowHidden = spliceFlags(s.rowHidden, at, op.kind === "insertRows" ? op.count : -op.count);
      if (s.filter) {
        s.filter = shiftFilter(s.filter, "row", at, op.kind === "insertRows" ? op.count : -op.count);
        s.filterEdited = true;
      }
      shiftAllFormulas(state, s.name, "row", at, op.kind === "insertRows" ? op.count : -op.count);
      shiftConditional(s, "row", at, op.kind === "insertRows" ? op.count : -op.count);
      shiftMerges(s, "row", at, op.kind === "insertRows" ? op.count : -op.count);
      recount(s);
      return `${op.kind === "insertRows" ? "插入" : "删除"} ${op.count} 行（第 ${at + 1} 行${op.kind === "insertRows" ? "前" : "起"}）`;
    }
    case "insertCols":
    case "deleteCols": {
      const at = Math.min(op.at, s.colCount);
      const insert = op.kind === "insertCols";
      for (let r = 0; r < s.rows.length; r++) {
        const row = rowW(s, r);
        if (insert) spliceAll(row, at, 0, new Array<Cell>(op.count).fill(null));
        else row.splice(at, op.count);
      }
      if (insert) spliceAll(s.colOrigin, at, 0, new Array<null>(op.count).fill(null));
      else s.colOrigin.splice(at, op.count);
      s.colHidden = spliceFlags(s.colHidden, at, insert ? op.count : -op.count);
      if (s.filter) {
        s.filter = shiftFilter(s.filter, "col", at, insert ? op.count : -op.count);
        s.filterEdited = true;
      }
      if (s.colWidths?.length) {
        // New columns take the width of the column to their left, as the saved file does.
        const widths = [...s.colWidths];
        if (insert) {
          if (at <= widths.length) widths.splice(at, 0, ...new Array<number | null>(op.count).fill(at > 0 ? (widths[at - 1] ?? null) : null));
        } else widths.splice(at, op.count);
        while (widths.length && widths.at(-1) === null) widths.pop();
        s.colWidths = widths;
      }
      s.colCount = insert ? s.colCount + op.count : Math.max(0, s.colCount - Math.min(op.count, s.colCount - at));
      s.formulas = s.formulas.map((f) => (f ? remapKeys(f, at, insert ? op.count : -op.count) : f));
      s.styles = s.styles.map((f) => (f ? remapKeys(f, at, insert ? op.count : -op.count) : f));
      adopt(s, s.formulas);
      adopt(s, s.styles);
      shiftAllFormulas(state, s.name, "col", at, insert ? op.count : -op.count);
      shiftConditional(s, "col", at, insert ? op.count : -op.count);
      shiftMerges(s, "col", at, insert ? op.count : -op.count);
      recount(s);
      return `${insert ? "插入" : "删除"} ${op.count} 列（${colLetter(at)} 列${insert ? "前" : "起"}）`;
    }
    case "format": {
      // Formatting doesn't grow the sheet (a range past the data, like A1:Z1000 on a small table
      // or a whole column, only covers the cells that exist) unless `grow` asks for it: a range
      // the user picked by hand. Even then by at most GROW_ROWS / GROW_COLS past the data.
      if (op.grow) {
        growCols(s, Math.min(op.c1 + 1, s.colCount + GROW_COLS));
        growRows(s, Math.min(op.r1 + 1, s.rows.length + GROW_ROWS));
        recount(s);
      }
      const r1 = Math.min(op.r1, s.rows.length - 1);
      const c1 = Math.min(op.c1, s.colCount - 1);
      if (r1 < op.r0 || c1 < op.c0) return "范围内没有单元格，未设置格式";
      for (let r = op.r0; r <= r1; r++) {
        const rec = recordW(s, "styles", r, true)!;
        for (let c = op.c0; c <= c1; c++) {
          const next = mergeStyle(rec[c], op.style);
          if (next) rec[c] = next;
          else delete rec[c];
        }
        if (!Object.keys(rec).length) s.styles[r] = undefined;
      }
      return `设置 ${(r1 - op.r0 + 1) * (c1 - op.c0 + 1)} 个单元格的格式`;
    }
    case "addValidation": {
      // A new rule replaces older ones on the cells it covers (as in Excel); the rest keep theirs.
      s.validations = [...subtractRect(s.validations ?? [], op), { r0: op.r0, r1: op.r1, c0: op.c0, c1: op.c1, rule: op.rule }];
      return `添加数据验证（${colLetter(op.c0)}${op.r0 + 1}:${colLetter(op.c1)}${op.r1 + 1}）`;
    }
    case "clearValidation": {
      s.validations = subtractRect(s.validations ?? [], op);
      return `清除 ${colLetter(op.c0)}${op.r0 + 1}:${colLetter(op.c1)}${op.r1 + 1} 的数据验证`;
    }
    case "addConditional": {
      const cf: ConditionalFormat = { r0: op.r0, r1: op.r1, c0: op.c0, c1: op.c1, ...op.rule };
      s.conditional = [...(s.conditional ?? []), cf];
      return `添加条件格式（${colLetter(op.c0)}${op.r0 + 1}:${colLetter(op.c1)}${op.r1 + 1}）`;
    }
    case "clearConditional": {
      // Like Excel's "clear rules from selected cells": rules keep applying outside the selection.
      s.conditional = subtractRect(s.conditional ?? [], op);
      return `清除 ${colLetter(op.c0)}${op.r0 + 1}:${colLetter(op.c1)}${op.r1 + 1} 的条件格式`;
    }
    case "merge":
    case "unmerge": {
      const r1 = Math.max(op.r0, op.r1);
      const c1 = Math.max(op.c0, op.c1);
      const overlaps = (m: string) => {
        const x = mergeRect(m);
        return !!x && x.r0 <= r1 && x.r1 >= op.r0 && x.c0 <= c1 && x.c1 >= op.c0;
      };
      const kept = s.merges.filter((m) => !overlaps(m));
      const range = `${colLetter(op.c0)}${op.r0 + 1}:${colLetter(c1)}${r1 + 1}`;
      if (op.kind === "unmerge") {
        if (kept.length === s.merges.length) return `${range} 没有合并单元格`;
        s.merges = kept;
        s.mergesEdited = true;
        return `取消合并 ${range}`;
      }
      if (op.r0 === r1 && op.c0 === c1) throw new Error("合并至少需要两个单元格");
      // Only the top-left value stays, as in Excel.
      growCols(s, c1 + 1);
      growRows(s, r1 + 1);
      for (let r = op.r0; r <= r1; r++) {
        const row = s.rows[r]!;
        const f = s.formulas[r];
        if (!row.some((v, c) => c >= op.c0 && c <= c1 && (r !== op.r0 || c !== op.c0) && (v !== null || f?.[c] !== undefined))) continue;
        const w = rowW(s, r);
        const fw = f ? formulasW(s, r, false) : undefined;
        for (let c = op.c0; c <= c1; c++) {
          if (r === op.r0 && c === op.c0) continue;
          w[c] = null;
          if (fw) delete fw[c];
        }
      }
      recount(s);
      s.merges = [...kept, range];
      s.mergesEdited = true;
      return `合并 ${range}`;
    }
    case "filter": {
      let f = s.filter;
      if (!f) {
        const h = detectHeaderRow(s);
        f = { r0: h, r1: Math.max(h, s.rows.length - 1), c0: 0, c1: Math.max(0, s.colCount - 1), criteria: {} };
      }
      // As Excel's 重新应用: the range takes in rows added below it.
      let last = s.rows.length - 1;
      while (last > f.r1 && s.rows[last]!.every(isBlank)) last--;
      f = { ...f, r1: Math.max(f.r1, last), c1: Math.max(f.c1, op.col), c0: Math.min(f.c0, op.col), criteria: { ...f.criteria } };
      if (op.values) f.criteria[op.col] = [...new Set(op.values)];
      else delete f.criteria[op.col];
      if (f.kept?.[op.col] !== undefined) {
        const { [op.col]: _replaced, ...rest } = f.kept;
        f.kept = Object.keys(rest).length ? rest : undefined;
      }
      s.filter = f;
      s.filterEdited = true;
      const hidden = applyFilter(s, f);
      return op.values ? `筛选 ${colLetter(op.col)} 列（隐藏 ${hidden} 行）` : `清除 ${colLetter(op.col)} 列的筛选`;
    }
    case "clearFilter": {
      const f = s.filter;
      if (!f) return "没有筛选";
      s.filter = undefined;
      s.filterEdited = true;
      s.rowHidden = s.rowHidden && trimFlags(s.rowHidden.map((x, r) => (r > f.r0 && r <= f.r1 ? undefined : x)) as boolean[]);
      return "关闭筛选";
    }
    case "replace": {
      const opts = { matchCase: op.matchCase, whole: op.whole };
      let n = 0;
      const one = (r: number, c: number) => {
        if (s.formulas[r]?.[c] !== undefined) return;
        const v = s.rows[r]?.[c] ?? null;
        const next = replaced(v, op.find, op.with, opts);
        if (next === undefined || next === v) return;
        rowW(s, r)[c] = next;
        n++;
      };
      if (op.cells) for (const { r, c } of op.cells) one(r, c);
      else for (let r = 0; r < s.rows.length; r++) for (let c = 0; c < s.colCount; c++) one(r, c);
      recount(s);
      return `把「${op.find}」替换为「${op.with}」，共 ${n} 处`;
    }
    case "hideRows":
    case "hideCols": {
      const key = op.kind === "hideRows" ? "rowHidden" : "colHidden";
      // Replaced, not mutated: the array is shared with the states this one was copied from.
      const flags = [...(s[key] ?? [])];
      for (let i = op.at; i < op.at + op.count; i++) {
        if (op.hidden) flags[i] = true;
        else delete flags[i];
      }
      s[key] = trimFlags(flags);
      const what = op.kind === "hideRows" ? `第 ${op.at + 1}${op.count > 1 ? `-${op.at + op.count}` : ""} 行` : `${colLetter(op.at)}${op.count > 1 ? `-${colLetter(op.at + op.count - 1)}` : ""} 列`;
      return `${op.hidden ? "隐藏" : "取消隐藏"}${what}`;
    }
    case "colWidth": {
      // Replaced, not mutated: the array is shared with the states this one was copied from.
      const widths = [...(s.colWidths ?? [])];
      for (let c = op.c0; c <= op.c1; c++) {
        while (widths.length <= c) widths.push(null);
        widths[c] = op.width;
      }
      while (widths.length && widths.at(-1) === null) widths.pop();
      s.colWidths = widths;
      return `设置 ${colLetter(op.c0)}${op.c1 > op.c0 ? `:${colLetter(op.c1)}` : ""} 列宽`;
    }
    case "freeze":
      s.freeze = { rows: op.rows, cols: op.cols };
      return op.rows || op.cols ? `冻结前 ${op.rows} 行、前 ${op.cols} 列` : "取消冻结";
    case "transform":
      return applyTransformOp(s, op.headerRow, op.ops);
    case "sortRows":
      return sortRowsOp(s, op.col, op.desc);
  }
}

const BAD_SHEET_CHARS = /[\\/?*[\]:]/;

function checkSheetName(state: DraftState, name: string, except?: string): string {
  const n = name.trim();
  if (!n) throw new Error("工作表名称不能为空");
  if (n.length > 31) throw new Error(`工作表名称「${n}」超过 31 个字符`);
  if (BAD_SHEET_CHARS.test(n)) throw new Error(`工作表名称不能包含 \\ / ? * [ ] : 这些字符`);
  if (/^'|'$/.test(n)) throw new Error("工作表名称不能以单引号开头或结尾");
  const lower = n.toLowerCase();
  if (state.sheets.some((s) => s.name.toLowerCase() === lower && s.name !== except)) throw new Error(`已存在名为「${n}」的工作表`);
  return n;
}

/** Sheet name as it appears in a formula reference. */
export function quoteSheet(name: string): string {
  return /^[A-Za-z_À-￿][\w.À-￿]*$/.test(name) && !/^[A-Za-z]{1,3}\d+$/.test(name) ? name : `'${name.replace(/'/g, "''")}'`;
}

/** Point references at sheet `from` to `to` (null: the sheet was deleted -> #REF!). */
function retargetSheetRefs(state: DraftState, from: string, to: string | null) {
  const lower = from.toLowerCase();
  // As written in a formula: a quote in the name is doubled ('Bob''s'!A1).
  const written = lower.replace(/'/g, "''");
  const retarget = (f: string) => {
    // Whole columns / rows (明细!A:A, 明细!2:5) first, then A1 references.
    const whole = rewriteWholeRefs(f, (w, text) => {
      if (w.sheet?.toLowerCase() !== lower) return text;
      return to === null ? "#REF!" : `${quoteSheet(to)}!${text.slice(text.lastIndexOf("!") + 1)}`;
    });
    return rewriteRefs(whole, (r, text) => (r.sheet?.toLowerCase() === lower ? (to === null ? "#REF!" : formatRef(quoteSheet(to), r)) : text));
  };
  // Defined names (shared between states: replace the array, never mutate it).
  if (state.definedNames.some((n) => n.ref.toLowerCase().includes(written)))
    state.definedNames = state.definedNames.flatMap((n) => {
      const ref = retarget(n.ref);
      if (ref === n.ref) return [n];
      return to === null && ref.includes("#REF!") ? [] : [{ ...n, ref, from: n.from ?? n.ref }];
    });
  state.sheets.forEach((s0, idx) => {
    if (!s0.formulas.some((row) => row && Object.values(row).some((f) => f.toLowerCase().includes(written)))) return;
    const s = own(state, idx);
    for (let r = 0; r < s.formulas.length; r++) {
      const rec = s.formulas[r];
      if (!rec) continue;
      let w: Record<number, string> | undefined;
      for (const k of Object.keys(rec)) {
        const f = rec[Number(k)]!;
        const next = retarget(f);
        if (next !== f) (w ??= formulasW(s, r, false)!)[Number(k)] = next;
      }
    }
  });
}

function applySheetOp(state: DraftState, op: Extract<DraftOp, { kind: "addSheet" | "renameSheet" | "deleteSheet" | "duplicateSheet" | "moveSheet" }>): string {
  switch (op.kind) {
    case "addSheet": {
      const name = checkSheetName(state, op.sheet);
      const sheet: SheetState = {
        name,
        hidden: false,
        rows: [],
        rowCount: 0,
        colCount: 0,
        merges: [],
        formulaCount: 0,
        referencedSheets: [],
        formulas: [],
        styles: [],
        rowOrigin: [],
        colOrigin: [],
        sheetOrigin: null,
      };
      owned.set(sheet, new WeakSet());
      state.sheets.splice(Math.min(op.at ?? state.sheets.length, state.sheets.length), 0, sheet);
      return `新建工作表「${name}」`;
    }
    case "renameSheet": {
      const i = sheetIndex(state, op.sheet);
      const name = checkSheetName(state, op.name, op.sheet);
      if (name === op.sheet) return `工作表「${name}」名称未变`;
      own(state, i).name = name;
      retargetSheetRefs(state, op.sheet, name);
      return `工作表「${op.sheet}」重命名为「${name}」`;
    }
    case "deleteSheet": {
      const i = sheetIndex(state, op.sheet);
      if (state.sheets.length <= 1) throw new Error("工作簿至少要保留一个工作表");
      state.sheets.splice(i, 1);
      retargetSheetRefs(state, op.sheet, null);
      return `删除工作表「${op.sheet}」`;
    }
    case "duplicateSheet": {
      const i = sheetIndex(state, op.sheet);
      const name = checkSheetName(state, op.name);
      const src = state.sheets[i]!;
      // Shares rows with the source until either is written (both get copied on write).
      const copy: SheetState = {
        ...src,
        name,
        hidden: false,
        rows: [...src.rows],
        formulas: [...src.formulas],
        styles: [...src.styles],
        rowOrigin: [...src.rowOrigin],
        colOrigin: [...src.colOrigin],
        merges: [...src.merges],
        sheetOrigin: null,
        copiedFrom: src.copiedFrom ?? src.sheetOrigin,
      };
      owned.set(copy, new WeakSet());
      // The source's already-copied rows are now shared with the copy: forget them so the
      // source's next write copies again instead of mutating the duplicate too.
      if (owned.has(src)) owned.set(src, new WeakSet());
      state.sheets.splice(i + 1, 0, copy);
      return `复制工作表「${op.sheet}」为「${name}」`;
    }
    case "moveSheet": {
      const i = sheetIndex(state, op.sheet);
      const [s] = state.sheets.splice(i, 1);
      const to = Math.min(op.to, state.sheets.length);
      state.sheets.splice(to, 0, s!);
      return `移动工作表「${op.sheet}」到第 ${to + 1} 位`;
    }
  }
}

const isBlank = (v: Cell) => v === null || v === "";

/** Excel order: numbers < text < booleans; blanks always last (in both directions). */
function compareCells(a: Cell, b: Cell): number {
  const rank = (v: Cell) => (typeof v === "number" ? 0 : typeof v === "string" ? 1 : 2);
  const ra = rank(a);
  const rb = rank(b);
  if (ra !== rb) return ra - rb;
  if (typeof a === "number" && typeof b === "number") return a - b;
  if (typeof a === "string" && typeof b === "string") return compareTextNumeric(a, b);
  return Number(a) - Number(b);
}

function sortRowsOp(s: SheetState, col: number, desc: boolean): string {
  const h = detectHeaderRow(s);
  // Data block: from below the header to the last non-empty row (trailing blank rows stay put),
  // and above a 合计 / 备注 footer, which stays at the bottom.
  const { dataEnd, footer } = tableFooter(s, h, s.colCount);
  let end = regionEnd(s, h, footer.length ? dataEnd : s.rows.length);
  while (end > h + 1 && s.rows[end - 1]!.every(isBlank) && !s.formulas[end - 1]) end--;
  const idx = Array.from({ length: end - (h + 1) }, (_, i) => h + 1 + i);
  if (idx.length < 2) return "没有可排序的行";
  const sorted = [...idx].sort((a, b) => {
    const va = s.rows[a]![col] ?? null;
    const vb = s.rows[b]![col] ?? null;
    if (isBlank(va) || isBlank(vb)) return isBlank(va) === isBlank(vb) ? a - b : isBlank(va) ? 1 : -1;
    return (desc ? -compareCells(va, vb) : compareCells(va, vb)) || a - b;
  });
  const rows = sorted.map((r) => s.rows[r]!);
  const origins = sorted.map((r) => s.rowOrigin[r] ?? null);
  const formulas = sorted.map((src, i) => {
    const f = s.formulas[src];
    if (!f) return undefined;
    const dst = h + 1 + i;
    const out: Record<number, string> = {};
    for (const [k, text] of Object.entries(f)) out[Number(k)] = translateFormula(text, dst - src, 0);
    return out;
  });
  const styles = sorted.map((r) => s.styles[r]);
  if (s.rowHidden?.length) {
    const hidden = [...s.rowHidden];
    sorted.forEach((src, i) => {
      if (s.rowHidden![src]) hidden[h + 1 + i] = true;
      else delete hidden[h + 1 + i];
    });
    s.rowHidden = trimFlags(hidden);
  }
  while (s.formulas.length < end) s.formulas.push(undefined);
  while (s.styles.length < end) s.styles.push(undefined);
  spliceAll(s.styles, h + 1, idx.length, styles);
  spliceAll(s.rows, h + 1, idx.length, rows);
  spliceAll(s.rowOrigin, h + 1, idx.length, origins);
  spliceAll(s.formulas, h + 1, idx.length, formulas);
  adopt(s, formulas);
  recount(s);
  const name = s.rows[h]?.[col];
  return `按「${isBlank(name ?? null) ? colLetter(col) + " 列" : String(name)}」${desc ? "降序" : "升序"}排序 ${idx.length} 行`;
}

/**
 * Where the table under header row `h` ends (exclusive, at most `end`): at its first wholly blank row, as
 * Excel's current region does. A second block or a note below a blank row isn't part of it.
 */
function regionEnd(s: SheetState, h: number, end: number): number {
  for (let r = h + 1; r < end; r++) if (s.rows[r]!.every(isBlank) && !s.formulas[r]) return r;
  return end;
}

function remapKeys<T>(f: Record<number, T>, at: number, delta: number): Record<number, T> | undefined {
  const out: Record<number, T> = {};
  let any = false;
  for (const [k, v] of Object.entries(f)) {
    const c = Number(k);
    if (c < at) out[c] = v;
    else if (delta > 0) out[c + delta] = v;
    else if (c >= at - delta) out[c + delta] = v;
    else continue; // deleted
    any = true;
  }
  return any ? out : undefined;
}

/** Table-level transform (the existing excel_transform ops) applied to a sheet in place. */
function applyTransformOp(s: SheetState, h: number, ops: Parameters<typeof applyTransforms>[1]): string {
  const t0 = tableFromGrid(s, h);
  const width = t0.columns.length;
  // 合计 / 备注 rows under the table are not data: they stay below it (see footer handling below), as
  // does what follows a blank row (a second block, notes).
  const dataEnd = regionEnd(s, h, t0.summaryRows.length ? t0.dataEnd : s.rows.length);
  const tableRows: Cell[][] = [];
  for (let r = h + 1; r < dataEnd; r++) {
    const row = s.rows[r]!.slice(0, width);
    if (!row.some((v) => v !== null && v !== "")) continue;
    rowSource.set(row, r);
    tableRows.push(row);
  }
  const { table, log } = applyTransforms({ columns: t0.columns, rows: tableRows }, ops);
  const newWidth = table.columns.length;

  // Rows above the header (titles, notes) stay where they are.
  let topWidth = 0;
  for (let r = 0; r < h; r++) {
    const row = s.rows[r]!;
    for (let c = row.length - 1; c >= topWidth; c--) if (row[c] !== null && row[c] !== "") topWidth = c + 1;
  }
  const width2 = Math.max(newWidth, topWidth, 1);
  const pad = (row: Cell[]) => {
    const out = row.slice(0, width2);
    while (out.length < width2) out.push(null);
    return out;
  };

  const origins = table.colOrigins ?? [];
  const oldHeader = s.rows[h] ?? [];
  const header = table.columns.map((name, c) => {
    const oc = origins[c];
    // Keep the original header cell (even an empty one) unless the column was renamed or added.
    return oc !== undefined && t0.columns[oc] === name ? (oldHeader[oc] ?? null) : name;
  });

  // Footer (合计 / 备注 and the blank rows around them): moved to just below the new data block.
  // Its cells follow their columns; a SUM over the whole data block grows or shrinks with it.
  const newEnd = h + 1 + table.rows.length;
  const footerSrc: number[] = [];
  for (let r = dataEnd; r < s.rows.length; r++) footerSrc.push(r);
  while (footerSrc.length && s.rows[footerSrc.at(-1)!]!.every(isBlank) && !s.formulas[footerSrc.at(-1)!]) footerSrc.pop();
  const sheetLower = s.name.toLowerCase();
  // Where each column of the table went (first copy), to follow references to it.
  const colTo = new Map<number, number>();
  origins.forEach((oc, c) => {
    if (oc !== undefined && !colTo.has(oc)) colTo.set(oc, c);
  });
  /** New index of old column `c` (undefined: dropped); columns right of the table stay. */
  const mapCol = (c: number) => (c >= width ? c : colTo.get(c));
  /**
   * A formula of this sheet carried from row `srcR` to row `newR`. References to this sheet follow
   * what they point at: columns go where the transform put them (#REF! when dropped); rows at or above
   * the header stay, rows under the data move with the footer, and a range down to the last data row
   * ends at the new last one. From a data row, relative references to data rows keep their distance
   * (the same row, the row above), as when Excel sorts rows.
   */
  const moveFormula = (f: string, srcR: number, newR: number) => {
    const inData = srcR > h && srcR < dataEnd;
    const own = (sheet: string | undefined) => sheet === undefined || sheet.toLowerCase() === sheetLower;
    const refError = (text: string) => `${prefixOf(text) ? `${prefixOf(text)}!` : ""}#REF!`;
    const wholes = rewriteWholeRefs(f, (w, text) => {
      if (!own(w.sheet) || w.axis !== "col") return text;
      const a = mapCol(w.a);
      const b = mapCol(w.b);
      if (a === undefined || b === undefined) return refError(text);
      const [lo, hi] = a <= b ? [{ c: a, abs: w.abs[0] }, { c: b, abs: w.abs[1] }] : [{ c: b, abs: w.abs[1] }, { c: a, abs: w.abs[0] }];
      const prefix = prefixOf(text);
      return `${prefix ? `${prefix}!` : ""}${lo.abs ? "$" : ""}${colLetter(lo.c)}:${hi.abs ? "$" : ""}${colLetter(hi.c)}`;
    });
    return rewriteRefs(wholes, (ref, text) => {
      if (!own(ref.sheet)) return text;
      const ac = mapCol(ref.a.c);
      const bc = ref.b ? mapCol(ref.b.c) : undefined;
      if (ac === undefined || (ref.b && bc === undefined)) return refError(text);
      // The whole data block (SUM(B2:B9) written in a data row) is a place, not a distance.
      const block = !!ref.b && ref.a.r === h + 1 && ref.b.r === dataEnd - 1;
      const row = (r: number, abs: boolean, isEnd: boolean) => {
        if (r <= h) return r;
        if (r >= dataEnd) return r + newEnd - dataEnd;
        if (inData && !abs && !block) return r + newR - srcR;
        return isEnd && r === dataEnd - 1 ? newEnd - 1 : r;
      };
      const a = { c: ac, r: row(ref.a.r, ref.abs[1], false) };
      const b = ref.b ? { c: bc!, r: row(ref.b.r, ref.abs[3], true) } : null;
      if (a.r < 0 || (b && b.r < a.r)) return refError(text);
      const abs: Ref["abs"] = [...ref.abs];
      if (b && b.c < a.c) {
        [a.c, b.c] = [b.c, a.c];
        [abs[0], abs[2]] = [abs[2], abs[0]];
      }
      return formatRef(prefixOf(text), { ...ref, a, b, abs });
    });
  };
  const footerRows = footerSrc.map((r) => {
    const src = s.rows[r]!;
    const row: Cell[] = table.columns.map((_, c) => (origins[c] === undefined ? null : (src[origins[c]!] ?? null)));
    // A note (one text cell) or a 合计 label whose column was dropped stays in the first column.
    const label = src.find((v) => typeof v === "string" && v.trim() !== "");
    if (label !== undefined && !row.includes(label) && isBlank(row[0] ?? null)) row[0] = label;
    return row;
  });
  const footerFormulas = footerSrc.map((r) => {
    const f = s.formulas[r];
    let out: Record<number, string> | undefined;
    if (f)
      origins.forEach((oc, c) => {
        if (oc !== undefined && f[oc]) (out ??= {})[c] = moveFormula(f[oc]!, r, newEnd + (r - dataEnd));
      });
    return out;
  });

  const rows: Cell[][] = [...s.rows.slice(0, h).map(pad), pad(header), ...table.rows.map(pad), ...footerRows.map(pad)];
  const rowOrigin = [
    ...s.rowOrigin.slice(0, h),
    s.rowOrigin[h] ?? null,
    ...table.rows.map((r) => s.rowOrigin[rowSource.get(r)!] ?? null),
    ...footerSrc.map((r) => s.rowOrigin[r] ?? null),
  ];
  const colOrigin = Array.from({ length: width2 }, (_, c) => {
    if (c < newWidth) {
      const oc = origins[c];
      return oc === undefined ? null : (s.colOrigin[oc] ?? null);
    }
    return s.colOrigin[c] ?? null;
  });

  // Formulas: carry unchanged formula cells along; add computed-column formulas.
  const formulas: (Record<number, string> | undefined)[] = s.formulas.slice(0, h);
  // A formula cell whose value the transform didn't touch moves with its row/column, and its
  // references follow what they pointed at (see moveFormula).
  const keepIfStill = (newR: number, srcR: number, row: Cell[]) => {
    const src = s.formulas[srcR];
    let out: Record<number, string> | undefined;
    if (src)
      for (let c = 0; c < newWidth; c++) {
        const oc = origins[c];
        if (oc === undefined || !src[oc] || row[c] !== s.rows[srcR]![oc]) continue;
        (out ??= {})[c] = moveFormula(src[oc]!, srcR, newR);
      }
    return out;
  };
  formulas[h] = keepIfStill(h, h, header);
  const templates = table.columns.map((_, c) => {
    const tpl = table.formulas?.[c];
    if (!tpl) return undefined;
    try {
      return resolveFormula(tpl, table.columns);
    } catch {
      return undefined; // referenced column dropped later -> values only
    }
  });
  table.rows.forEach((row, i) => {
    const newR = h + 1 + i;
    let f = keepIfStill(newR, rowSource.get(row)!, row);
    templates.forEach((tpl, c) => {
      if (tpl) (f ??= {})[c] = tpl.replaceAll("{row}", String(newR + 1));
    });
    formulas[newR] = f;
  });
  footerFormulas.forEach((f, i) => (formulas[newEnd + i] = f));

  // Formatting follows its row and column (dropped columns lose theirs, new ones have none).
  const colMap = Array.from({ length: newWidth }, (_, c) => origins[c]);
  const styles: (Record<number, CellStyle> | undefined)[] = [
    ...s.styles.slice(0, h),
    remapRecord(s.styles[h], colMap),
    ...table.rows.map((row) => remapRecord(s.styles[rowSource.get(row)!], colMap)),
    ...footerSrc.map((r) => remapRecord(s.styles[r], colMap)),
  ];
  // The table was rebuilt: a filter on it is turned off (the rows it hid are shown again below).
  if (s.filter) {
    const f = s.filter;
    s.rowHidden = s.rowHidden && trimFlags(s.rowHidden.map((x, r) => (r > f.r0 && r <= f.r1 ? undefined : x)) as boolean[]);
    s.filter = undefined;
    s.filterEdited = true;
  }
  // Hidden rows and columns follow theirs too.
  if (s.rowHidden?.length) {
    const old = s.rowHidden;
    const src = [...Array.from({ length: h }, (_, i) => i), h, ...table.rows.map((r) => rowSource.get(r)!), ...footerSrc];
    const hidden: boolean[] = [];
    src.forEach((o, r) => o !== undefined && old[o] && (hidden[r] = true));
    s.rowHidden = trimFlags(hidden);
  }
  if (s.colHidden?.length) {
    const old = s.colHidden;
    const hidden: boolean[] = [];
    for (let c = 0; c < width2; c++) {
      const oc = c < newWidth ? origins[c] : c;
      if (oc !== undefined && old[oc]) hidden[c] = true;
    }
    s.colHidden = trimFlags(hidden);
  }
  // Column widths follow their columns too (new ones have the default).
  if (s.colWidths?.length) {
    const old = s.colWidths;
    const widths = Array.from({ length: width2 }, (_, c) => {
      const oc = c < newWidth ? origins[c] : c;
      return oc === undefined ? null : (old[oc] ?? null);
    });
    while (widths.length && widths.at(-1) === null) widths.pop();
    s.colWidths = widths;
  }
  s.rows = rows;
  s.rowOrigin = rowOrigin;
  s.colOrigin = colOrigin;
  s.formulas = formulas;
  s.styles = styles;
  adopt(s, styles.slice(h));
  s.colCount = width2;
  // Rows/records above the header are shared with the previous state; everything else is new.
  adopt(s, rows.slice(h));
  adopt(s, formulas.slice(h));
  recount(s);
  return log.join("；");
}

// ---------------------------------------------------------------- formula reference shifting

// Case-insensitive: a formula typed as =sum(a1:a3) refers to A1:A3 too.
const REF_RE =
  /(?:('(?:[^']|'')+'|[A-Za-z_À-￿][\w.À-￿]*)!)?(\$?)([A-Z]{1,3})(\$?)(\d+)(?::(\$?)([A-Z]{1,3})(\$?)(\d+))?/iy;

/**
 * Hide the rows of the filter's range that fail a criterion, show the others; the number hidden.
 * With criteria kept from the file (which aren't evaluated here), a row passing ours keeps its state:
 * it may be hidden by one of those.
 */
function applyFilter(s: SheetState, f: SheetFilter): number {
  const hidden = [...(s.rowHidden ?? [])];
  const cols = Object.entries(f.criteria).map(([c, vs]) => [Number(c), new Set(vs)] as const);
  const unknown = f.kept !== undefined && Object.keys(f.kept).length > 0;
  let n = 0;
  for (let r = f.r0 + 1; r <= f.r1 && r < s.rows.length; r++) {
    const row = s.rows[r]!;
    const show = cols.every(([c, ok]) => ok.has(cellText(row[c] ?? null)));
    if (show) {
      if (!unknown) delete hidden[r];
      else if (hidden[r]) n++;
    } else {
      hidden[r] = true;
      n++;
    }
  }
  s.rowHidden = trimFlags(hidden);
  return n;
}

/** The filter after inserting (delta > 0) or deleting rows / columns at `at`; undefined when its header is deleted. */
function shiftFilter(f: SheetFilter | undefined, axis: "row" | "col", at: number, delta: number): SheetFilter | undefined {
  if (!f) return f;
  const span = axis === "row" ? shiftSpan(f.r0, f.r1, at, delta) : shiftSpan(f.c0, f.c1, at, delta);
  if (!span) return undefined;
  if (axis === "row") {
    if (delta < 0 && at <= f.r0 && f.r0 < at - delta) return undefined; // the header row is gone
    return { ...f, r0: span[0], r1: span[1] };
  }
  const shift = <T>(by: Record<number, T>): Record<number, T> => {
    const out: Record<number, T> = {};
    for (const [k, v] of Object.entries(by)) {
      const c = Number(k);
      if (c < at) out[c] = v;
      else if (delta > 0) out[c + delta] = v;
      else if (c >= at - delta) out[c + delta] = v;
    }
    return out;
  };
  const kept = f.kept && shift(f.kept);
  return { ...f, c0: span[0], c1: span[1], criteria: shift(f.criteria), kept: kept && Object.keys(kept).length ? kept : undefined };
}

/** Sparse true-flags without trailing holes; undefined when none is set. */
function trimFlags(flags: boolean[]): boolean[] | undefined {
  let n = flags.length;
  while (n > 0 && !flags[n - 1]) n--;
  flags.length = n;
  return n ? flags : undefined;
}

/** Flags after inserting (delta > 0) or deleting (delta < 0) entries at `at`; inserted ones are unset. */
function spliceFlags(flags: boolean[] | undefined, at: number, delta: number): boolean[] | undefined {
  if (!flags?.length || at >= flags.length) return flags;
  const out = [...flags];
  if (delta > 0) out.splice(at, 0, ...new Array<boolean>(delta));
  else out.splice(at, -delta);
  return trimFlags(out.map((x) => x || undefined) as boolean[]);
}

/** "B2:D3" -> 0-based inclusive rectangle. */
export function mergeRect(m: string): { r0: number; r1: number; c0: number; c1: number } | undefined {
  const p = /^([A-Z]+)(\d+):([A-Z]+)(\d+)$/.exec(m.toUpperCase());
  if (!p) return undefined;
  const [a, b] = [colIndex(p[1]!), colIndex(p[3]!)];
  const [x, y] = [Number(p[2]) - 1, Number(p[4]) - 1];
  return { r0: Math.min(x, y), r1: Math.max(x, y), c0: Math.min(a, b), c1: Math.max(a, b) };
}

function colIndex(letters: string): number {
  let n = 0;
  for (const ch of letters.toUpperCase()) n = n * 26 + (ch.charCodeAt(0) - 64);
  return n - 1;
}

function sheetOf(prefix: string | undefined): string | undefined {
  if (!prefix) return undefined;
  return prefix.startsWith("'") ? prefix.slice(1, -1).replace(/''/g, "'") : prefix;
}

/**
 * Merged ranges follow inserted and deleted rows / columns (one left with a single cell is no merge):
 * header detection and the filled-down values of vertical merges read them from the draft.
 */
function shiftMerges(s: SheetState, axis: "row" | "col", at: number, delta: number) {
  if (!s.merges.length) return;
  // Replaced, not mutated: the array is shared with the states this one was copied from.
  s.merges = s.merges.flatMap((m) => {
    const p = /^([A-Z]+)(\d+):([A-Z]+)(\d+)$/.exec(m.toUpperCase());
    if (!p) return [m];
    let [c0, r0, c1, r1] = [colIndex(p[1]!), Number(p[2]) - 1, colIndex(p[3]!), Number(p[4]) - 1];
    const span = axis === "row" ? shiftSpan(r0, r1, at, delta) : shiftSpan(c0, c1, at, delta);
    if (!span) return [];
    if (axis === "row") [r0, r1] = span;
    else [c0, c1] = span;
    return r0 === r1 && c0 === c1 ? [] : [`${colLetter(c0)}${r0 + 1}:${colLetter(c1)}${r1 + 1}`];
  });
}

/** Shift a 0-based index range [a, b] for an insert (delta > 0) or delete (delta < 0) at `at`. */
function shiftSpan(a: number, b: number, at: number, delta: number): [number, number] | null {
  if (delta > 0) return [a >= at ? a + delta : a, b >= at ? b + delta : b];
  const n = -delta;
  const na = a < at ? a : a < at + n ? at : a - n;
  const nb = b < at ? b : b < at + n ? at - 1 : b - n;
  return nb < na ? null : [na, nb];
}

type Ref = { sheet: string | undefined; a: { c: number; r: number }; b: { c: number; r: number } | null; abs: [boolean, boolean, boolean, boolean] };

/**
 * Where the quoted sheet name starting at `i` ends (`''` is a quote inside it): a name like 'Q1' or
 * 'FY24 Q1' in front of a reference of another kind (`'Q1'!A:A`) must not be read as cell Q1.
 */
function quotedEnd(f: string, i: number): number {
  for (let j = i + 1; j < f.length; j++) {
    if (f[j] !== "'") continue;
    if (f[j + 1] === "'") j++;
    else return j + 1;
  }
  return i + 1;
}

/** Rewrite every A1 reference in a formula (string literals and function names are left alone). */
function rewriteRefs(f: string, fn: (ref: Ref, text: string) => string): string {
  let out = "";
  let i = 0;
  while (i < f.length) {
    const ch = f[i]!;
    if (ch === '"') {
      const end = f.indexOf('"', i + 1);
      const stop = end < 0 ? f.length : end + 1;
      out += f.slice(i, stop);
      i = stop;
      continue;
    }
    const prev = i > 0 ? f[i - 1]! : "";
    REF_RE.lastIndex = i;
    const m = /[\w.$!]/.test(prev) ? null : REF_RE.exec(f);
    // Skip function names like LOG10(, sheet names like Q1!A:A and things glued to letters/digits.
    if (!m || /[\w(!]/.test(f[REF_RE.lastIndex] ?? "")) {
      const stop = ch === "'" ? quotedEnd(f, i) : i + 1;
      out += f.slice(i, stop);
      i = stop;
      continue;
    }
    const [text, prefix, d1, c1, d2, r1, d3, c2, d4, r2] = m;
    const ref: Ref = {
      sheet: sheetOf(prefix),
      a: { c: colIndex(c1!), r: Number(r1) - 1 },
      b: c2 ? { c: colIndex(c2), r: Number(r2) - 1 } : null,
      abs: [d1 === "$", d2 === "$", d3 === "$", d4 === "$"],
    };
    out += fn(ref, text);
    i += text.length;
  }
  return out;
}

const WHOLE_RE =
  /(?:('(?:[^']|'')+'|[A-Za-z_À-￿][\w.À-￿]*)!)?(?:(\$?)([A-Z]{1,3}):(\$?)([A-Z]{1,3})|(\$?)(\d+):(\$?)(\d+))/iy;

type WholeRef = { sheet: string | undefined; axis: "row" | "col"; a: number; b: number; abs: [boolean, boolean] };

/** Rewrite whole-column (A:C) and whole-row (2:5) references; string literals are left alone. */
function rewriteWholeRefs(f: string, fn: (ref: WholeRef, text: string) => string): string {
  let out = "";
  let i = 0;
  while (i < f.length) {
    const ch = f[i]!;
    if (ch === '"') {
      const end = f.indexOf('"', i + 1);
      const stop = end < 0 ? f.length : end + 1;
      out += f.slice(i, stop);
      i = stop;
      continue;
    }
    const prev = i > 0 ? f[i - 1]! : "";
    WHOLE_RE.lastIndex = i;
    const m = /[\w.$:!]/.test(prev) ? null : WHOLE_RE.exec(f);
    if (!m || /[\w(:!]/.test(f[WHOLE_RE.lastIndex] ?? "")) {
      const stop = ch === "'" ? quotedEnd(f, i) : i + 1;
      out += f.slice(i, stop);
      i = stop;
      continue;
    }
    const [text, prefix, d1, c1, d2, c2, d3, r1, d4, r2] = m;
    const ref: WholeRef = c1
      ? { sheet: sheetOf(prefix), axis: "col", a: colIndex(c1), b: colIndex(c2!), abs: [d1 === "$", d2 === "$"] }
      : { sheet: sheetOf(prefix), axis: "row", a: Number(r1) - 1, b: Number(r2) - 1, abs: [d3 === "$", d4 === "$"] };
    out += fn(ref, text);
    i += text.length;
  }
  return out;
}

function formatRef(prefix: string | undefined, ref: Ref): string {
  const pre = prefix ? `${prefix}!` : "";
  const cell = (p: { c: number; r: number }, cd: boolean, rd: boolean) => `${cd ? "$" : ""}${colLetter(p.c)}${rd ? "$" : ""}${p.r + 1}`;
  return pre + cell(ref.a, ref.abs[0], ref.abs[1]) + (ref.b ? `:${cell(ref.b, ref.abs[2], ref.abs[3])}` : "");
}

function prefixOf(text: string): string | undefined {
  const bang = text.lastIndexOf("!");
  return bang < 0 ? undefined : text.slice(0, bang);
}

/**
 * Adjust A1 references in a formula after rows/columns were inserted or deleted in `target`,
 * the way Excel does (ranges grow/shrink, references into deleted cells become #REF!).
 * `inTarget` = the formula lives on the target sheet (so unqualified refs point at it).
 */
export function shiftFormula(f: string, target: string, inTarget: boolean, axis: "row" | "col", at: number, delta: number): string {
  const lower = target.toLowerCase();
  // Whole columns (C:C) and whole rows (2:5) follow column / row inserts and deletes too.
  f = rewriteWholeRefs(f, (w, text) => {
    const applies = w.sheet === undefined ? inTarget : w.sheet.toLowerCase() === lower;
    if (!applies || w.axis !== axis) return text;
    const prefix = prefixOf(text);
    const span = shiftSpan(w.a, w.b, at, delta);
    if (!span) return `${prefix ? `${prefix}!` : ""}#REF!`;
    const part = (n: number, abs: boolean) => `${abs ? "$" : ""}${axis === "col" ? colLetter(n) : n + 1}`;
    return `${prefix ? `${prefix}!` : ""}${part(span[0], w.abs[0])}:${part(span[1], w.abs[1])}`;
  });
  return rewriteRefs(f, (ref, text) => {
    const applies = ref.sheet === undefined ? inTarget : ref.sheet.toLowerCase() === lower;
    if (!applies) return text;
    const b = ref.b ?? ref.a;
    const span = axis === "row" ? shiftSpan(ref.a.r, b.r, at, delta) : shiftSpan(ref.a.c, b.c, at, delta);
    const prefix = prefixOf(text);
    if (!span) return `${prefix ? `${prefix}!` : ""}#REF!`;
    const [na, nb] = span;
    const a2 = axis === "row" ? { c: ref.a.c, r: na } : { c: na, r: ref.a.r };
    const b2 = axis === "row" ? { c: b.c, r: nb } : { c: nb, r: b.r };
    return formatRef(prefix, { ...ref, a: a2, b: ref.b ? b2 : null });
  });
}

/** Where a sheet's rows or columns went: new index of old index `i`, undefined when it was deleted. */
export type AxisMove = (i: number) => number | undefined;

/**
 * References of a formula kept in the file as it is (a data validation's or conditional format's)
 * after the save: into sheets whose rows / columns were inserted or deleted (`moves`, by lower-case
 * name as in the file), sheets renamed (to the new name) or deleted (#REF!). `home`: the sheet the
 * formula belongs to, which its unqualified references point at.
 */
export function remapFormula(
  f: string,
  home: string,
  moves: ReadonlyMap<string, { rows?: AxisMove; cols?: AxisMove }>,
  renamed: ReadonlyMap<string, string>,
  deleted: ReadonlySet<string>,
): string {
  const span = (a: number, b: number, to: AxisMove | undefined): [number, number] | null => {
    if (!to) return [a, b];
    // First and last surviving rows of the block (moves keep the order: rows inserted inside are in).
    let lo = a;
    while (lo <= b && to(lo) === undefined) lo++;
    let hi = b;
    while (hi >= lo && to(hi) === undefined) hi--;
    return lo > hi ? null : [to(lo)!, to(hi)!];
  };
  const target = (sheet: string | undefined) => {
    const lower = (sheet ?? home).toLowerCase();
    const to = renamed.get(lower);
    return { lower, gone: deleted.has(lower), prefix: sheet === undefined ? undefined : to !== undefined ? quoteSheet(to) : undefined };
  };
  f = rewriteWholeRefs(f, (w, text) => {
    const t = target(w.sheet);
    const prefix = t.prefix ?? prefixOf(text);
    const pre = prefix ? `${prefix}!` : "";
    if (t.gone) return `${pre}#REF!`;
    const mv = moves.get(t.lower);
    const sp = span(w.a, w.b, w.axis === "row" ? mv?.rows : mv?.cols);
    if (!sp) return `${pre}#REF!`;
    const part = (n: number, abs: boolean) => `${abs ? "$" : ""}${w.axis === "col" ? colLetter(n) : n + 1}`;
    return `${pre}${part(sp[0], w.abs[0])}:${part(sp[1], w.abs[1])}`;
  });
  return rewriteRefs(f, (ref, text) => {
    const t = target(ref.sheet);
    const prefix = t.prefix ?? prefixOf(text);
    if (t.gone) return `${prefix ? `${prefix}!` : ""}#REF!`;
    const mv = moves.get(t.lower);
    const b = ref.b ?? ref.a;
    const rs = span(ref.a.r, b.r, mv?.rows);
    const cs = span(ref.a.c, b.c, mv?.cols);
    if (!rs || !cs) return `${prefix ? `${prefix}!` : ""}#REF!`;
    return formatRef(prefix, { ...ref, a: { c: cs[0], r: rs[0] }, b: ref.b ? { c: cs[1], r: rs[1] } : null });
  });
}

/**
 * A typed formula as Excel stores it: cell references and function names upper-cased
 * (=sum(a1:b2) -> SUM(A1:B2)); text in quotes and sheet names are left as typed.
 */
export function normalizeFormula(f: string): string {
  const wholes = rewriteWholeRefs(f, (w, text) => {
    const prefix = prefixOf(text);
    const part = (n: number, abs: boolean) => `${abs ? "$" : ""}${w.axis === "col" ? colLetter(n) : n + 1}`;
    return `${prefix ? `${prefix}!` : ""}${part(w.a, w.abs[0])}:${part(w.b, w.abs[1])}`;
  });
  const refs = rewriteRefs(wholes, (ref, text) => formatRef(prefixOf(text), ref));
  // Function names: a name followed by "(" outside quotes.
  return refs.replace(/("(?:[^"]|"")*")|('(?:[^']|'')+'!)|(?<![\w.$])([A-Za-z_][\w.]*)(?=\()/g, (m, str, sheet, fn) =>
    str || sheet ? m : (fn as string).toUpperCase().replace(/^_XL(FN|WS|UDF)\./, (p) => p.toLowerCase()),
  );
}

/** Excel copy/move semantics: relative parts of every reference move by (dRow, dCol). */
export function translateFormula(f: string, dRow: number, dCol: number): string {
  if (!dRow && !dCol) return f;
  return rewriteRefs(f, (ref, text) => {
    const move = (p: { c: number; r: number }, cAbs: boolean, rAbs: boolean) => ({ c: cAbs ? p.c : p.c + dCol, r: rAbs ? p.r : p.r + dRow });
    const a = move(ref.a, ref.abs[0], ref.abs[1]);
    const b = ref.b ? move(ref.b, ref.abs[2], ref.abs[3]) : null;
    const prefix = prefixOf(text);
    if (a.r < 0 || a.c < 0 || (b && (b.r < 0 || b.c < 0))) return `${prefix ? `${prefix}!` : ""}#REF!`;
    return formatRef(prefix, { ...ref, a, b });
  });
}

type Rect = { r0: number; r1: number; c0: number; c1: number };

/** Ranged rules minus the rectangle `cut`: overlapped rules are split into the parts outside it. */
export function subtractRect<T extends Rect>(list: T[], cut: Rect): T[] {
  return list.flatMap((f) => {
    if (f.r1 < cut.r0 || f.r0 > cut.r1 || f.c1 < cut.c0 || f.c0 > cut.c1) return [f];
    const parts: T[] = [];
    if (f.r0 < cut.r0) parts.push({ ...f, r1: cut.r0 - 1 }); // above
    if (f.r1 > cut.r1) parts.push({ ...f, r0: cut.r1 + 1 }); // below
    const r0 = Math.max(f.r0, cut.r0);
    const r1 = Math.min(f.r1, cut.r1);
    if (f.c0 < cut.c0) parts.push({ ...f, r0, r1, c1: cut.c0 - 1 }); // left
    if (f.c1 > cut.c1) parts.push({ ...f, r0, r1, c0: cut.c1 + 1 }); // right
    return parts;
  });
}

function shiftConditional(s: SheetState, axis: "row" | "col", at: number, delta: number) {
  const shift = <T extends { r0: number; r1: number; c0: number; c1: number }>(list: T[] | undefined): T[] | undefined =>
    list?.flatMap((f) => {
      const span = axis === "row" ? shiftSpan(f.r0, f.r1, at, delta) : shiftSpan(f.c0, f.c1, at, delta);
      if (!span) return []; // its whole range was deleted
      return [axis === "row" ? { ...f, r0: span[0], r1: span[1] } : { ...f, c0: span[0], c1: span[1] }];
    });
  if (s.conditional?.length) s.conditional = shift(s.conditional);
  if (s.validations?.length) s.validations = shift(s.validations);
}

function shiftAllFormulas(state: DraftState, target: string, axis: "row" | "col", at: number, delta: number) {
  // As written in a formula: a quote in the name is doubled ('Bob''s'!A1).
  const needle = target.toLowerCase().replace(/'/g, "''");
  // Defined names on the target sheet follow too (a name whose whole range was deleted goes away).
  const namesTouch = (f: string) => f.toLowerCase().includes(`${needle}!`) || f.toLowerCase().includes(`${needle}'!`);
  if (state.definedNames.some((n) => namesTouch(n.ref)))
    state.definedNames = state.definedNames.flatMap((n) => {
      if (!namesTouch(n.ref)) return [n];
      const ref = shiftFormula(n.ref, target, false, axis, at, delta);
      if (ref === n.ref) return [n];
      return ref.includes("#REF!") && !n.ref.includes("#REF!") ? [] : [{ ...n, ref, from: n.from ?? n.ref }];
    });
  state.sheets.forEach((s0, idx) => {
    const inTarget = s0.name === target;
    const touches = (f: string) => inTarget || f.toLowerCase().includes(`${needle}!`) || f.toLowerCase().includes(`${needle}'!`);
    if (!s0.formulas.some((row) => row && Object.values(row).some(touches))) return;
    const s = inTarget ? s0 : own(state, idx);
    for (let r = 0; r < s.formulas.length; r++) {
      const rec = s.formulas[r];
      if (!rec) continue;
      let w: Record<number, string> | undefined;
      for (const k of Object.keys(rec)) {
        const f = rec[Number(k)]!;
        if (!touches(f)) continue;
        const shifted = shiftFormula(f, target, inTarget, axis, at, delta);
        if (shifted !== f) (w ??= formulasW(s, r, false)!)[Number(k)] = shifted;
      }
    }
  });
}

// ---------------------------------------------------------------- diff

export type SheetDiff = {
  /** [row, col, previous value] in `after` coordinates (capped). */
  changed: [number, number, Cell][];
  changedCount: number;
  addedRows: number[];
  addedCols: number[];
  /** Rows of `before` (not blank) that are gone. */
  removedRowCount: number;
  removedColCount: number;
};

/** Compare `after` with `before`; `after`'s origins must index into `before`. */
export function diffSheet(
  before: SheetState | undefined,
  after: SheetState,
  caps = { changed: 50_000 },
  /** Only compare these rows: valid when the change kept every row and column in place. */
  onlyRows?: Iterable<number>,
): SheetDiff {
  const diff: SheetDiff = {
    changed: [],
    changedCount: 0,
    addedRows: [],
    addedCols: [],
    removedRowCount: 0,
    removedColCount: 0,
  };
  if (!before) {
    diff.addedRows = after.rows.map((_, i) => i);
    return diff;
  }
  if (onlyRows) {
    const seen = new Set<number>();
    for (const r of onlyRows) {
      if (seen.has(r) || r >= after.rows.length) continue;
      seen.add(r);
      const row = after.rows[r]!;
      const prev = before.rows[r] ?? [];
      const af = after.formulas[r];
      const bf = before.formulas[r];
      for (let c = 0; c < row.length; c++) {
        const old = prev[c] ?? null;
        if (old !== (row[c] ?? null) || Boolean(af?.[c]) !== Boolean(bf?.[c])) {
          if (diff.changed.length < caps.changed) diff.changed.push([r, c, old]);
          diff.changedCount++;
        }
      }
    }
    diff.changed.sort((a, b) => a[0] - b[0] || a[1] - b[1]);
    return diff;
  }
  after.colOrigin.forEach((o, c) => o === null && diff.addedCols.push(c));
  const usedRows = new Uint8Array(before.rows.length);
  const usedCols = new Uint8Array(before.colCount);
  for (const o of after.colOrigin) if (o !== null && o < usedCols.length) usedCols[o] = 1;
  diff.removedColCount = usedCols.reduce((n, u) => n + (u ? 0 : 1), 0);

  after.rows.forEach((row, r) => {
    const ro = after.rowOrigin[r];
    if (ro === null || ro === undefined || ro >= before.rows.length) {
      diff.addedRows.push(r);
      return;
    }
    usedRows[ro] = 1;
    const prev = before.rows[ro]!;
    const af = after.formulas[r];
    const bf = before.formulas[ro];
    for (let c = 0; c < row.length; c++) {
      const co = after.colOrigin[c];
      if (co === null || co === undefined) continue;
      const old = prev[co] ?? null;
      const now = row[c] ?? null;
      // A formula whose text shifted but whose value is the same is not a change.
      const formulaChanged = Boolean(af?.[c]) !== Boolean(bf?.[co]);
      if (old !== now || formulaChanged) {
        if (diff.changed.length < caps.changed) diff.changed.push([r, c, old]);
        diff.changedCount++;
      }
    }
  });

  for (let k = 0; k < before.rows.length; k++) {
    // Deleted blank rows aren't worth counting.
    if (!usedRows[k] && before.rows[k]!.some((v) => v !== null && v !== "")) diff.removedRowCount++;
  }
  return diff;
}

export function cloneState(state: DraftState): DraftState {
  // Fresh (un-owned) sheet objects: the next op on a sheet copies it instead of mutating `state`.
  return { definedNames: state.definedNames, sheets: state.sheets.map((s) => ({ ...s })) };
}

export function applyOps(state: DraftState, ops: DraftOp[]): string[] {
  const logs = ops.map((op) => applyOp(state, op));
  if (state.sheets.some((s) => s.formulaCount > 0)) recalc(state, changedAreas(ops));
  return logs;
}

/** A block of cells an edit changed; `sheet` is lower-cased. */
type Area = { sheet: string; r0: number; r1: number; c0: number; c1: number };
const LAST_ROW = 1_048_575;
const LAST_COL = 16_383;
const wholeSheet = (sheet: string): Area => ({ sheet: sheet.toLowerCase(), r0: 0, r1: LAST_ROW, c0: 0, c1: LAST_COL });

/** The cell blocks `ops` changed. */
function changedAreas(ops: DraftOp[]): Area[] {
  const out: Area[] = [];
  for (const op of ops) {
    switch (op.kind) {
      case "setCells":
        for (const c of op.cells) out.push({ sheet: op.sheet.toLowerCase(), r0: c.r, r1: c.r, c0: c.c, c1: c.c });
        break;
      case "replace":
        if (op.cells) for (const c of op.cells) out.push({ sheet: op.sheet.toLowerCase(), r0: c.r, r1: c.r, c0: c.c, c1: c.c });
        else out.push(wholeSheet(op.sheet));
        break;
      case "clearRange":
        out.push({ sheet: op.sheet.toLowerCase(), r0: op.r0, r1: op.r1, c0: op.c0, c1: op.c1 });
        break;
      case "format":
      case "addConditional":
      case "clearConditional":
      case "addValidation":
      case "clearValidation":
      case "freeze":
      case "colWidth":
      case "hideRows":
      case "hideCols":
      case "filter":
      case "clearFilter":
      case "unmerge":
      case "moveSheet":
        break; // display only
      case "merge":
        out.push({ sheet: op.sheet.toLowerCase(), r0: op.r0, r1: op.r1, c0: op.c0, c1: op.c1 });
        break;
      case "renameSheet":
        out.push(wholeSheet(op.sheet), wholeSheet(op.name));
        break;
      case "duplicateSheet":
        out.push(wholeSheet(op.name));
        break;
      case "addSheet":
      case "deleteSheet":
        // A formula pointing at a deleted sheet now reads #REF! (found by affectedBy).
        out.push(wholeSheet(op.sheet));
        break;
      default:
        // Rows or columns moved (insert / delete / sort / transform): anything on the sheet may have changed.
        out.push(wholeSheet(op.sheet));
    }
  }
  return out;
}

/** Work units (cells scanned) one recalculation may spend; past it, remaining formulas keep their values. */
const RECALC_BUDGET = 3_000_000;
const UNSUPPORTED = Symbol("unsupported");
/** A reference wider than this many columns is indexed per sheet rather than per column. */
const WIDE = 64;

type Dependent = { key: string; i: number; r: number; c: number; r0: number; r1: number; c0: number; c1: number };

/**
 * Formula cells whose value an edit to `changed` may alter, directly or through other formulas.
 * Formulas that can't be parsed are left out (they are never recalculated).
 */
function affectedBy(state: DraftState, changed: Area[]): Set<string> {
  // Who reads what: sheet → column → formulas reading it (wide references in `wide`).
  const index = new Map<string, { byCol: Map<number, Dependent[]>; wide: Dependent[] }>();
  const seeds: Dependent[] = [];
  state.sheets.forEach((s, i) => {
    if (!s.formulaCount) return;
    for (let r = 0; r < s.formulas.length; r++) {
      const rec = s.formulas[r];
      if (!rec) continue;
      for (const k of Object.keys(rec)) {
        const c = Number(k);
        // References broken by a deleted sheet / row / column: the value is now #REF!.
        if (rec[c]!.includes("#REF!")) seeds.push({ key: `${i}:${r}:${c}`, i, r, c, r0: 0, r1: 0, c0: 0, c1: 0 });
        for (const ref of formulaRefs(rec[c]!) ?? []) {
          const sheet = (ref.sheet ?? s.name).toLowerCase();
          let at = index.get(sheet);
          if (!at) index.set(sheet, (at = { byCol: new Map(), wide: [] }));
          const dep: Dependent = { key: `${i}:${r}:${c}`, i, r, c, r0: ref.r0, r1: ref.r1, c0: ref.c0, c1: ref.c1 };
          if (ref.c1 - ref.c0 >= WIDE) at.wide.push(dep);
          else
            for (let col = ref.c0; col <= ref.c1; col++) {
              const list = at.byCol.get(col);
              if (list) list.push(dep);
              else at.byCol.set(col, [dep]);
            }
        }
      }
    }
  });

  const affected = new Set<string>(seeds.map((d) => d.key));
  const queue: Area[] = [...changed, ...seeds.map((d) => ({ sheet: state.sheets[d.i]!.name.toLowerCase(), r0: d.r, r1: d.r, c0: d.c, c1: d.c }))];
  while (queue.length) {
    const a = queue.pop()!;
    const at = index.get(a.sheet);
    if (!at) continue;
    const visit = (d: Dependent) => {
      if (affected.has(d.key) || d.r1 < a.r0 || d.r0 > a.r1 || d.c1 < a.c0 || d.c0 > a.c1) return;
      affected.add(d.key);
      queue.push({ sheet: state.sheets[d.i]!.name.toLowerCase(), r0: d.r, r1: d.r, c0: d.c, c1: d.c });
    };
    at.wide.forEach(visit);
    if (a.c1 - a.c0 >= WIDE) for (const list of at.byCol.values()) list.forEach(visit);
    else for (let col = a.c0; col <= a.c1; col++) at.byCol.get(col)?.forEach(visit);
  }
  return affected;
}

/**
 * Compute formula values so the preview shows results instead of blanks (Excel recalculates
 * everything on open anyway). Always: formulas without a value. With `changed`: also the formulas
 * those edits affect. Every other formula keeps the value Excel saved, so where this evaluator
 * differs from Excel it can't spoil results the draft didn't touch. A formula it can't model keeps its value.
 */
export function recalc(state: DraftState, changed: "missing" | Area[]): void {
  const budget = { left: RECALC_BUDGET };
  const index = new Map<string, number>();
  state.sheets.forEach((s, i) => index.set(s.name.toLowerCase(), i));
  const idx = (name: string) => index.get(name.toLowerCase()) ?? -1;
  const affected = Array.isArray(changed) ? affectedBy(state, changed) : null;
  const wanted = (i: number, r: number, c: number, v: Cell) => v === null || (affected?.has(`${i}:${r}:${c}`) ?? false);
  const results = new Map<string, Cell | typeof UNSUPPORTED>();
  const computing = new Set<string>();

  const compute = (i: number, r: number, c: number): Cell => {
    const s = state.sheets[i]!;
    const existing = s.rows[r]?.[c] ?? null;
    const key = `${i}:${r}:${c}`;
    const done = results.get(key);
    if (done === UNSUPPORTED) {
      if (existing !== null) return existing;
      throw new Unsupported("dependency");
    }
    if (done !== undefined) return done;
    if (computing.has(key)) throw new Unsupported("circular reference");
    computing.add(key);
    try {
      budget.left--;
      const v = evaluateFormula(s.formulas[r]![c]!, wb, s.name, r, budget);
      results.set(key, v);
      return v;
    } catch (e) {
      if (e instanceof OutOfBudget) throw e;
      // Anything else (an unmodelled function, a bug in a function): this formula keeps its value.
      results.set(key, UNSUPPORTED);
      if (existing !== null) return existing;
      throw e instanceof Unsupported ? e : new Unsupported(String(e));
    } finally {
      computing.delete(key);
    }
  };

  const wb: Workbook = {
    hasSheet: (name) => idx(name) >= 0,
    rowCount: (name) => state.sheets[idx(name)]!.rows.length,
    value(name, r, c) {
      const i = idx(name);
      const s = state.sheets[i]!;
      const v = s.rows[r]?.[c] ?? null;
      return s.formulas[r]?.[c] !== undefined && wanted(i, r, c, v) ? compute(i, r, c) : v;
    },
  };

  outer: for (let i = 0; i < state.sheets.length; i++) {
    const s = state.sheets[i]!;
    if (!s.formulaCount) continue;
    for (let r = 0; r < s.formulas.length; r++) {
      const rec = s.formulas[r];
      if (!rec) continue;
      for (const k of Object.keys(rec)) {
        const c = Number(k);
        if (!wanted(i, r, c, s.rows[r]?.[c] ?? null)) continue;
        try {
          compute(i, r, c);
        } catch (e) {
          if (e instanceof OutOfBudget) break outer;
          if (!(e instanceof Unsupported)) throw e;
        }
      }
    }
  }

  for (const [key, v] of results) {
    if (v === UNSUPPORTED) continue;
    const [i, r, c] = key.split(":").map(Number) as [number, number, number];
    const existing = state.sheets[i]!.rows[r]?.[c] ?? null;
    if (!replaces(existing, v)) continue;
    const s = own(state, i);
    if (r >= s.rows.length || c >= s.colCount) continue;
    rowW(s, r)[c] = v;
  }
}

/** Whether a computed value should replace a cell's current one (tolerating float noise and date display text). */
function replaces(existing: Cell, v: Cell): boolean {
  const near = (a: number, b: number) => Math.abs(a - b) <= 1e-9 * Math.max(1, Math.abs(a), Math.abs(b));
  if (typeof existing === "number" && typeof v === "number") return !near(existing, v);
  // A date-formatted result is held as its display text ("2025-01-04"); the same date as a serial is no change.
  if (typeof existing === "string" && typeof v === "number") {
    const serial = dateSerial(existing);
    return serial === undefined || !near(serial, v);
  }
  return existing !== v;
}
