import { compareText } from "../../array";
import { colIndex, colLetter } from "./a1";
import { assertRegexInput, compileSafeRegex } from "../../safe-regex";
import { compileExpr, toNumber } from "./expr";
import type { Cell, SheetGrid } from "./read";
import type { Aggregate, Filter, QuerySpec, TransformOp } from "./schemas";

/** A header + rows view of a sheet. Column names are unique, non-empty strings. */
export type Table = {
  columns: string[];
  rows: Cell[][];
  /** Per-column Excel formula template with `{row}` placeholder (computed columns). */
  formulas?: (string | undefined)[];
  /** Per-column source: index of the input column this column came from (undefined = new). */
  colOrigins?: (number | undefined)[];
};

/**
 * Row provenance through applyTransforms: rows tagged here keep their tag across copies,
 * filters and sorts, so a caller can tell which input row each output row came from.
 */
export const rowSource = new WeakMap<Cell[], number>();
function inherit(from: Cell[], to: Cell[]): Cell[] {
  const tag = rowSource.get(from);
  if (tag !== undefined) rowSource.set(to, tag);
  return to;
}

export type ColumnType = "number" | "string" | "date" | "boolean" | "empty" | "mixed";

const DATE_RE = /^\d{4}-\d{2}-\d{2}( \d{2}:\d{2}(:\d{2})?)?$/;

// ---------------------------------------------------------------- grid -> table

const isBlankCell = (v: Cell | undefined) => v === null || v === undefined || v === "";

type Merge = { r0: number; c0: number; r1: number; c1: number };
const MERGE_RE = /^([A-Z]+)(\d+)(?::([A-Z]+)(\d+))?$/;
function parseMerges(merges: string[] | undefined): Merge[] {
  const out: Merge[] = [];
  for (const m of merges ?? []) {
    const x = MERGE_RE.exec(m.toUpperCase());
    if (!x) continue;
    const a = { r: Number(x[2]) - 1, c: colIndex(x[1]!) };
    const b = x[3] ? { r: Number(x[4]) - 1, c: colIndex(x[3]) } : a;
    out.push({ r0: Math.min(a.r, b.r), c0: Math.min(a.c, b.c), r1: Math.max(a.r, b.r), c1: Math.max(a.c, b.c) });
  }
  return out;
}

/**
 * A group row of a two-row header: it has a horizontal merge (一季度 over 销量 / 金额), at least
 * two names, and the row below holds the column names (all text, at least two of them).
 */
function isGroupHeaderRow(grid: SheetGrid, r: number, merges = parseMerges(grid.merges)): boolean {
  if (!merges.some((m) => m.r0 === r && m.c1 > m.c0)) return false;
  // A title row ("2026 年销售明细" merged across the table) has one cell; group names come in twos.
  if ((grid.rows[r] ?? []).filter((v) => !isBlankCell(v)).length < 2) return false;
  const below = grid.rows[r + 1];
  if (!below) return false;
  const filled = below.filter((v) => !isBlankCell(v));
  return filled.length >= 2 && filled.every((v) => typeof v === "string");
}

/**
 * Pick the header row: the first of the top 20 rows whose non-empty count is at
 * least 60% of the widest such row (skips title rows like "2026 年销售报表").
 * For a two-row header (merged group names above the column names) this is the lower row.
 */
export function detectHeaderRow(grid: SheetGrid): number {
  const scan = grid.rows.slice(0, 20);
  const counts = scan.map((r) => r.filter((v) => v !== null && v !== "").length);
  const max = Math.max(0, ...counts);
  if (max === 0) return 0;
  const idx = counts.findIndex((c) => c >= Math.max(1, Math.ceil(max * 0.6)));
  if (idx < 0) return 0;
  return isGroupHeaderRow(grid, idx) ? idx + 1 : idx;
}

/** "合计" / "总计" / "小计" / "Total" as a row label. */
const TOTAL_LABEL = /^(合\s*计|总\s*计|小\s*计|总\s*和|共\s*计|累\s*计|总合计|全部合计|grand\s*total|sub\s*total|total|sum)\s*[:：]?$/i;
/** A note under a table: 备注：…, 注：…, 制表人：…, 数据来源：… */
const NOTE_LABEL = /^(备\s*注|注|说\s*明|制表|制表人|审核|审核人|填表|填表人|填报|数据来源|来源|单位|日期)\s*[:：]|^(注|说明)\s*\d*[.、]|^\*/;

export type SummaryRow = { row: number; kind: "total" | "note"; label: string };

function rowLabel(row: Cell[], width: number): { label?: string; filled: number } {
  let filled = 0;
  let label: string | undefined;
  for (let c = 0; c < width; c++) {
    const v = row[c];
    if (isBlankCell(v)) continue;
    filled++;
    // The label sits in the first cells of the row (合计 | | 300), not in some data column further right.
    if (label === undefined && filled <= 2 && typeof v === "string" && TOTAL_LABEL.test(v.trim())) label = v.trim();
  }
  return { label, filled };
}

/**
 * Rows at the bottom of the table that are not data: a 合计 / 总计 row, or notes such as
 * "备注：…" (one text cell). Returns the end of the data block (exclusive, 0-based) and the
 * footer rows. Statistics must not count these rows, and sorting must leave them at the bottom.
 */
export function tableFooter(grid: Pick<SheetGrid, "rows">, headerRow: number, width: number): { dataEnd: number; footer: SummaryRow[] } {
  let end = grid.rows.length;
  while (end > headerRow + 1 && grid.rows[end - 1]!.slice(0, width).every(isBlankCell)) end--;
  const footer: SummaryRow[] = [];
  let r = end - 1;
  let dataEnd = end;
  // Look at most 8 rows up; stop at the first row that is data.
  for (let seen = 0; r > headerRow && seen < 8; r--, seen++) {
    const row = grid.rows[r]!;
    if (row.slice(0, width).every(isBlankCell)) continue;
    const { label, filled } = rowLabel(row, width);
    const only = filled === 1 ? row.slice(0, width).find((v) => !isBlankCell(v)) : undefined;
    if (label !== undefined) footer.unshift({ row: r, kind: "total", label });
    else if (typeof only === "string" && width >= 2 && NOTE_LABEL.test(only.trim())) footer.unshift({ row: r, kind: "note", label: only.trim() });
    else break;
    dataEnd = r;
  }
  // A footer needs data above it: a lone "合计" right under the header is not one.
  if (dataEnd <= headerRow + 1) return { dataEnd: end, footer: [] };
  return { dataEnd, footer };
}

export type TableView = Table & {
  headerRow: number;
  /** Rows the header names were built from (0-based): [headerRow], or [group row, headerRow]. */
  headerRows: number[];
  /** End of the data block (exclusive, 0-based): the 合计 / 备注 rows below it are left out. */
  dataEnd: number;
  /** 合计 / 小计 / 备注 rows left out of `rows` (0-based sheet rows). */
  summaryRows: SummaryRow[];
  /** Vertical merges in the data whose value was copied into every row they span (read view only). */
  filledMerges: string[];
};

/**
 * `read: true` is the view statistics see: subtotal rows inside the table are left out too, and a
 * vertically merged cell (部门 spanning its people) counts for every row it spans. Edits use the
 * plain view, so they never write the copied values into the file.
 */
export function tableFromGrid(grid: SheetGrid, headerRow = detectHeaderRow(grid), opts: { read?: boolean } = {}): TableView {
  const header = grid.rows[headerRow] ?? [];
  const merges = parseMerges(grid.merges);
  const group = headerRow > 0 && isGroupHeaderRow(grid, headerRow - 1, merges) ? grid.rows[headerRow - 1]! : undefined;
  let width = grid.colCount;
  // Drop trailing columns that have no header and no data.
  while (width > 0 && header[width - 1] == null && grid.rows.every((r) => r[width - 1] == null)) width--;

  const groupName = (c: number): Cell => {
    if (!group) return null;
    const m = merges.find((x) => x.r0 <= headerRow - 1 && x.r1 >= headerRow - 1 && x.c0 <= c && x.c1 >= c);
    return m ? (grid.rows[m.r0]?.[m.c0] ?? null) : (group[c] ?? null);
  };
  const raw = Array.from({ length: width }, (_, c) => {
    const leaf = isBlankCell(header[c]) ? "" : String(header[c]).trim();
    const parent = isBlankCell(groupName(c)) ? "" : String(groupName(c)).trim();
    const name = !parent || parent === leaf ? leaf : !leaf ? parent : `${parent}-${leaf}`;
    return name === "" ? `列${colLetter(c)}` : name;
  });
  // Repeated headers get _2, _3…, skipping names another column already has (A, A, A_2 -> A, A_3, A_2).
  const reserved = new Set(raw);
  const used = new Set<string>();
  const columns = raw.map((name) => {
    let out = name;
    for (let n = 2; used.has(out); n++) {
      out = `${name}_${n}`;
      if (reserved.has(out)) out = name; // keep looking
    }
    used.add(out);
    return out;
  });

  const { dataEnd, footer } = tableFooter(grid, headerRow, width);
  const summaryRows = [...footer];
  // Vertical merges inside the data (one column): every row they span gets the merged value.
  const fills = new Map<number, Map<number, Cell>>();
  const filledMerges: string[] = [];
  if (opts.read) {
    for (const m of merges) {
      if (m.r1 <= m.r0 || m.c0 !== m.c1 || m.r0 <= headerRow || m.c0 >= width) continue;
      const v = grid.rows[m.r0]?.[m.c0] ?? null;
      if (isBlankCell(v)) continue;
      for (let r = m.r0 + 1; r <= m.r1; r++) {
        if (!isBlankCell(grid.rows[r]?.[m.c0])) continue;
        let row = fills.get(r);
        if (!row) fills.set(r, (row = new Map()));
        row.set(m.c0, v);
      }
      filledMerges.push(`${colLetter(m.c0)}${m.r0 + 1}:${colLetter(m.c1)}${m.r1 + 1}`);
    }
  }
  const rows: Cell[][] = [];
  for (let r = headerRow + 1; r < dataEnd; r++) {
    const src = grid.rows[r]!;
    let row = src.slice(0, width);
    const fill = fills.get(r);
    if (fill) for (const [c, v] of fill) row[c] = v;
    if (!row.some((v) => v !== null && v !== "")) continue;
    if (opts.read) {
      const { label } = rowLabel(row, width);
      if (label !== undefined) {
        summaryRows.push({ row: r, kind: "total", label });
        continue;
      }
    }
    rows.push(row);
  }
  summaryRows.sort((a, b) => a.row - b.row);
  return { columns, rows, headerRow, headerRows: group ? [headerRow - 1, headerRow] : [headerRow], dataEnd, summaryRows, filledMerges };
}

// ---------------------------------------------------------------- columns & types

export function resolveColumn(table: Pick<Table, "columns">, name: string): number {
  let i = table.columns.indexOf(name);
  if (i < 0) {
    const norm = (s: string) => s.replace(/\s+/g, "").toLowerCase();
    i = table.columns.findIndex((c) => norm(c) === norm(name));
  }
  if (i < 0) throw new Error(`找不到列「${name}」。可用的列：${table.columns.join("、")}`);
  return i;
}

export function valueType(v: Cell): ColumnType {
  if (v === null || v === "") return "empty";
  if (typeof v === "number") return "number";
  if (typeof v === "boolean") return "boolean";
  if (DATE_RE.test(v)) return "date";
  return "string";
}

export function columnType(rows: Cell[][], c: number): ColumnType {
  const types = new Map<ColumnType, number>();
  for (const r of rows) {
    const t = valueType(r[c] ?? null);
    if (t !== "empty") types.set(t, (types.get(t) ?? 0) + 1);
  }
  if (types.size === 0) return "empty";
  const [top, topCount] = [...types.entries()].sort((a, b) => b[1] - a[1])[0]!;
  const total = [...types.values()].reduce((a, b) => a + b, 0);
  return topCount / total >= 0.95 ? top : "mixed";
}

export type ColumnProfile = {
  name: string;
  letter: string;
  type: ColumnType;
  nullCount: number;
  distinct: number;
  min?: number | string;
  max?: number | string;
  sum?: number;
  topValues?: { value: Cell; count: number }[];
  /** Text cells that hold a number ("1,200", "¥300", " 12 "): SUM in Excel skips them. */
  textNumbers?: number;
  /** Numbers of 16+ digits (ID card / bank card numbers stored as numbers): the last digits are lost. */
  longNumbers?: number;
  /** Text dates not in YYYY-MM-DD form ("2026/1/6", "2026年1月7日"): they sort and filter as text. */
  textDates?: number;
};

const LOOSE_DATE = /^(\d{4}[-/.年]\d{1,2}[-/.月]\d{1,2}日?|\d{1,2}月\d{1,2}日)(\s+\d{1,2}:\d{2}(:\d{2})?)?$/;

export function profileTable(table: Table): ColumnProfile[] {
  return table.columns.map((name, c) => {
    const type = columnType(table.rows, c);
    let nullCount = 0;
    const freq = new Map<string, { value: Cell; count: number }>();
    let min: number | string | undefined;
    let max: number | string | undefined;
    let sum = 0;
    let textNumbers = 0;
    let longNumbers = 0;
    let textDates = 0;
    for (const r of table.rows) {
      const v = r[c] ?? null;
      if (v === null || v === "") {
        nullCount++;
        continue;
      }
      if (typeof v === "string") {
        // Codes stay text: ID / phone / card numbers (11+ digits) and numbers with leading zeros (00123).
        const code = /^\s*(0\d+|\d{11,}[\dXx]?)\s*$/.test(v);
        if (!code && toNumber(v) !== null) textNumbers++;
        else if (!DATE_RE.test(v) && LOOSE_DATE.test(v.trim())) textDates++;
      } else if (typeof v === "number" && Number.isInteger(v) && Math.abs(v) >= 1e15) longNumbers++;
      const key = typeof v + ":" + String(v);
      const f = freq.get(key);
      if (f) f.count++;
      else if (freq.size < 50_000) freq.set(key, { value: v, count: 1 });
      if (type === "number" && typeof v === "number") {
        sum += v;
        min = min === undefined ? v : Math.min(min as number, v);
        max = max === undefined ? v : Math.max(max as number, v);
      } else if (type === "date" && typeof v === "string") {
        if (min === undefined || v < (min as string)) min = v;
        if (max === undefined || v > (max as string)) max = v;
      }
    }
    const profile: ColumnProfile = { name, letter: colLetter(c), type, nullCount, distinct: freq.size };
    if (min !== undefined) Object.assign(profile, { min, max });
    if (type === "number" && !longNumbers) profile.sum = round(sum);
    if (textNumbers) profile.textNumbers = textNumbers;
    if (longNumbers) profile.longNumbers = longNumbers;
    if (textDates) profile.textDates = textDates;
    if ((type === "string" || type === "mixed") && freq.size <= 30) {
      profile.topValues = [...freq.values()].sort((a, b) => b.count - a.count).slice(0, 10);
    }
    return profile;
  });
}

// ---------------------------------------------------------------- filters & compare

function compare(a: Cell, b: Cell): number {
  if (a === b) return 0;
  if (a === null || a === "") return 1; // nulls last
  if (b === null || b === "") return -1;
  const na = toNumber(a);
  const nb = toNumber(b);
  if (na !== null && nb !== null) return na - nb;
  // Numbers before text: a consistent order even when a column mixes both.
  if (na !== null) return -1;
  if (nb !== null) return 1;
  return compareText(String(a), String(b));
}

function eq(a: Cell, b: unknown): boolean {
  if (a === null || a === "") return b === null || b === "";
  const na = toNumber(a);
  const nb = toNumber(b);
  if (na !== null && nb !== null) return na === nb;
  return String(a).trim() === String(b ?? "").trim();
}

/**
 * Canonical key for "same value" under `eq` semantics: blank -> null, numeric-looking
 * values -> number ("1", 1 and "1,0" style text agree), other text trimmed.
 * Use it wherever values are grouped or de-duplicated so grouping matches filtering.
 */
export function valueKey(v: unknown): number | string | boolean | null {
  if (v === null || v === undefined || v === "") return null;
  if (typeof v === "boolean") return v;
  const n = toNumber(v);
  if (n !== null) return n;
  const t = String(v).trim();
  return t === "" ? null : t;
}

export function compileFilters(table: Pick<Table, "columns">, filters: Filter[] = []): (row: Cell[]) => boolean {
  const preds = filters.map((f) => {
    const c = resolveColumn(table, f.column);
    const val = f.value;
    const list = Array.isArray(val) ? val : [val];
    const str = (v: Cell) => (v === null ? "" : String(v)).toLowerCase();
    const needle = String(Array.isArray(val) ? "" : (val ?? "")).toLowerCase();
    switch (f.op) {
      case "eq": return (r: Cell[]) => eq(r[c] ?? null, val);
      case "ne": return (r: Cell[]) => !eq(r[c] ?? null, val);
      case "gt": return (r: Cell[]) => r[c] != null && compare(r[c]!, val as Cell) > 0;
      case "gte": return (r: Cell[]) => r[c] != null && compare(r[c]!, val as Cell) >= 0;
      case "lt": return (r: Cell[]) => r[c] != null && compare(r[c]!, val as Cell) < 0;
      case "lte": return (r: Cell[]) => r[c] != null && compare(r[c]!, val as Cell) <= 0;
      case "contains": return (r: Cell[]) => str(r[c] ?? null).includes(needle);
      case "notContains": return (r: Cell[]) => !str(r[c] ?? null).includes(needle);
      case "startsWith": return (r: Cell[]) => str(r[c] ?? null).startsWith(needle);
      case "endsWith": return (r: Cell[]) => str(r[c] ?? null).endsWith(needle);
      case "in": return (r: Cell[]) => list.some((v) => eq(r[c] ?? null, v));
      case "notIn": return (r: Cell[]) => !list.some((v) => eq(r[c] ?? null, v));
      case "isNull": return (r: Cell[]) => r[c] == null || r[c] === "";
      case "notNull": return (r: Cell[]) => !(r[c] == null || r[c] === "");
    }
  });
  return (row) => preds.every((p) => p(row));
}

function sortRows(table: Table, by: { column: string; dir?: "asc" | "desc" }[]): Cell[][] {
  const keys = by.map((s) => ({ c: resolveColumn(table, s.column), sign: s.dir === "desc" ? -1 : 1 }));
  // Parse each sort key once (toNumber is a regex) instead of on every comparison; same order as compare().
  type Key = { v: Cell; blank: boolean; n: number | null; s: string };
  const keyed = table.rows.map((row) => ({
    row,
    k: keys.map(({ c }): Key => {
      const v = row[c] ?? null;
      return { v, blank: v === null || v === "", n: toNumber(v), s: String(v) };
    }),
  }));
  keyed.sort((a, b) => {
    for (let i = 0; i < keys.length; i++) {
      const x = a.k[i]!;
      const y = b.k[i]!;
      // keep nulls last regardless of direction
      if (x.blank !== y.blank) return x.blank ? 1 : -1;
      if (x.blank || x.v === y.v) continue;
      // Numbers before text, so a column mixing both still sorts consistently.
      const d = x.n !== null && y.n !== null ? x.n - y.n : x.n !== null ? -1 : y.n !== null ? 1 : compareText(x.s, y.s);
      if (d !== 0) return d * keys[i]!.sign;
    }
    return 0;
  });
  return keyed.map((e) => e.row);
}

// ---------------------------------------------------------------- query

export type QueryResult = Table & { totalRows: number; truncated: boolean };

export function queryTable(table: Table, spec: QuerySpec, defaultLimit = 100): QueryResult {
  const pass = compileFilters(table, spec.filters);
  let result: Table = { columns: table.columns, rows: table.rows.filter(pass) };

  const grouping = (spec.groupBy?.length ?? 0) > 0 || (spec.aggregates?.length ?? 0) > 0;
  if (grouping) {
    const groupCols = (spec.groupBy ?? []).map((g) => resolveColumn(table, g));
    const aggs = spec.aggregates?.length ? spec.aggregates : [{ fn: "count" as const }];
    const aggCols = aggs.map((a) => (a.column ? resolveColumn(table, a.column) : -1));
    const groups = new Map<string, { key: Cell[]; rows: Cell[][] }>();
    for (const r of result.rows) {
      // Group by valueKey so "北京" and "北京 ", 1 and "1" are one group, as filters treat them.
      const k = JSON.stringify(groupCols.map((c) => valueKey(r[c] ?? null)));
      let g = groups.get(k);
      if (!g) groups.set(k, (g = { key: groupCols.map((c) => r[c] ?? null), rows: [] }));
      g.rows.push(r);
    }
    if (groups.size === 0 && groupCols.length === 0) groups.set("[]", { key: [], rows: [] });
    result = {
      columns: [
        ...groupCols.map((c) => table.columns[c]!),
        ...aggs.map((a) => a.as ?? (a.fn === "count" && !a.column ? "count" : `${a.fn}(${a.column})`)),
      ],
      rows: [...groups.values()].map((g) => [
        ...g.key,
        ...aggs.map((a, i) => aggregate(a, aggCols[i]!, g.rows)),
      ]),
    };
  } else if (spec.select?.length) {
    const cols = spec.select.map((s) => resolveColumn(table, s));
    result = { columns: cols.map((c) => table.columns[c]!), rows: result.rows.map((r) => cols.map((c) => r[c] ?? null)) };
  }

  if (spec.sort?.length) result = { ...result, rows: sortRows(result, spec.sort) };
  const limit = spec.limit ?? defaultLimit;
  return {
    columns: result.columns,
    rows: result.rows.slice(0, limit),
    totalRows: result.rows.length,
    truncated: result.rows.length > limit,
  };
}

function aggregate(a: Aggregate, c: number, rows: Cell[][]): Cell {
  if (a.fn === "count") return c < 0 ? rows.length : rows.filter((r) => r[c] != null && r[c] !== "").length;
  if (c < 0) throw new Error(`聚合 ${a.fn} 需要指定 column`);
  const vals = rows.map((r) => r[c] ?? null).filter((v) => v !== null && v !== "");
  if (a.fn === "countDistinct") return new Set(vals.map((v) => String(v))).size;
  if (a.fn === "min" || a.fn === "max") {
    if (vals.length === 0) return null;
    return vals.reduce((m, v) => ((a.fn === "min" ? compare(v, m) < 0 : compare(v, m) > 0) ? v : m));
  }
  const nums = vals.map(toNumber).filter((v): v is number => v !== null);
  if (nums.length === 0) return null;
  if (a.fn === "sum") return round(nums.reduce((s, v) => s + v, 0));
  if (a.fn === "avg") return round(nums.reduce((s, v) => s + v, 0) / nums.length);
  const sorted = [...nums].sort((x, y) => x - y);
  const mid = Math.floor(sorted.length / 2);
  return round(sorted.length % 2 ? sorted[mid]! : (sorted[mid - 1]! + sorted[mid]!) / 2);
}

function round(n: number): number {
  return Math.round(n * 1e10) / 1e10;
}

// ---------------------------------------------------------------- transforms

export type TransformResult = { table: Table; log: string[] };

export function applyTransforms(input: Table, ops: TransformOp[]): TransformResult {
  let t: Table = {
    columns: [...input.columns],
    rows: input.rows.map((r) => inherit(r, [...r])),
    formulas: input.formulas ? [...input.formulas] : input.columns.map(() => undefined),
    colOrigins: input.columns.map((_, i) => i),
  };
  const origins = () => (t.colOrigins ??= t.columns.map(() => undefined));
  const log: string[] = [];
  const formulas = () => (t.formulas ??= t.columns.map(() => undefined));
  const textCols = (names?: string[]) =>
    names?.length ? names.map((n) => resolveColumn(t, n)) : t.columns.map((_, i) => i);

  for (const op of ops) {
    switch (op.op) {
      case "trim": {
        let n = 0;
        const cols = textCols(op.columns);
        for (const r of t.rows)
          for (const c of cols) {
            const v = r[c];
            if (typeof v === "string") {
              const nv = v.replace(/　/g, " ").replace(/\s+/g, " ").trim();
              if (nv !== v) {
                r[c] = nv === "" ? null : nv;
                n++;
              }
            }
          }
        log.push(`去除空白：修改 ${n} 个单元格`);
        break;
      }
      case "dedupe": {
        const cols = op.columns?.length ? op.columns.map((n) => resolveColumn(t, n)) : t.columns.map((_, i) => i);
        const seen = new Set<string>();
        const src = op.keep === "last" ? [...t.rows].reverse() : t.rows;
        const kept = src.filter((r) => {
          const k = JSON.stringify(cols.map((c) => (typeof r[c] === "string" ? (r[c] as string).trim() : r[c])));
          if (seen.has(k)) return false;
          seen.add(k);
          return true;
        });
        const removed = t.rows.length - kept.length;
        t.rows = op.keep === "last" ? kept.reverse() : kept;
        log.push(`去重${op.columns?.length ? `（按 ${op.columns.join("、")}）` : ""}：删除 ${removed} 行`);
        break;
      }
      case "fillNull": {
        const c = resolveColumn(t, op.column);
        let n = 0;
        let prev: Cell = null;
        for (const r of t.rows) {
          if (r[c] == null || r[c] === "") {
            const v = op.method === "previous" ? prev : op.method === "zero" ? 0 : (op.value ?? null);
            if (v !== null) {
              r[c] = v;
              n++;
            }
          } else prev = r[c]!;
        }
        log.push(`填充空值「${t.columns[c]}」：${n} 个`);
        break;
      }
      case "cast": {
        const c = resolveColumn(t, op.column);
        let failed = 0;
        const failedSamples: string[] = [];
        for (const r of t.rows) {
          const v = r[c] ?? null;
          if (v === null) continue;
          const nv = castValue(v, op.to);
          // A value that can't be converted (「1月9日」 has no year, 「待定」 is no number) stays as it was.
          if (nv === null) {
            failed++;
            if (failedSamples.length < 3) failedSamples.push(String(v));
            continue;
          }
          r[c] = nv;
        }
        log.push(
          `类型转换「${t.columns[c]}」→ ${op.to}` +
            (failed ? `：${failed} 个值无法转换，保留原样（如 ${failedSamples.map((x) => `「${x}」`).join("、")}）` : ""),
        );
        break;
      }
      case "rename": {
        const c = resolveColumn(t, op.from);
        if (t.columns.includes(op.to) && t.columns[c] !== op.to) throw new Error(`列「${op.to}」已存在`);
        const old = t.columns[c]!;
        log.push(`重命名列「${old}」→「${op.to}」`);
        t.columns[c] = op.to;
        t.formulas = formulas().map((f) => f?.split(`{col:${old}}`).join(`{col:${op.to}}`));
        break;
      }
      case "dropColumns": {
        const drop = new Set(op.columns.map((n) => resolveColumn(t, n)));
        const keep = t.columns.map((_, i) => i).filter((i) => !drop.has(i));
        t = pick(t, keep);
        log.push(`删除列：${op.columns.join("、")}`);
        break;
      }
      case "reorderColumns": {
        const first = op.columns.map((n) => resolveColumn(t, n));
        const rest = t.columns.map((_, i) => i).filter((i) => !first.includes(i));
        t = pick(t, [...first, ...rest]);
        log.push(`调整列顺序`);
        break;
      }
      case "splitColumn": {
        const c = resolveColumn(t, op.column);
        for (const name of op.into) if (t.columns.includes(name)) throw new Error(`列「${name}」已存在`);
        const parts = t.rows.map((r) => {
          const v = r[c];
          if (v == null) return op.into.map(() => null);
          const segs = String(v).split(op.separator);
          // last target column takes the remainder
          return op.into.map((_, i) =>
            i < op.into.length - 1 ? (segs[i]?.trim() || null) : (segs.slice(i).join(op.separator).trim() || null),
          );
        });
        t.columns.splice(c + 1, 0, ...op.into);
        formulas().splice(c + 1, 0, ...op.into.map(() => undefined));
        origins().splice(c + 1, 0, ...op.into.map(() => undefined));
        t.rows.forEach((r, i) => r.splice(c + 1, 0, ...parts[i]!));
        if (!op.keepOriginal) t = pick(t, t.columns.map((_, i) => i).filter((i) => i !== c));
        log.push(`拆分列「${op.column}」→ ${op.into.join("、")}`);
        break;
      }
      case "mergeColumns": {
        const cols = op.columns.map((n) => resolveColumn(t, n));
        if (t.columns.includes(op.into)) throw new Error(`列「${op.into}」已存在`);
        const at = Math.max(...cols) + 1;
        t.columns.splice(at, 0, op.into);
        formulas().splice(at, 0, undefined);
        origins().splice(at, 0, undefined);
        for (const r of t.rows) {
          const merged = cols.map((c) => r[c]).filter((v) => v != null && v !== "").join(op.separator);
          r.splice(at, 0, merged === "" ? null : merged);
        }
        if (!op.keepOriginal) t = pick(t, t.columns.map((_, i) => i).filter((i) => !cols.includes(i)));
        log.push(`合并列 ${op.columns.join("、")} →「${op.into}」`);
        break;
      }
      case "addColumn": {
        if (t.columns.includes(op.name)) throw new Error(`列「${op.name}」已存在`);
        const expr = compileExpr(op.expr);
        const idx = Object.fromEntries(expr.columns.map((n) => [n, resolveColumn(t, n)]));
        const errors = new Map<string, number>();
        let blanks = 0;
        for (const r of t.rows) {
          if (expr.columns.some((n) => r[idx[n]!] == null || r[idx[n]!] === "")) blanks++;
          const v = expr.evaluate((n) => r[idx[n]!] ?? null);
          if (typeof v === "string") errors.set(v, (errors.get(v) ?? 0) + 1);
          r.push(v);
        }
        t.columns.push(op.name);
        origins().push(undefined);
        formulas().push(op.asFormula ? expr.toFormula((n) => `{col:${t.columns[idx[n]!]}}`) : undefined);
        const notes = [
          ...(blanks ? [`${blanks} 行引用了空单元格（按 Excel 规则计为 0）`] : []),
          ...[...errors].map(([e, n]) => `${n} 行结果为 ${e}`),
        ];
        log.push(`新增计算列「${op.name}」= ${op.expr}${notes.length ? `（${notes.join("，")}）` : ""}`);
        break;
      }
      case "deleteRows":
      case "keepRows": {
        const match = compileFilters(t, op.where);
        const before = t.rows.length;
        t.rows = t.rows.filter((r) => (op.op === "deleteRows" ? !match(r) : match(r)));
        log.push(`${op.op === "deleteRows" ? "删除" : "筛选保留"}行：删除 ${before - t.rows.length} 行，剩余 ${t.rows.length} 行`);
        break;
      }
      case "sort": {
        t.rows = sortRows(t, op.by);
        log.push(`排序：${op.by.map((s) => `${s.column} ${s.dir === "desc" ? "降序" : "升序"}`).join("，")}`);
        break;
      }
      case "replace": {
        const cols = op.column ? [resolveColumn(t, op.column)] : t.columns.map((_, i) => i);
        const re = op.regex ? compileSafeRegex(op.find, "g") : null;
        let n = 0;
        for (const r of t.rows)
          for (const c of cols) {
            const v = r[c];
            if (typeof v !== "string") continue;
            if (re) assertRegexInput(v);
            const nv = re ? v.replace(re, op.replaceWith) : v.split(op.find).join(op.replaceWith);
            if (nv !== v) {
              r[c] = nv === "" ? null : nv;
              n++;
            }
          }
        log.push(`替换「${op.find}」→「${op.replaceWith}」：${n} 个单元格`);
        break;
      }
    }
  }
  return { table: t, log };
}

function pick(t: Table, cols: number[]): Table {
  return {
    columns: cols.map((c) => t.columns[c]!),
    rows: t.rows.map((r) => inherit(r, cols.map((c) => r[c] ?? null))),
    formulas: cols.map((c) => t.formulas?.[c]),
    colOrigins: cols.map((c) => t.colOrigins?.[c]),
  };
}

function castValue(v: Cell, to: "number" | "string" | "date" | "boolean"): Cell {
  switch (to) {
    case "number":
      // More digits than a number holds exactly (ID numbers, card numbers): as a number the last ones
      // would become zeros. Not converted, so it stays the text it was.
      if (typeof v === "string" && v.replace(/[^\d]/g, "").replace(/^0+/, "").length > 15 && !/[eE]/.test(v)) return null;
      return toNumber(v);
    case "string":
      return v === null ? null : String(v);
    case "boolean": {
      if (typeof v === "boolean") return v;
      const s = String(v).trim().toLowerCase();
      if (["true", "yes", "y", "1", "是", "对", "√"].includes(s)) return true;
      if (["false", "no", "n", "0", "否", "错", "×"].includes(s)) return false;
      return null;
    }
    case "date": {
      if (typeof v === "number") return null;
      const m = /^(\d{4})[-/.年](\d{1,2})[-/.月](\d{1,2})日?(?:\s+(\d{1,2}):(\d{2})(?::(\d{2}))?)?$/.exec(String(v).trim());
      if (!m) return null;
      const p = (s: string | undefined) => String(s ?? "0").padStart(2, "0");
      const d = `${m[1]}-${p(m[2])}-${p(m[3])}`;
      return m[4] ? `${d} ${p(m[4])}:${p(m[5])}:${p(m[6])}` : d;
    }
  }
}

/** Resolve `{col:名称}` placeholders in formula templates to letters for the final layout. */
export function resolveFormula(template: string, columns: string[]): string {
  return template.replace(/\{col:([^}]*)\}/g, (_, name: string) => {
    const i = columns.indexOf(name);
    if (i < 0) throw new Error(`公式引用的列「${name}」已不存在`);
    return colLetter(i);
  });
}

export function isDateColumn(rows: Cell[][], c: number) {
  return columnType(rows, c) === "date";
}
