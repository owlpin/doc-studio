import { defineTool } from "eve/tools";
import { z } from "zod";
import { compareTextNumeric, maxOf, minOf, pushAll } from "../lib/array";
import { drafts, loadSheet } from "../lib/excel-context";
import { draftOutcome, summarizeDiffs } from "../lib/drafts/describe";
import { quoteSheet } from "../lib/drafts/engine";
import type { DraftOp } from "../lib/drafts/ops";
import { colLetter } from "../lib/formats/excel/a1";
import { toNumber } from "../lib/formats/excel/expr";
import type { Cell } from "../lib/formats/excel/read";
import { compileFilters, resolveColumn, valueType } from "../lib/formats/excel/table";
import { docIdSchema, filterSchema, sheetSchema } from "../lib/formats/excel/schemas";
import { store } from "../lib/context";

const MAX_ROWS = 2000;
const MAX_COLS = 50;
const BLANK = "(空)";
type Fn = "sum" | "count" | "avg" | "min" | "max";
const FN_LABEL: Record<Fn, string> = { sum: "求和", count: "计数", avg: "平均", min: "最小", max: "最大" };

/**
 * Group key: the raw value (not trimmed), so a formula criterion pointing at the label cell
 * matches exactly the rows that were grouped together. Clean data first for tidy groups.
 */
const keyOf = (v: Cell): Cell => (v === null || v === "" ? BLANK : v);
const cmp = (a: Cell, b: Cell) => {
  if (a === BLANK || b === BLANK) return a === b ? 0 : a === BLANK ? 1 : -1;
  if (typeof a === "number" && typeof b === "number") return a - b;
  return compareTextNumeric(String(a), String(b));
};

function aggregate(fn: Fn, values: Cell[]): number | null {
  if (fn === "count") return values.filter((v) => v !== null && v !== "").length;
  const nums = values.filter((v): v is number => typeof v === "number");
  if (!nums.length) return fn === "sum" ? 0 : null;
  if (fn === "sum") return Math.round(nums.reduce((a, b) => a + b, 0) * 1e10) / 1e10;
  if (fn === "avg") return Math.round((nums.reduce((a, b) => a + b, 0) / nums.length) * 1e10) / 1e10;
  return fn === "min" ? minOf(nums) : maxOf(nums);
}

/** A literal SUMIFS criterion: exact match ("=" so text like ">5" isn't an operator), wildcards escaped. */
const literal = (v: string) => `"=${v.replace(/[~*?]/g, "~$&").replace(/"/g, '""')}"`;
/** Criterion matching one group key (numbers bare, text literal). */
const keyCriterion = (k: Cell) => (typeof k === "number" ? String(k) : literal(String(k)));

export default defineTool({
  // Low-frequency: kept out of the tool list sent on every call; found via eve__search, called via eve__tool.
  deferred: true,
  label: { start: () => "生成透视汇总" },
  description:
    "按字段分组汇总（类似数据透视表），结果写入一张新工作表（直接修改并记入变更记录）：rows 为行分组字段（1-2 个），columns 为可选的列分组字段，" +
    "value 为汇总方式（sum/count/avg/min/max）。带合计行和合计列。同一文件内默认写成 SUMIFS/COUNTIFS/AVERAGEIFS 等公式（附计算结果），" +
    "源数据变化后汇总自动更新；按日期分组或筛选条件无法用公式表达时写入数值。只想看结果、不需要新表时用 excel_query。",
  inputSchema: z.object({
    docId: docIdSchema,
    sheet: sheetSchema,
    rows: z.array(z.string()).min(1).max(2).describe("行分组字段（列名）"),
    columns: z.string().optional().describe("列分组字段（列名），其每个取值成为一列"),
    value: z.object({ fn: z.enum(["sum", "count", "avg", "min", "max"]).default("sum"), column: z.string().optional().describe("汇总的列；count 可省略") }),
    filters: z.array(filterSchema).max(50).optional().describe("先筛选再汇总"),
    target: z.string().optional().describe("新工作表名称，默认「<原表名>汇总」"),
    formulas: z.boolean().default(true).describe("写成 Excel 公式（同一文件内）"),
  }),
  async execute({ docId, sheet, rows: rowFields, columns: colField, value, filters, target, formulas: wantFormulas }, ctx) {
    const src = await loadSheet(docId, sheet);
    const t = src.table;
    const rcs = rowFields.map((n) => resolveColumn(t, n));
    const cc = colField ? resolveColumn(t, colField) : undefined;
    const vc = value.column ? resolveColumn(t, value.column) : undefined;
    if (value.fn !== "count" && vc === undefined) throw new Error(`${FN_LABEL[value.fn]}需要指定 value.column`);
    const pass = compileFilters(t, filters);
    const data = t.rows.filter(pass);

    // Groups.
    const rowKeys = new Map<string, Cell[]>(); // joined key -> per-field keys
    const colKeys = new Map<string, Cell>();
    const cells = new Map<string, Cell[]>(); // rowKey \u0001 colKey -> values
    for (const r of data) {
      const rk = rcs.map((c) => keyOf(r[c] ?? null));
      const rj = rk.map((k) => `${typeof k}:${String(k)}`).join("\u0001");
      if (!rowKeys.has(rj)) rowKeys.set(rj, rk);
      const cv = cc === undefined ? "" : keyOf(r[cc] ?? null);
      const ck = `${typeof cv}:${String(cv)}`;
      if (!colKeys.has(ck)) colKeys.set(ck, cv);
      const k = `${rj}\u0002${ck}`;
      const list = cells.get(k) ?? [];
      list.push(vc === undefined ? 1 : (r[vc] ?? null));
      cells.set(k, list);
    }
    if (rowKeys.size > MAX_ROWS) throw new Error(`分组太多（${rowKeys.size} 行，最多 ${MAX_ROWS}）：换一个字段或先筛选`);
    if (colKeys.size > MAX_COLS) throw new Error(`「${colField}」的取值太多（${colKeys.size} 个，最多 ${MAX_COLS}）：换一个列分组字段`);
    const rowList = [...rowKeys.entries()].sort(([, a], [, b]) => {
      for (let i = 0; i < a.length; i++) {
        const d = cmp(a[i] ?? null, b[i] ?? null);
        if (d) return d;
      }
      return 0;
    });
    const colList: [string, Cell][] = cc === undefined ? [["string:", ""]] : [...colKeys.entries()].sort(([, a], [, b]) => cmp(a, b));

    // Formulas only when SUMIFS-style criteria can express the grouping and the filters.
    const isDate = (c: number) => data.some((r) => valueType(r[c] ?? null) === "date");
    const criteriaFor = (f: NonNullable<typeof filters>[number]): string | null => {
      const v = f.value;
      if (Array.isArray(v) || v === undefined || v === null) return null;
      // Comparisons don't take wildcards; <> and contains do, so escape * ? ~ there.
      const raw = String(v).replace(/"/g, '""');
      const s = f.op === "ne" || f.op === "contains" ? raw.replace(/[~*?]/g, "~$&") : raw;
      switch (f.op) {
        case "eq": return typeof v === "number" ? String(v) : literal(String(v));
        case "ne": return `"<>${s}"`;
        case "gt": return `">${s}"`;
        case "gte": return `">=${s}"`;
        case "lt": return `"<${s}"`;
        case "lte": return `"<=${s}"`;
        case "contains": return `"*${s}*"`;
        default: return null;
      }
    };
    const filterCrit = (filters ?? []).map((f) => ({ col: resolveColumn(t, f.column), crit: criteriaFor(f) }));
    const why: string[] = [];
    if ([...rcs, ...(cc === undefined ? [] : [cc])].some(isDate)) why.push("按日期分组");
    if (filterCrit.some((f) => f.crit === null)) why.push("筛选条件无法写成公式");
    if (filterCrit.some((f) => isDate(f.col))) why.push("按日期筛选");
    // Filters trim text and read "1,200" as a number; criteria match the cell as written.
    const loose = (c: number) => t.rows.some((r) => typeof r[c] === "string" && ((r[c] as string) !== (r[c] as string).trim() || toNumber(r[c]) !== null));
    if (filterCrit.some((f) => loose(f.col))) why.push("筛选列含首尾空格或文本型数字");
    // Excel criteria ignore case, treat 1 and "1" alike, read numeric text as a number ("00123" is 123) and
    // compare numbers to 15 significant digits (two ID card numbers differing in the last digits are one):
    // keys that only differ that way would be summed together by the formulas while the groups keep them apart.
    const NUMERIC_TEXT = /^\s*[+-]?(?:\d+\.?\d*|\.\d+)(?:e[+-]?\d+)?\s*$/i;
    const asExcelSees = (k: Cell) =>
      typeof k === "number" || (typeof k === "string" && NUMERIC_TEXT.test(k)) ? String(Number(Number(k).toPrecision(15))) : String(k).toLowerCase();
    const collides = (keys: Cell[]) => {
      const seen = new Set<string>();
      for (const k of keys) {
        if (k === BLANK) continue;
        const n = asExcelSees(k);
        if (seen.has(n)) return true;
        seen.add(n);
      }
      return false;
    };
    const fieldKeys = rcs.map((_, i) => [...new Set(rowList.map(([, rk]) => rk[i] ?? null))]);
    if (fieldKeys.some(collides) || (cc !== undefined && collides(colList.map(([, v]) => v)))) why.push("分组值只有大小写、数字/文本或超过 15 位的数字之差");
    // The groups are counted on the read view; the formulas see the cells of the file. Where the two
    // differ, formulas would recalculate to other numbers than the values written with them.
    const usedCols = new Set([...rcs, ...(cc === undefined ? [] : [cc]), ...(vc === undefined ? [] : [vc]), ...filterCrit.map((f) => f.col)].map(colLetter));
    if (src.view.filledMerges.some((m) => usedCols.has(/^[A-Z]+/.exec(m)?.[0] ?? ""))) why.push("用到的列有纵向合并单元格");
    if (src.view.summaryRows.some((r) => r.row < src.view.dataEnd)) why.push("数据中间有小计行");
    const formulas = wantFormulas && !why.length;

    // Lay out the new sheet.
    const h = src.headerRow; // 1-based header row in the source
    const srcName = quoteSheet(src.grid.name);
    const range = (c: number) => `${srcName}!$${colLetter(c)}$${h + 1}:$${colLetter(c)}$${src.view.dataEnd}`;
    const nRowFields = rcs.length;
    const valueLabel = `${FN_LABEL[value.fn]}${vc !== undefined ? `(${t.columns[vc]})` : ""}`;
    const header: Cell[] = [...rowFields.map((n) => t.columns[resolveColumn(t, n)]!), ...(cc === undefined ? [valueLabel] : [...colList.map(([, v]) => v), "合计"])];
    const out: { r: number; c: number; v: Cell; f?: string }[] = header.map((v, c) => ({ r: 0, c, v }));
    const fnName = { sum: "SUMIFS", count: "COUNTIFS", avg: "AVERAGEIFS", min: "MINIFS", max: "MAXIFS" }[value.fn];
    const plain = { sum: "SUM", count: "COUNTA", avg: "AVERAGE", min: "MIN", max: "MAX" }[value.fn];
    const build = (conds: [number, string][]) => {
      const all = [...conds, ...filterCrit.map((f) => [f.col, f.crit!] as [number, string])];
      // Counting a column counts its non-blank cells (as the cached values do).
      if (value.fn === "count" && vc !== undefined) all.push([vc, '"<>"']);
      if (!all.length) return value.fn === "count" ? `ROWS(${range(rcs[0]!)})` : `IFERROR(${plain}(${range(vc!)}),"")`;
      const crit = all.map(([c, k]) => `${range(c)},${k}`).join(",");
      if (value.fn === "count") return `COUNTIFS(${crit})`;
      return `IFERROR(${fnName}(${range(vc!)},${crit}),"")`;
    };
    // Blank keys can't be matched by a criterion (those cells get plain values).
    const keyRef = (_row: number, _i: number, key: Cell) => (key === BLANK ? null : keyCriterion(key));
    const colRef = (_c: number, key: Cell) => (key === BLANK ? null : keyCriterion(key));

    const totalsByCol = colList.map(() => [] as Cell[]);
    const allValues: Cell[] = [];
    rowList.forEach(([rj, rk], i) => {
      const row = i + 1;
      rk.forEach((k, j) => out.push({ r: row, c: j, v: k }));
      const rowValues: Cell[] = [];
      colList.forEach(([ck, cv], j) => {
        const vals = cells.get(`${rj}\u0002${ck}`) ?? [];
        pushAll(rowValues, vals);
        pushAll(totalsByCol[j]!, vals);
        const v = aggregate(value.fn, vals);
        const c = nRowFields + j;
        const conds: ([number, string] | null)[] = [
          ...rk.map((k, x) => (keyRef(row, x, k) ? ([rcs[x]!, keyRef(row, x, k)!] as [number, string]) : null)),
          ...(cc === undefined ? [] : [colRef(c, cv) ? ([cc, colRef(c, cv)!] as [number, string]) : null]),
        ];
        // Blank keys can't be matched by a criterion: those cells get values.
        const f = formulas && conds.every(Boolean) ? build(conds as [number, string][]) : undefined;
        out.push(f ? { r: row, c, v, f } : { r: row, c, v });
      });
      pushAll(allValues, rowValues);
      if (cc !== undefined) {
        const c = nRowFields + colList.length;
        const v = aggregate(value.fn, rowValues);
        const first = colLetter(nRowFields);
        const last = colLetter(nRowFields + colList.length - 1);
        const f = formulas
          ? value.fn === "sum" || value.fn === "count"
            ? `SUM(${first}${row + 1}:${last}${row + 1})`
            : rk.every((k) => k !== BLANK)
              ? build(rk.map((k, x) => [rcs[x]!, keyRef(row, x, k)!] as [number, string]))
              : undefined
          : undefined;
        out.push(f ? { r: row, c, v, f } : { r: row, c, v });
      }
    });
    // Totals row.
    const tr = rowList.length + 1;
    out.push({ r: tr, c: 0, v: "合计" });
    const totalCols = cc === undefined ? 1 : colList.length + 1;
    for (let j = 0; j < totalCols; j++) {
      const c = nRowFields + j;
      const vals = j < colList.length && cc !== undefined ? totalsByCol[j]! : allValues;
      const v = aggregate(value.fn, vals);
      let f: string | undefined;
      if (formulas) {
        if (value.fn === "sum" || value.fn === "count") f = `SUM(${colLetter(c)}2:${colLetter(c)}${tr})`;
        else if (cc !== undefined && j < colList.length) f = colList[j]![1] !== BLANK ? build([[cc, colRef(c, colList[j]![1])!]]) : undefined;
        else f = build([]);
      }
      out.push(f ? { r: tr, c, v, f } : { r: tr, c, v });
    }

    const loaded = await drafts().load(docId);
    const taken = new Set(loaded.current.sheets.map((s) => s.name.toLowerCase()));
    let name = (target ?? `${src.grid.name}汇总`).slice(0, 31);
    for (let i = 2; taken.has(name.toLowerCase()); i++) name = `${(target ?? `${src.grid.name}汇总`).slice(0, 28)} ${i}`;
    const width = header.length;
    const ops: DraftOp[] = [
      { kind: "addSheet", sheet: name },
      { kind: "setCells", sheet: name, cells: out },
      { kind: "format", sheet: name, r0: 0, r1: 0, c0: 0, c1: width - 1, style: { bold: true, fill: "DDEBF7" } },
      { kind: "format", sheet: name, r0: tr, r1: tr, c0: 0, c1: width - 1, style: { bold: true } },
      // "#,##0.##" would show integers as "5." in Excel: pick whole or two-decimal format.
      {
        kind: "format",
        sheet: name,
        r0: 1,
        r1: tr,
        c0: nRowFields,
        c1: width - 1,
        style: { numFmt: out.every((x) => x.r === 0 || x.c < nRowFields || typeof x.v !== "number" || Number.isInteger(x.v)) ? "#,##0" : "#,##0.00" },
      },
      { kind: "freeze", sheet: name, rows: 1, cols: nRowFields },
    ];
    const { entry, logs, diffs } = await drafts().addEntry(docId, { author: "agent", label: `透视汇总「${name}」`, ops });
    const preview = out.filter((c) => c.r <= 10).reduce<Cell[][]>((acc, c) => {
      (acc[c.r] ??= Array(width).fill(null))[c.c] = c.v;
      return acc;
    }, []);
    return {
      docId,
      name: src.meta.name,
      sheet: name,
      entryId: entry.id,
      label: entry.label,
      log: logs,
      changes: summarizeDiffs(diffs),
      groups: rowList.length,
      columns: colList.length,
      formulas,
      noFormulaReason: wantFormulas && !formulas ? why.join("、") : undefined,
      preview,
    };
  },
  toModelOutput(out) {
    const [head = [], ...body] = out.preview;
    return {
      type: "text",
      value: [
        draftOutcome(out),
        `新工作表「${out.sheet}」：${out.groups} 行分组 × ${out.columns} 列，${out.formulas ? "汇总值为公式（附计算结果）" : `汇总值为数值${out.noFormulaReason ? `（${out.noFormulaReason}，无法用公式表达）` : ""}`}。`,
        "前几行：",
        [head, ...body].map((r) => `| ${(r ?? []).map((v) => (v === null ? "" : String(v))).join(" | ")} |`).join("\n"),
      ].join("\n"),
    };
  },
});
