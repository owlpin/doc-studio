import { z } from "zod";
import { compareText } from "../../array";
import type { ChartData } from "../../chart-spec";
import { toNumber } from "./expr";
import type { Cell } from "./read";
import { docIdSchema, filterSchema, sheetSchema } from "./schemas";
import { columnType, compileFilters, queryTable, resolveColumn, valueKey, type Table } from "./table";

export const chartSpecSchema = z.object({
  type: z.enum(["bar", "line", "area", "pie", "scatter"]),
  title: z.string(),
  x: z.string().describe("分类/横轴列"),
  y: z
    .array(
      z.object({
        column: z.string().optional().describe("数值列；fn=count 时可省略"),
        fn: z.enum(["sum", "avg", "count", "min", "max"]).default("sum"),
      }),
    )
    .min(1)
    .describe("一个或多个指标（多个指标=多条系列）；scatter 只用第一个且不聚合"),
  seriesBy: z.string().optional().describe("按该列拆分成多条系列（与多个 y 互斥）"),
  filters: z.array(filterSchema).optional(),
  sort: z.enum(["x", "value-desc", "value-asc"]).optional().describe("默认：日期/数字横轴按 x 升序，否则按数值降序"),
  limit: z.number().int().min(1).max(200).default(30).describe("最多显示的分类数"),
});

export const chartToolInputSchema = chartSpecSchema.extend({
  docId: docIdSchema,
  sheet: sheetSchema,
  headerRow: z.number().int().min(1).optional(),
});

export type ChartSpec = z.infer<typeof chartSpecSchema>;

const MAX_SERIES = 12;

export function buildChart(table: Table, spec: ChartSpec): ChartData {
  const yName = spec.y.map((y) => labelOf(y)).join(" / ");
  const xc = resolveColumn(table, spec.x);

  if (spec.type === "scatter") {
    const yc = resolveColumn(table, spec.y[0]!.column ?? "");
    const pass = compileFilters(table, spec.filters);
    const pts: [number, number][] = [];
    for (const r of table.rows) {
      if (!pass(r)) continue;
      const a = toNumber(r[xc] ?? null);
      const b = toNumber(r[yc] ?? null);
      if (a !== null && b !== null) pts.push([a, b]);
      if (pts.length >= 5000) break;
    }
    return { type: "scatter", title: spec.title, xName: table.columns[xc]!, yName, series: [{ name: yName, data: pts }] };
  }

  const xType = columnType(table.rows, xc);
  const sortMode = spec.sort ?? (xType === "date" || xType === "number" ? "x" : "value-desc");
  const aggs = spec.y.map((y, i) => ({ fn: y.fn, column: y.column, as: `__y${i}` }));
  // Normalize the category (and series) columns first so 2024 / "2024" or "华东" / "华东 "
  // form one group; otherwise two groups would share a label and overwrite each other.
  const sc = spec.seriesBy ? resolveColumn(table, spec.seriesBy) : -1;
  const normalized: Table = {
    columns: table.columns,
    rows: table.rows.map((r) => r.map((v, i) => (i === xc || i === sc ? (valueKey(v) as Cell) : v))),
  };
  const grouped = queryTable(
    normalized,
    { filters: spec.filters, groupBy: spec.seriesBy ? [spec.x, spec.seriesBy] : [spec.x], aggregates: aggs },
    Number.MAX_SAFE_INTEGER,
  );

  // Order categories.
  const totals = new Map<string, { x: Cell; total: number }>();
  for (const r of grouped.rows) {
    const k = String(r[0] ?? "(空)");
    const t = totals.get(k) ?? { x: r[0] ?? null, total: 0 };
    t.total += toNumber(r[spec.seriesBy ? 2 : 1] ?? null) ?? 0;
    totals.set(k, t);
  }
  let cats = [...totals.entries()];
  if (sortMode === "x") cats.sort((a, b) => cmp(a[1].x, b[1].x));
  else cats.sort((a, b) => (sortMode === "value-desc" ? b[1].total - a[1].total : a[1].total - b[1].total));
  const omitted = Math.max(0, cats.length - spec.limit);
  cats = cats.slice(0, spec.limit);
  const categories = cats.map(([k]) => k);
  const index = new Map(categories.map((c, i) => [c, i]));

  let series: ChartData["series"];
  if (spec.seriesBy) {
    const bySeries = new Map<string, (number | null)[]>();
    for (const r of grouped.rows) {
      const i = index.get(String(r[0] ?? "(空)"));
      if (i === undefined) continue;
      const name = String(r[1] ?? "(空)");
      if (!bySeries.has(name)) {
        if (bySeries.size >= MAX_SERIES) continue;
        bySeries.set(name, categories.map(() => null));
      }
      bySeries.get(name)![i] = toNumber(r[2] ?? null);
    }
    series = [...bySeries.entries()].map(([name, data]) => ({ name, data }));
  } else {
    series = spec.y.map((y, yi) => {
      const data: (number | null)[] = categories.map(() => null);
      for (const r of grouped.rows) {
        const i = index.get(String(r[0] ?? "(空)"));
        if (i !== undefined) data[i] = toNumber(r[1 + yi] ?? null);
      }
      return { name: labelOf(y), data };
    });
  }
  if (spec.type === "pie") series = series.slice(0, 1);

  return {
    type: spec.type,
    title: spec.title,
    xName: table.columns[xc]!,
    yName,
    categories,
    series,
    note: omitted ? `另有 ${omitted} 个分类未显示` : undefined,
  };
}

function labelOf(y: { column?: string; fn: string }) {
  const fn = { sum: "合计", avg: "平均", count: "计数", min: "最小", max: "最大" }[y.fn] ?? y.fn;
  return y.column ? `${y.column}（${fn}）` : fn;
}

function cmp(a: Cell, b: Cell) {
  const na = toNumber(a);
  const nb = toNumber(b);
  if (na !== null && nb !== null) return na - nb;
  return compareText(String(a ?? ""), String(b ?? ""));
}

/** Chart -> markdown table of its data (for reports and the model). */
export function chartToTable(chart: ChartData): { columns: string[]; rows: Cell[][] } {
  if (chart.type === "scatter") {
    const pts = (chart.series[0]?.data ?? []) as [number, number][];
    return { columns: [chart.xName, chart.yName], rows: pts.slice(0, 50) };
  }
  return {
    columns: [chart.xName, ...chart.series.map((s) => s.name)],
    rows: (chart.categories ?? []).map((c, i) => [c, ...chart.series.map((s) => (s.data[i] as number | null) ?? null)]),
  };
}
