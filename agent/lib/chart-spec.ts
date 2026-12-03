/** Chart payload produced by excel_chart / report_generate and rendered by the UI (ECharts). */
export type ChartType = "bar" | "line" | "area" | "pie" | "scatter";

export type ChartData = {
  type: ChartType;
  title: string;
  xName: string;
  yName: string;
  /** Category axis labels (absent for scatter). */
  categories?: string[];
  series: { name: string; data: (number | null)[] | [number, number][] }[];
  note?: string;
};

const CHART_TYPES: ChartType[] = ["bar", "line", "area", "pie", "scatter"];

/**
 * Whether `x` can be drawn as a chart. Charts also arrive as JSON inside messages and report files
 * (a ```chart block), where anything can be written: one of another shape must not reach the renderer.
 */
export function isChartData(x: unknown): x is ChartData {
  if (!x || typeof x !== "object") return false;
  const c = x as Record<string, unknown>;
  const text = (v: unknown) => v === undefined || v === null || typeof v === "string";
  const point = (v: unknown) =>
    v === null || typeof v === "number" || (Array.isArray(v) && v.length === 2 && v.every((n) => typeof n === "number"));
  return (
    CHART_TYPES.includes(c.type as ChartType) &&
    text(c.title) &&
    text(c.xName) &&
    text(c.yName) &&
    text(c.note) &&
    (c.categories === undefined || (Array.isArray(c.categories) && c.categories.every((v) => typeof v === "string" || typeof v === "number"))) &&
    Array.isArray(c.series) &&
    c.series.every((s: unknown) => {
      if (!s || typeof s !== "object") return false;
      const { name, data } = s as Record<string, unknown>;
      return text(name) && Array.isArray(data) && data.every(point);
    })
  );
}
