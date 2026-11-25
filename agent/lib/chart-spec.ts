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
