import type { EChartsOption } from "echarts";
import type { ChartData } from "./chart-spec";

/** ECharts option for a chart: shared by the chat/preview (canvas) and the images written into Word reports (SVG). */
export function chartOption(chart: ChartData): EChartsOption {
  const multi = chart.series.length > 1;
  const base: EChartsOption = {
    backgroundColor: "transparent",
    title: { text: chart.title, left: "center", textStyle: { fontSize: 13, fontWeight: 600 } },
    tooltip: { trigger: chart.type === "pie" || chart.type === "scatter" ? "item" : "axis" },
    grid: { left: 12, right: 16, top: 44, bottom: multi ? 40 : 12, containLabel: true },
  };
  if (multi || chart.type === "pie") base.legend = { bottom: 0, type: "scroll" };

  if (chart.type === "pie") {
    const s = chart.series[0];
    return {
      ...base,
      series: [
        {
          type: "pie",
          radius: ["35%", "62%"],
          center: ["50%", "52%"],
          name: s?.name,
          data: (chart.categories ?? []).map((name, i) => ({ name, value: (s?.data[i] as number | null) ?? 0 })),
        },
      ],
    };
  }
  if (chart.type === "scatter") {
    return {
      ...base,
      xAxis: { type: "value", name: chart.xName, scale: true },
      yAxis: { type: "value", name: chart.yName, scale: true },
      series: chart.series.map((s) => ({ type: "scatter", name: s.name, data: s.data as [number, number][], symbolSize: 6 })),
    };
  }
  const cats = chart.categories ?? [];
  return {
    ...base,
    xAxis: { type: "category", data: cats, axisLabel: { rotate: cats.length > 8 ? 30 : 0, hideOverlap: true } },
    yAxis: { type: "value" },
    series: chart.series.map((s) => ({
      type: chart.type === "bar" ? "bar" : "line",
      name: s.name,
      data: s.data as (number | null)[],
      ...(chart.type === "area" ? { areaStyle: { opacity: 0.25 } } : {}),
      ...(chart.type !== "bar" ? { showSymbol: cats.length <= 31 } : {}),
    })),
  };
}
