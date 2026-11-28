import * as echarts from "echarts";
import { useEffect, useRef } from "react";
import { chartOption } from "../../../agent/lib/chart-option";
import type { ChartData } from "../../../agent/lib/chart-spec";
import { useIsDark } from "@/lib/useIsDark";

export default function ChartView({ chart, height = 300 }: { chart: ChartData; height?: number }) {
  const el = useRef<HTMLDivElement>(null);
  const dark = useIsDark();

  useEffect(() => {
    if (!el.current) return;
    const inst = echarts.init(el.current, dark ? "dark" : undefined, { renderer: "canvas" });
    // Print view (PDF export): draw at once and flag it, so the page is printed with charts complete.
    const printing = document.documentElement.dataset.print === "1";
    if (printing) inst.on("finished", () => el.current?.setAttribute("data-chart-ready", ""));
    inst.setOption(printing ? { ...chartOption(chart), animation: false } : chartOption(chart));
    const ro = new ResizeObserver(() => inst.resize());
    ro.observe(el.current);
    return () => {
      ro.disconnect();
      inst.dispose();
    };
  }, [chart, dark]);

  return (
    <div>
      <div ref={el} style={{ height }} className="w-full" />
      {chart.note && <p className="mt-1 text-center text-xs text-muted-foreground">{chart.note}</p>}
    </div>
  );
}
