import { lazy, Suspense } from "react";
import { type ChartData, isChartData } from "../../../agent/lib/chart-spec";
import { ErrorBoundary } from "@/components/ErrorBoundary";

const ChartView = lazy(() => import("./ChartView"));

/** Shown in place of a chart that can't be drawn (the print view counts it as done). */
function Unavailable({ height }: { height: number }) {
  return (
    <div data-chart-ready="" style={{ minHeight: Math.min(height, 80) }} className="flex items-center justify-center rounded-md bg-muted/40 text-xs text-muted-foreground">
      图表数据有误，无法显示
    </div>
  );
}

export function LazyChart(props: { chart: ChartData; height?: number }) {
  const height = props.height ?? 300;
  // Charts come from tool outputs and stored conversations: never let a bad one take the window down.
  if (!isChartData(props.chart)) return <Unavailable height={height} />;
  return (
    <ErrorBoundary fallback={<Unavailable height={height} />} resetKey={props.chart}>
      <Suspense fallback={<div style={{ height }} className="animate-pulse rounded-md bg-muted/40" />}>
        <ChartView {...props} />
      </Suspense>
    </ErrorBoundary>
  );
}
