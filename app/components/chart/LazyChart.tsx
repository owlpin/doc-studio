import { lazy, Suspense } from "react";
import type { ChartData } from "../../../agent/lib/chart-spec";

const ChartView = lazy(() => import("./ChartView"));

export function LazyChart(props: { chart: ChartData; height?: number }) {
  return (
    <Suspense fallback={<div style={{ height: props.height ?? 300 }} className="animate-pulse rounded-md bg-muted/40" />}>
      <ChartView {...props} />
    </Suspense>
  );
}
