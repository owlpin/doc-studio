import { type KeyboardEvent, type MouseEvent, useMemo, useRef } from "react";
import { type ChartData, isChartData } from "../../agent/lib/chart-spec";
import { LazyChart } from "@/components/chart/LazyChart";
import { type CellRef, markCellRefs, parseCellRef } from "@/lib/cell-ref";
import { renderMarkdown } from "@/lib/sanitize-markdown";
import { cn } from "@/lib/utils";

type Segment = { kind: "md"; html: string } | { kind: "chart"; chart: ChartData } | { kind: "code"; text: string };

/**
 * Markdown with ```chart fenced blocks rendered as charts (used by reports). With `onCellRef`, cell
 * references in `code` spans (`销售!D2:D200`) become links to that range.
 */
export function Markdown({ text, className, onCellRef }: { text: string; className?: string; onCellRef?: (ref: CellRef) => void }) {
  const linkRefs = Boolean(onCellRef);
  // Segments by their source text, kept between renders: while a message streams, only its last
  // segment changes, so earlier markdown isn't re-parsed and a chart keeps the same object (its
  // echarts instance isn't torn down and rebuilt on every token).
  const cache = useRef(new Map<string, Segment>());
  const segments = useMemo<Segment[]>(() => {
    const prev = cache.current;
    const next = new Map<string, Segment>();
    const seg = (key: string, make: () => Segment) => {
      const s = next.get(key) ?? prev.get(key) ?? make();
      next.set(key, s);
      return s;
    };
    const md = (src: string) =>
      seg(`md:${linkRefs}:${src}`, () => ({ kind: "md", html: linkRefs ? markCellRefs(renderMarkdown(src)) : renderMarkdown(src) }));
    const out: Segment[] = [];
    const re = /```chart\s*\n([\s\S]*?)```/g;
    let last = 0;
    for (let m = re.exec(text); m; m = re.exec(text)) {
      out.push(md(text.slice(last, m.index)));
      const src = m[1]!;
      out.push(
        seg(`chart:${src}`, () => {
          // Anything can be written in the block: only a chart of the right shape is drawn.
          try {
            const chart: unknown = JSON.parse(src);
            if (isChartData(chart)) return { kind: "chart", chart };
          } catch {
            // Not JSON (or still streaming): shown as text.
          }
          return { kind: "code", text: src };
        }),
      );
      last = m.index + m[0].length;
    }
    out.push(md(text.slice(last)));
    cache.current = next;
    return out;
  }, [text, linkRefs]);

  const go = (e: MouseEvent | KeyboardEvent) => {
    const el = (e.target as HTMLElement).closest?.("code.cell-ref");
    const ref = el && parseCellRef(el.textContent ?? "");
    if (!ref || !onCellRef) return;
    e.preventDefault();
    onCellRef(ref);
  };

  return (
    <div
      className={cn("markdown", className)}
      onClick={onCellRef ? go : undefined}
      onKeyDown={onCellRef ? (e) => (e.key === "Enter" || e.key === " ") && go(e) : undefined}
    >
      {segments.map((s, i) =>
        s.kind === "md" ? (
          <div key={i} dangerouslySetInnerHTML={{ __html: s.html }} />
        ) : s.kind === "chart" ? (
          <div key={i} className="my-3 rounded-lg border bg-card p-3">
            <LazyChart chart={s.chart} />
          </div>
        ) : (
          // The print view waits for every chart block: one shown as text is ready as it is.
          <pre key={i} data-chart-ready="">
            {s.text}
          </pre>
        ),
      )}
    </div>
  );
}
