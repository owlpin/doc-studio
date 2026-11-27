import DOMPurify from "dompurify";
import { marked } from "marked";
import { useMemo, useRef } from "react";
import type { ChartData } from "../../agent/lib/chart-spec";
import { LazyChart } from "@/components/chart/LazyChart";
import { cn } from "@/lib/utils";

// Links open in the system browser (main process denies in-app navigation).
DOMPurify.addHook("afterSanitizeAttributes", (node) => {
  if (node.tagName === "A") {
    node.setAttribute("target", "_blank");
    node.setAttribute("rel", "noopener noreferrer");
  }
});

type Segment = { kind: "md"; html: string } | { kind: "chart"; chart: ChartData } | { kind: "code"; text: string };

/** Markdown with ```chart fenced blocks rendered as charts (used by reports). */
export function Markdown({ text, className }: { text: string; className?: string }) {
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
    const md = (src: string) => seg(`md:${src}`, () => ({ kind: "md", html: render(src) }));
    const out: Segment[] = [];
    const re = /```chart\s*\n([\s\S]*?)```/g;
    let last = 0;
    for (let m = re.exec(text); m; m = re.exec(text)) {
      out.push(md(text.slice(last, m.index)));
      const src = m[1]!;
      out.push(
        seg(`chart:${src}`, () => {
          try {
            return { kind: "chart", chart: JSON.parse(src) as ChartData };
          } catch {
            return { kind: "code", text: src };
          }
        }),
      );
      last = m.index + m[0].length;
    }
    out.push(md(text.slice(last)));
    cache.current = next;
    return out;
  }, [text]);

  return (
    <div className={cn("markdown", className)}>
      {segments.map((s, i) =>
        s.kind === "md" ? (
          <div key={i} dangerouslySetInnerHTML={{ __html: s.html }} />
        ) : s.kind === "chart" ? (
          <div key={i} className="my-3 rounded-lg border bg-card p-3">
            <LazyChart chart={s.chart} />
          </div>
        ) : (
          <pre key={i}>{s.text}</pre>
        ),
      )}
    </div>
  );
}

function render(md: string): string {
  if (!md.trim()) return "";
  return DOMPurify.sanitize(marked.parse(md, { gfm: true, breaks: true }) as string);
}
