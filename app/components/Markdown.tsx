import DOMPurify from "dompurify";
import { marked } from "marked";
import { useMemo } from "react";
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
  const segments = useMemo<Segment[]>(() => {
    const out: Segment[] = [];
    const re = /```chart\s*\n([\s\S]*?)```/g;
    let last = 0;
    for (let m = re.exec(text); m; m = re.exec(text)) {
      out.push({ kind: "md", html: render(text.slice(last, m.index)) });
      try {
        out.push({ kind: "chart", chart: JSON.parse(m[1]!) as ChartData });
      } catch {
        out.push({ kind: "code", text: m[1]! });
      }
      last = m.index + m[0].length;
    }
    out.push({ kind: "md", html: render(text.slice(last)) });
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
