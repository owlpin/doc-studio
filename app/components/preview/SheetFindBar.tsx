/** 查找和替换 over the sheet's values: next / previous match, replace one, replace all. */
import { ChevronDown, ChevronUp, X } from "lucide-react";
import { useEffect, useRef, useState } from "react";
import { bridge } from "@/lib/bridge";
import { cn } from "@/lib/utils";

export type ReplaceRequest = { find: string; with: string; matchCase: boolean; whole: boolean; cells?: { r: number; c: number }[] };

export function SheetFindBar({
  docId,
  sheet,
  rev,
  editable,
  active,
  replaceMode,
  onGo,
  onReplace,
  onClose,
}: {
  docId: string;
  sheet: string;
  /** Content version: the search runs again when it changes (after a replace, an AI edit…). */
  rev: string;
  editable: boolean;
  /** The active cell: the first match after it is the first gone to. */
  active?: { r: number; c: number };
  replaceMode: boolean;
  onGo: (r: number, c: number) => void;
  onReplace: (req: ReplaceRequest, label: string) => void;
  onClose: () => void;
}) {
  const [query, setQuery] = useState("");
  const [by, setBy] = useState("");
  const [showReplace, setShowReplace] = useState(replaceMode);
  const [matchCase, setMatchCase] = useState(false);
  const [whole, setWhole] = useState(false);
  const [found, setFound] = useState<{ hits: [number, number][]; total: number } | null>(null);
  const [at, setAt] = useState(-1);
  /** The match at `at` was gone to (else the next Enter goes to it rather than past it). */
  const [visited, setVisited] = useState(false);
  const input = useRef<HTMLInputElement>(null);
  useEffect(() => setShowReplace((x) => x || replaceMode), [replaceMode]);
  useEffect(() => input.current?.select(), []);

  // Search (debounced while typing); again when the content changes.
  const afterReplace = useRef(false);
  const onGoRef = useRef(onGo);
  onGoRef.current = onGo;
  const activeRef = useRef(active);
  activeRef.current = active;
  useEffect(() => {
    if (!query) {
      setFound(null);
      setAt(-1);
      return;
    }
    let stale = false;
    const t = setTimeout(async () => {
      const res = await bridge!.find(docId, sheet, query, { matchCase, whole }).catch(() => null);
      if (stale || !res) return;
      setFound(res);
      // Keep the place: the first match at or after the active cell.
      const a = activeRef.current;
      const i = a ? res.hits.findIndex(([r, c]) => r > a.r || (r === a.r && c >= a.c)) : 0;
      const next = res.hits.length ? Math.max(0, i) : -1;
      setAt(next);
      setVisited(false);
      // Just replaced one: on to the next match.
      if (afterReplace.current && next >= 0) {
        setVisited(true);
        onGoRef.current(res.hits[next]![0], res.hits[next]![1]);
      }
      afterReplace.current = false;
    }, 200);
    return () => {
      stale = true;
      clearTimeout(t);
    };
  }, [docId, sheet, rev, query, matchCase, whole]);

  const go = (i: number) => {
    const hits = found?.hits ?? [];
    if (!hits.length) return;
    const next = ((i % hits.length) + hits.length) % hits.length;
    setAt(next);
    setVisited(true);
    onGo(hits[next]![0], hits[next]![1]);
  };

  const replaceOne = () => {
    const hit = found?.hits[at];
    if (!hit || !editable) return;
    afterReplace.current = true;
    onReplace({ find: query, with: by, matchCase, whole, cells: [{ r: hit[0], c: hit[1] }] }, `替换「${query}」为「${by}」`);
  };
  const replaceAll = () => {
    if (!found?.total || !editable) return;
    onReplace({ find: query, with: by, matchCase, whole }, `全部替换「${query}」为「${by}」（${found.total} 处）`);
  };

  const count = !query ? "" : !found ? "…" : found.total === 0 ? "无结果" : `${at + 1} / ${found.total}${found.total > found.hits.length ? "+" : ""}`;
  const toggle = (on: boolean) => cn("rounded px-1.5 py-0.5 text-xs hover:bg-accent", on && "bg-accent text-foreground");
  const field = "h-6 w-48 rounded border bg-background px-2 text-xs outline-none focus:border-ring";

  return (
    <div
      className="flex shrink-0 flex-col gap-1 border-b bg-muted/30 px-2 py-1.5 text-muted-foreground"
      onKeyDown={(e) => {
        if (e.key === "Escape") {
          e.preventDefault();
          onClose();
        }
      }}
    >
      <div className="flex items-center gap-1.5">
        {editable && (
          <button type="button" title={showReplace ? "收起替换" : "替换"} className="rounded p-0.5 hover:bg-accent" onClick={() => setShowReplace((x) => !x)}>
            {showReplace ? <ChevronUp className="size-3.5" /> : <ChevronDown className="size-3.5" />}
          </button>
        )}
        <input
          ref={input}
          autoFocus
          className={field}
          placeholder="查找"
          value={query}
          onChange={(e) => setQuery(e.target.value)}
          onKeyDown={(e) => {
            if (e.key === "Enter" && !e.nativeEvent.isComposing) {
              e.preventDefault();
              // The first Enter goes to the match shown in the count, the next ones on from it.
              go(!visited ? at : e.shiftKey ? at - 1 : at + 1);
            }
          }}
        />
        <span className="w-16 shrink-0 text-xs tabular-nums">{count}</span>
        <button type="button" title="上一个（⇧回车）" className="rounded p-0.5 hover:bg-accent disabled:opacity-40" disabled={!found?.hits.length} onClick={() => go(at - 1)}>
          <ChevronUp className="size-3.5" />
        </button>
        <button type="button" title="下一个（回车）" className="rounded p-0.5 hover:bg-accent disabled:opacity-40" disabled={!found?.hits.length} onClick={() => go(at + 1)}>
          <ChevronDown className="size-3.5" />
        </button>
        <button type="button" title="区分大小写" className={toggle(matchCase)} onClick={() => setMatchCase((x) => !x)}>
          Aa
        </button>
        <button type="button" title="单元格完全匹配" className={toggle(whole)} onClick={() => setWhole((x) => !x)}>
          整格
        </button>
        <button type="button" title="关闭（Esc）" className="ml-auto rounded p-0.5 hover:bg-accent" onClick={onClose}>
          <X className="size-3.5" />
        </button>
      </div>
      {showReplace && editable && (
        <div className="flex items-center gap-1.5 pl-5">
          <input
            className={field}
            placeholder="替换为"
            value={by}
            onChange={(e) => setBy(e.target.value)}
            onKeyDown={(e) => {
              if (e.key === "Enter" && !e.nativeEvent.isComposing) {
                e.preventDefault();
                replaceOne();
              }
            }}
          />
          <button type="button" className="rounded px-2 py-0.5 text-xs hover:bg-accent disabled:opacity-40" disabled={at < 0} onClick={replaceOne}>
            替换
          </button>
          <button type="button" className="rounded px-2 py-0.5 text-xs hover:bg-accent disabled:opacity-40" disabled={!found?.total} onClick={replaceAll}>
            全部替换
          </button>
          <span className="text-xs">公式单元格不会被替换</span>
        </div>
      )}
    </div>
  );
}
