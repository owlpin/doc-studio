import { AlertCircle, Loader2 } from "lucide-react";
import { lazy, Suspense, useCallback, useEffect, useMemo, useRef, useState } from "react";
import { cn } from "@/lib/utils";
import { bridge, type CompareSpec, type DocCompare, type ExcelCompare, type WordCompare } from "@/lib/bridge";
import { CompareSheetTabs } from "./CompareSheetTabs";
import { DiffToolbar } from "./DiffToolbar";

const WordSideBySide = lazy(() => import("./WordSideBySide"));
const SheetSideBySide = lazy(() => import("./SheetSideBySide"));
const SheetChangeList = lazy(() => import("./SheetChangeList"));

const VIEW_KEY = "doc-studio.sheetDiffView";
type SheetView = "split" | "list";
function readView(): SheetView {
  try {
    return localStorage.getItem(VIEW_KEY) === "list" ? "list" : "split";
  } catch {
    return "split";
  }
}

/** Side-by-side comparison with change navigation; refreshes when either document or its draft changes. */
export default function CompareView({
  spec,
  labels,
  onInline,
  onClose,
}: {
  spec: CompareSpec;
  labels: [string, string];
  onInline?: () => void;
  onClose?: () => void;
}) {
  const [data, setData] = useState<DocCompare | null>(null);
  const [error, setError] = useState<string | null>(null);
  const [loading, setLoading] = useState(false);
  const [sheet, setSheet] = useState<string | undefined>();
  const [index, setIndex] = useState(-1);
  const [focus, setFocus] = useState<[number, number] | null>(null);
  const seq = useRef(0);
  const specKey = JSON.stringify(spec);
  const [maximized, setMaximized] = useState(false);
  const [view, setViewState] = useState<SheetView>(readView);
  const setView = useCallback((v: SheetView) => {
    setViewState(v);
    try {
      localStorage.setItem(VIEW_KEY, v);
    } catch {
      // per-viewer convenience only
    }
  }, []);
  const [jump, setJump] = useState<{ y: number; x?: number; n: number } | null>(null);
  // Stable so the (memoized, possibly long) change list doesn't re-render with this view.
  const pickChange = useCallback(
    (y: number, x?: number) => {
      setView("split");
      setJump((j) => ({ y, x, n: (j?.n ?? 0) + 1 }));
    },
    [setView],
  );

  useEffect(() => {
    if (!maximized) return;
    const onKey = (e: KeyboardEvent) => {
      // Esc that closes something else (a menu, a dialog, a text field's state) isn't for us.
      if (e.key !== "Escape" || e.defaultPrevented || typing(e) || openLayer()) return;
      setMaximized(false);
    };
    window.addEventListener("keydown", onKey);
    return () => window.removeEventListener("keydown", onKey);
  }, [maximized]);

  useEffect(() => {
    setSheet(undefined);
    setData(null);
    setJump(null);
  }, [specKey]);
  const pickSheet = useCallback((id: string) => {
    setSheet(id);
    setJump(null);
  }, []);

  const load = useCallback(async () => {
    if (!bridge) return;
    const n = ++seq.current;
    setLoading(true);
    try {
      const d = await bridge.compare(JSON.parse(specKey) as CompareSpec, sheet);
      if (n !== seq.current) return;
      setData(d);
      setError(null);
    } catch (e) {
      if (n === seq.current) setError((e as Error).message.replace(/^Error invoking remote method '[^']+': (Error: )?/, ""));
    } finally {
      if (n === seq.current) setLoading(false);
    }
  }, [specKey, sheet]);

  useEffect(() => void load(), [load]);
  const ids = spec.kind === "draft" ? [spec.docId] : [spec.leftId, spec.rightId];
  const idKey = ids.join(",");
  useEffect(() => bridge?.drafts.onChanged((id) => idKey.split(",").includes(id) && void load()), [idKey, load]);
  useEffect(() => bridge?.onExternalImported((e) => idKey.split(",").includes(e.docId) && void load()), [idKey, load]);

  const hunks = data ? (data.kind === "word" ? data.hunks : data.align.hunks) : [];
  // Start over when the set of changes changes (new content or another sheet). A cheap
  // fingerprint: serializing every hunk on each render is slow with tens of thousands of them.
  const hunkKey = `${data?.kind === "excel" ? data.sheetId : ""}|${hunks.length}|${hunks[0] ?? ""}|${hunks.at(-1) ?? ""}`;
  useEffect(() => {
    setIndex(-1);
    setFocus(null);
  }, [hunkKey]);

  const go = useCallback(
    (i: number) => {
      if (!hunks.length) return;
      const k = ((i % hunks.length) + hunks.length) % hunks.length;
      setIndex(k);
      setFocus((f) => [k, (f?.[1] ?? 0) + 1]);
    },
    // eslint-disable-next-line react-hooks/exhaustive-deps
    [hunkKey],
  );
  const next = useCallback(() => go(index + 1), [go, index]);
  const prev = useCallback(() => go(index < 0 ? -1 : index - 1), [go, index]);

  useEffect(() => {
    const onKey = (e: KeyboardEvent) => {
      if (!e.altKey || e.metaKey || e.ctrlKey || (e.key !== "ArrowDown" && e.key !== "ArrowUp")) return;
      // ⌥↑/↓ moves the caret by paragraph in text fields (the chat box…): leave it to them.
      if (e.defaultPrevented || typing(e)) return;
      e.preventDefault();
      if (e.key === "ArrowDown") next();
      else prev();
    };
    window.addEventListener("keydown", onKey);
    return () => window.removeEventListener("keydown", onKey);
  }, [next, prev]);

  // A stable tuple: the list scrolls to it whenever it changes, so it must change only on a jump.
  const focusedHunk = focus && data?.kind === "excel" ? data.align.hunks[focus[0]] : undefined;
  const f0 = focusedHunk?.[0];
  const f1 = focusedHunk?.[1];
  const fseq = focus?.[1];
  const listFocus = useMemo<[number, number, number] | null>(
    () => (f0 !== undefined && f1 !== undefined && fseq !== undefined ? [f0, f1, fseq] : null),
    [f0, f1, fseq],
  );

  if (error)
    return (
      <div className="m-4 flex items-start gap-2 rounded-md border border-destructive/40 p-3 text-sm text-destructive">
        <AlertCircle className="mt-0.5 size-4 shrink-0" /> {error}
      </div>
    );
  if (!data)
    return (
      <div className="flex flex-1 items-center justify-center text-sm text-muted-foreground">
        <Loader2 className="mr-2 size-4 animate-spin" /> 正在比较…
      </div>
    );

  const list = data.kind === "excel" && view === "list";
  const body = (
    <div className={cn("flex min-h-0 flex-1 flex-col", maximized && "fixed inset-x-0 top-11 bottom-0 z-40 bg-background shadow-2xl")}>
      <DiffToolbar
        stats={data.kind === "word" ? wordStats(data) : sheetStats(data)}
        note={
          data.kind === "excel" && data.align.approximate
            ? "数据量大，按行号对齐"
            : data.kind === "word" && data.approximate
              ? "文档较长，按近似方式对齐"
              : loading
                ? "更新中…"
                : undefined
        }
        index={index}
        total={hunks.length}
        onPrev={prev}
        onNext={next}
        onInline={onInline}
        onClose={onClose}
        maximized={maximized}
        onToggleMax={() => setMaximized((m) => !m)}
        extra={
          data.kind === "excel" && (
            <div className="flex shrink-0 rounded-md border p-0.5">
              {(
                [
                  ["split", "并排"],
                  ["list", "清单"],
                ] as const
              ).map(([v, label]) => (
                <button
                  key={v}
                  type="button"
                  onClick={() => setView(v)}
                  className={cn("rounded px-2 py-0.5", view === v ? "bg-background font-medium text-foreground shadow-xs" : "text-muted-foreground hover:text-foreground")}
                >
                  {label}
                </button>
              ))}
            </div>
          )
        }
      />
      <Suspense fallback={null}>
        {data.kind === "word" ? (
          <WordSideBySide data={data} labels={labels} focus={focus} onFocusHunk={go} />
        ) : list ? (
          <>
            <SheetChangeList
              changes={data.changes}
              focus={listFocus}
              onPick={pickChange}
            />
            <CompareSheetTabs sheets={data.sheets} active={data.sheetId} onSelect={pickSheet} />
          </>
        ) : (
          // One instance per sheet: its row caches must not show another sheet's rows meanwhile.
          <SheetSideBySide key={data.sheetId} data={data} labels={labels} focus={focus} jump={jump} onJumped={() => setJump(null)} onSheet={pickSheet} />
        )}
      </Suspense>
    </div>
  );
  // Maximized: the same element, fixed over the whole window below the title bar (the panel
  // layout stays as it was). Only classes change, so nothing remounts: scroll, selection,
  // column widths and loaded rows survive.
  return body;
}

function wordStats(d: WordCompare): string[] {
  const s = d.stats;
  return [
    s.rewritten && `改写 ${s.rewritten} 处`,
    s.inserted && `新增 ${s.inserted} 段`,
    s.deleted && `删除 ${s.deleted} 段`,
    s.moved && `移动 ${s.moved} 段`,
    s.formatted && `格式 ${s.formatted} 处`,
  ].filter((x): x is string => Boolean(x));
}

function sheetStats(d: ExcelCompare): string[] {
  const s = d.align.stats;
  return [
    s.changed && `修改 ${s.changed.toLocaleString()} 个单元格`,
    s.addedRows && `新增 ${s.addedRows} 行`,
    s.removedRows && `删除 ${s.removedRows} 行`,
    s.addedCols && `新增 ${s.addedCols} 列`,
    s.removedCols && `删除 ${s.removedCols} 列`,
  ].filter((x): x is string => Boolean(x));
}

/** The key event comes from a text field (input, textarea, contenteditable). */
function typing(e: KeyboardEvent): boolean {
  const el = e.target as HTMLElement | null;
  return Boolean(el && (el.tagName === "INPUT" || el.tagName === "TEXTAREA" || el.isContentEditable));
}

/** A menu, popover or dialog is open (it handles Esc itself). */
function openLayer(): boolean {
  return Boolean(document.querySelector("[data-radix-popper-content-wrapper], [role='dialog'], [role='menu']"));
}
