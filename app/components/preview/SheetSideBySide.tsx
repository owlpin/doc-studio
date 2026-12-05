import "@glideapps/glide-data-grid/dist/index.css";
import { CompactSelection, DataEditor, GridCellKind, type GridCell, type GridColumn, type GridSelection, type Item, type Theme } from "@glideapps/glide-data-grid";
import { useCallback, useEffect, useMemo, useRef, useState } from "react";
import { bridge, type ExcelCompare } from "@/lib/bridge";
import { useIsDark } from "@/lib/useIsDark";
import { cn } from "@/lib/utils";
import { CompareSheetTabs } from "./CompareSheetTabs";
import { colLetter } from "./rangeLabel";
import { hexOf, CHUNK, darkTheme, formatValue, lightTheme, showOld, useRowStore } from "./sheetShared";
import { displayFormula } from "../../../agent/lib/formats/excel/array-formula";

type Side = "left" | "right";
const ROW_H = 34;

function colors(dark: boolean) {
  return {
    removed: dark ? "rgba(239, 68, 68, 0.20)" : "rgba(239, 68, 68, 0.12)",
    removedStrong: dark ? "rgba(239, 68, 68, 0.34)" : "rgba(239, 68, 68, 0.24)",
    added: dark ? "rgba(34, 197, 94, 0.20)" : "rgba(34, 197, 94, 0.14)",
    addedStrong: dark ? "rgba(34, 197, 94, 0.34)" : "rgba(34, 197, 94, 0.28)",
    filler: dark ? "#232323" : "#efeff1",
    marker: dark ? "#1f1f1f" : "#f7f7f8",
    muted: "#8a8a8a",
  };
}

/**
 * Excel comparison: two read-only grids over the same display rows/columns (aligned by the
 * worker), original on the left and changed on the right, scrolled and selected together.
 */
export default function SheetSideBySide({
  data,
  labels,
  focus,
  jump,
  onJumped,
  onSheet,
}: {
  data: ExcelCompare;
  labels: [string, string];
  /** The change to bring into view: [hunk index, request sequence]. */
  focus: [number, number] | null;
  /** A cell to show and select (display coordinates; from the change list). */
  jump?: { y: number; x?: number; n: number } | null;
  /** The jump was applied (so it isn't replayed when the grid mounts again). */
  onJumped?: () => void;
  /** Switch sheet by tab id. */
  onSheet: (id: string) => void;
}) {
  const dark = useIsDark();
  const pal = colors(dark);
  const { align } = data;
  const displayRows = align.leftRows.length;
  const displayCols = align.leftCols.length;

  const changed = useMemo(() => new Set(align.changed.map(([y, x]) => y * 65536 + x)), [align]);

  // Both grids share column widths so their horizontal scroll positions line up exactly.
  const [widths, setWidths] = useState<Record<string, number>>({});
  const columns = useMemo<GridColumn[]>(() => {
    const marker = Math.max(44, String(Math.max(data.left?.rowCount ?? 0, data.right?.rowCount ?? 0)).length * 9 + 18);
    return [
      { id: "#", title: "", width: marker },
      ...Array.from({ length: Math.max(displayCols, 1) }, (_, i) => ({ id: String(i), title: "", width: widths[String(i)] ?? 120 })),
    ];
  }, [displayCols, data.left?.rowCount, data.right?.rowCount, widths]);

  const [selection, setSelection] = useState<GridSelection>({ columns: CompactSelection.empty(), rows: CompactSelection.empty() });
  useEffect(() => setSelection({ columns: CompactSelection.empty(), rows: CompactSelection.empty() }), [data.sheetId]);

  const boxes = { left: useRef<HTMLDivElement>(null), right: useRef<HTMLDivElement>(null) };
  const scroller = (side: Side) => boxes[side].current?.querySelector<HTMLElement>(".dvn-scroller") ?? null;

  // Keep both grids at the same scroll position.
  useEffect(() => {
    let raf = 0;
    let cleanup: (() => void) | undefined;
    const attach = () => {
      const a = scroller("left");
      const b = scroller("right");
      if (!a || !b) {
        raf = requestAnimationFrame(attach);
        return;
      }
      // The grid the user is scrolling leads; the other follows once per frame. A follower's own
      // scroll events are echoes of our writes (scrollTop can differ by a fraction on HiDPI
      // screens), so they are ignored instead of being written back, which would ping-pong.
      let leader: HTMLElement | null = null;
      let release = 0;
      let frame = 0;
      const sync = () => {
        frame = 0;
        if (!leader) return;
        const to = leader === a ? b : a;
        if (Math.abs(to.scrollTop - leader.scrollTop) >= 1) to.scrollTop = leader.scrollTop;
        if (Math.abs(to.scrollLeft - leader.scrollLeft) >= 1) to.scrollLeft = leader.scrollLeft;
      };
      const onScroll = (el: HTMLElement) => () => {
        if (leader && leader !== el) return;
        leader = el;
        clearTimeout(release);
        release = window.setTimeout(() => (leader = null), 120);
        if (!frame) frame = requestAnimationFrame(sync);
      };
      const sa = onScroll(a);
      const sb = onScroll(b);
      a.addEventListener("scroll", sa, { passive: true });
      b.addEventListener("scroll", sb, { passive: true });
      cleanup = () => {
        a.removeEventListener("scroll", sa);
        b.removeEventListener("scroll", sb);
        cancelAnimationFrame(frame);
        clearTimeout(release);
      };
    };
    attach();
    return () => {
      cancelAnimationFrame(raf);
      cleanup?.();
    };
    // re-attach when a grid is replaced (sheet switch, one side appearing)
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [data.sheetId, Boolean(data.left), Boolean(data.right)]);

  const hunk = focus ? align.hunks[focus[0]] : undefined;
  useEffect(() => {
    if (!hunk) return;
    const el = scroller("right") ?? scroller("left");
    if (!el) return;
    // Also bring the change's first changed column into view: in a narrow pane it can be off to the right.
    let col = -1;
    let row = -1;
    for (const [y, x] of align.changed)
      if (y >= hunk[0] && y <= hunk[1] && (col < 0 || x < col)) {
        col = x;
        row = y;
      }
    let left = el.scrollLeft;
    if (col >= 0) {
      const width = (i: number) => ("width" in columns[i]! ? (columns[i] as { width: number }).width : 120);
      let start = 0;
      for (let i = 1; i <= col; i++) start += width(i);
      const w = width(col + 1);
      const end = start + w;
      // The row-number column stays put: the scrollable view is what is right of it.
      const view = el.clientWidth - width(0);
      if (start < el.scrollLeft || end > el.scrollLeft + view) {
        if (w <= view) left = start - (view - w) / 2;
        else {
          // Wider than the pane (history open): show the side the value is drawn on (numbers on the right).
          const r = align.rightRows[row]!;
          const c = align.rightCols[col]!;
          const info = r >= 0 && c >= 0 ? right.store.cell(r, c) : null;
          const v = info?.loaded ? info.v : null;
          left = typeof v === "number" ? end - view : start;
        }
        left = Math.max(0, left);
      }
    }
    el.scrollTo({ top: Math.max(0, hunk[0] * ROW_H - el.clientHeight / 3), left, behavior: "smooth" });
    // focus[1] re-runs this for a repeated jump to the same change
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [hunk, focus?.[1]]);

  useEffect(() => {
    if (!jump) return;
    let raf = 0;
    const go = () => {
      const el = scroller("right") ?? scroller("left");
      if (!el) return void (raf = requestAnimationFrame(go));
      el.scrollTo({ top: Math.max(0, jump.y * ROW_H - el.clientHeight / 3) });
      if (jump.x !== undefined) {
        const col = jump.x + 1;
        const width = (i: number) => ("width" in columns[i]! ? (columns[i] as { width: number }).width : 120);
        let left = 0;
        for (let i = 1; i < col; i++) left += width(i);
        el.scrollLeft = Math.max(0, left - el.clientWidth / 3);
        setSelection({
          columns: CompactSelection.empty(),
          rows: CompactSelection.empty(),
          current: { cell: [col, jump.y], range: { x: col, y: jump.y, width: 1, height: 1 }, rangeStack: [] },
        });
      }
      onJumped?.();
    };
    go();
    return () => cancelAnimationFrame(raf);
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [jump?.n]);

  const left = useSide(data, "left");
  const right = useSide(data, "right");

  // Load the rows in view on both sides.
  const [visible, setVisible] = useState({ y: 0, height: 60 });
  useEffect(() => {
    for (const [ensure, map] of [
      [left.store.ensure, align.leftRows],
      [right.store.ensure, align.rightRows],
    ] as const) {
      let lo = Infinity;
      let hi = -1;
      const end = Math.min(displayRows, visible.y + visible.height + 1);
      for (let y = Math.max(0, visible.y); y < end; y++) {
        const r = map[y]!;
        if (r < 0) continue;
        lo = Math.min(lo, r);
        hi = Math.max(hi, r);
      }
      if (hi >= 0) void ensure(lo - CHUNK / 2, hi + CHUNK / 2);
    }
  }, [visible, left.store.ensure, right.store.ensure, align, displayRows, data.rev.left, data.rev.right]);

  const makeGetCell = (side: Side, s: ReturnType<typeof useSide>) => {
    const rows = side === "left" ? align.leftRows : align.rightRows;
    const cols = side === "left" ? align.leftCols : align.rightCols;
    const otherRows = side === "left" ? align.rightRows : align.leftRows;
    const otherCols = side === "left" ? align.rightCols : align.leftCols;
    const tint = side === "left" ? pal.removed : pal.added;
    const strong = side === "left" ? pal.removedStrong : pal.addedStrong;
    return ([col, y]: Item): GridCell => {
      const r = rows[y] ?? -1;
      if (col === 0) {
        const label = r < 0 ? "" : String(r + 1);
        return {
          kind: GridCellKind.Text,
          data: label,
          displayData: label,
          allowOverlay: false,
          readonly: true,
          contentAlign: "center",
          themeOverride: { bgCell: r < 0 ? pal.filler : otherRows[y]! < 0 ? strong : pal.marker, textDark: pal.muted, baseFontStyle: "11px" },
        };
      }
      const x = col - 1;
      const c = cols[x] ?? -1;
      if (r < 0 || c < 0) return { kind: GridCellKind.Text, data: "", displayData: "", allowOverlay: false, readonly: true, themeOverride: { bgCell: pal.filler } };
      const info = s.store.cell(r, c);
      if (!info.loaded) return { kind: GridCellKind.Loading, allowOverlay: false };
      const { v, f, style } = info;
      const shown = v !== null ? formatValue(v, style?.numFmt ?? undefined) : f ? displayFormula(f) : "";
      const oneSided = otherRows[y]! < 0 || otherCols[x]! < 0;
      const bg = changed.has(y * 65536 + x) ? strong : oneSided ? tint : hexOf(style?.fill) ? `#${style!.fill}` : undefined;
      const theme: Partial<Theme> = {};
      if (bg) theme.bgCell = bg;
      if (hexOf(style?.color)) theme.textDark = `#${style!.color}`;
      else if (f && v === null) theme.textDark = pal.muted;
      if (style?.bold || style?.italic) theme.baseFontStyle = `${style.italic ? "italic " : ""}${style.bold ? "bold " : ""}13px`;
      return {
        kind: GridCellKind.Text,
        data: f ? displayFormula(f) : v === null ? "" : String(v),
        displayData: shown,
        allowOverlay: false,
        readonly: true,
        contentAlign: style?.align && style.align !== "general" ? style.align : typeof v === "number" ? "right" : undefined,
        themeOverride: Object.keys(theme).length ? theme : undefined,
      };
    };
  };
  // tick: re-render when fetched chunks arrive
  // eslint-disable-next-line react-hooks/exhaustive-deps
  const getLeft = useCallback(makeGetCell("left", left), [align, left.store.tick, changed, pal.filler]);
  // eslint-disable-next-line react-hooks/exhaustive-deps
  const getRight = useCallback(makeGetCell("right", right), [align, right.store.tick, changed, pal.filler]);

  // Column headers: each side's own column letters (blank where the column doesn't exist on that side).
  // Stable arrays: a new `columns` prop makes the grid lay itself out again.
  const sideColumns = useMemo(() => {
    const make = (cols: number[]): GridColumn[] =>
      columns.map((col, i) => (i === 0 ? col : { ...col, title: cols[i - 1]! >= 0 ? colLetter(cols[i - 1]!) : "" }));
    return { left: make(align.leftCols), right: make(align.rightCols) };
  }, [columns, align]);

  const onVisible = useCallback(
    (r: { y: number; height: number }) => setVisible((v) => (v.y === r.y && v.height === r.height ? v : { y: r.y, height: r.height })),
    [],
  );
  const onResize = useCallback((col: GridColumn, size: number) => setWidths((w) => ({ ...w, [col.id ?? ""]: size })), []);
  const noDelete = useCallback(() => false, []);

  // Status strip: the active cell on both sides.
  const active = selection.current?.cell;
  const status = useMemo(() => {
    if (!active || active[0] === 0) return null;
    const [col, y] = active;
    const x = col - 1;
    const describe = (side: Side, s: ReturnType<typeof useSide>) => {
      const r = (side === "left" ? align.leftRows : align.rightRows)[y] ?? -1;
      const c = (side === "left" ? align.leftCols : align.rightCols)[x] ?? -1;
      if (r < 0 || c < 0) return { address: "—", text: "（无）" };
      const info = s.store.cell(r, c);
      if (!info.loaded) return { address: `${colLetter(c)}${r + 1}`, text: "加载中…" };
      return { address: `${colLetter(c)}${r + 1}`, text: info.f ? `${displayFormula(info.f)}${info.v !== null ? ` → ${formatValue(info.v)}` : ""}` : showOld(info.v) };
    };
    return { left: describe("left", left), right: describe("right", right), changed: changed.has(y * 65536 + x) };
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [active, align, left.store.tick, right.store.tick, changed]);

  const grid = (side: Side) => {
    const s = side === "left" ? left : right;
    return (
      <div className={cn("flex min-w-0 flex-1 flex-col", side === "left" && "border-r")}>
        <div className="flex h-7 shrink-0 items-center gap-1.5 truncate border-b bg-muted/40 px-3 text-xs text-muted-foreground" title={labels[side === "left" ? 0 : 1]}>
          <span className={cn("inline-block size-2 shrink-0 rounded-full", side === "left" ? "bg-red-500/60" : "bg-green-500/60")} />
          <span className="truncate">{labels[side === "left" ? 0 : 1]}</span>
          {!s.window && <span className="shrink-0 rounded bg-muted px-1">{side === "left" ? "（新增的工作表）" : "（已删除的工作表）"}</span>}
        </div>
        <div ref={boxes[side]} className="relative min-h-0 flex-1">
          <DataEditor
            key={`${data.sheetId}:${side}`}
            columns={sideColumns[side]}
            rows={displayRows}
            getCellContent={side === "left" ? getLeft : getRight}
            // Both grids show the same rows: one of them is enough to drive loading.
            onVisibleRegionChanged={side === "right" || !data.right ? onVisible : undefined}
            rowMarkers="none"
            freezeColumns={1}
            smoothScrollX
            smoothScrollY
            gridSelection={selection}
            onGridSelectionChange={setSelection}
            onPaste={false}
            onDelete={noDelete}
            onColumnResize={onResize}
            theme={dark ? darkTheme : lightTheme}
            width="100%"
            height="100%"
          />
        </div>
      </div>
    );
  };

  return (
    <div className="flex min-h-0 flex-1 flex-col">
      <div className="flex min-h-0 flex-1">
        {grid("left")}
        {grid("right")}
      </div>
      <div className="flex h-7 shrink-0 items-center gap-3 border-t px-3 text-xs text-muted-foreground">
        {status ? (
          <span className={cn("min-w-0 truncate rounded px-1.5", status.changed && "bg-amber-500/15 text-amber-700 dark:text-amber-400")}>
            {status.left.address}：{status.left.text}
            <span className="mx-2">→</span>
            {status.right.address}：{status.right.text}
          </span>
        ) : (
          <span>只读对比 · 左为原始，右为修改后</span>
        )}
      </div>
      <CompareSheetTabs sheets={data.sheets} active={data.sheetId} onSelect={onSheet} />
    </div>
  );
}

/** One side's rows, fetched lazily through the comparison API. */
function useSide(data: ExcelCompare, side: Side) {
  const window = data[side];
  const sideSpec = data.sides[side];
  const name = window?.name ?? "";
  const fetchRows = useCallback((from: number, to: number) => bridge!.compareRows(sideSpec, name, from, to), [sideSpec, name]);
  const store = useRowStore({
    docId: sideSpec.docId,
    sheet: name,
    rev: `${side}:${data.rev[side]}`,
    initialRows: window?.rows ?? [],
    initialFormulas: window?.formulas ?? [],
    initialStyles: window?.styles ?? [],
    rowCount: window?.rowCount ?? 0,
    fetchRows: async (from, to) => {
      const res = await fetchRows(from, to);
      return { ...res, rev: `${side}:${res.rev}` };
    },
  });
  return { store, window };
}
