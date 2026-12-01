import "@glideapps/glide-data-grid/dist/index.css";
import {
  CompactSelection,
  DataEditor,
  GridCellKind,
  type GridCell,
  type GridColumn,
  type GetCellsThunk,
  type DataEditorRef,
  type GridSelection,
  type Item,
  type Rectangle,
  type Theme,
} from "@glideapps/glide-data-grid";
import { Plus } from "lucide-react";
import { useCallback, useEffect, useMemo, useRef, useState } from "react";
import { MOD } from "@/lib/keys";
import { type Cell, type CellStyle, type ConditionalFormat, type DataValidation, type SheetDiff } from "@/lib/bridge";
import { useIsDark } from "@/lib/useIsDark";
import { CHUNK, darkTheme, FONT, formatValue, lightTheme, showOld, useRowStore } from "./sheetShared";
import { cn } from "@/lib/utils";

/** 0-based, inclusive, in sheet coordinates. */
export type SheetSelection = { r0: number; c0: number; r1: number; c1: number };

type Props = {
  docId: string;
  sheet: string;
  /** Content version of the preview; rows fetched under another rev are refreshed. */
  rev: string;
  /** First window of rows (from the preview) and the total row count. */
  initialRows: Cell[][];
  initialFormulas: [number, number, string][];
  initialStyles: [number, number, CellStyle][];
  rowCount: number;
  colCount: number;
  /** Frozen panes set in the draft. */
  freeze?: { rows: number; cols: number } | null;
  conditional?: ConditionalFormat[];
  validations?: DataValidation[];
  diff: SheetDiff | null;
  mode: "clean" | "draft" | "review";
  onSelectionChange: (sel: SheetSelection | null) => void;
  /** Whether the parent still holds the selection this sheet sent (false once the chat chip's × cleared it). */
  selected?: boolean;
  /** Add the current selection to the conversation. */
  onPin?: () => void;
  /** Select this range and scroll to it (a reference in the chat was clicked); `n` makes repeats distinct. */
  reveal?: { sel: SheetSelection; n: number } | null;
  /** The range in `reveal` was gone to. */
  onRevealed?: () => void;
};

/** Highlight colors: strong while reviewing agent changes, subtle for unsaved edits. */
function palette(dark: boolean, mode: Props["mode"]) {
  const review = mode === "review";
  return {
    changed: review ? "rgba(245, 158, 11, 0.30)" : dark ? "rgba(56, 189, 248, 0.18)" : "rgba(56, 189, 248, 0.16)",
    added: review ? "rgba(34, 197, 94, 0.26)" : "rgba(34, 197, 94, 0.14)",
    ghostBg: dark ? "rgba(239, 68, 68, 0.18)" : "rgba(239, 68, 68, 0.10)",
    ghostText: dark ? "#fca5a5" : "#b91c1c",
    marker: dark ? "#1f1f1f" : "#f7f7f8",
    muted: dark ? "#8a8a8a" : "#8a8a8a",
  };
}

export function colLetter(i: number) {
  let n = i + 1;
  let s = "";
  while (n > 0) {
    const m = (n - 1) % 26;
    s = String.fromCharCode(65 + m) + s;
    n = Math.floor((n - 1) / 26);
  }
  return s;
}
const addr = (r: number, c: number) => `${colLetter(c)}${r + 1}`;
export const rangeLabel = (s: SheetSelection) =>
  s.r0 === s.r1 && s.c0 === s.c1 ? addr(s.r0, s.c0) : `${addr(s.r0, s.c0)}:${addr(s.r1, s.c1)}`;

/** Why (r, c)'s value breaks a data validation, or undefined when it's fine. */
function violation(list: DataValidation[], r: number, c: number, v: Cell): string | undefined {
  if (v === null || v === "") return undefined;
  for (const d of list) {
    if (r < d.r0 || r > d.r1 || c < d.c0 || c > d.c1) continue;
    const rule = d.rule;
    if (rule.type === "list") {
      if (!rule.values.includes(String(v))) return `只允许：${rule.values.join("、")}`;
    } else {
      const ok =
        typeof v === "number" &&
        (!rule.integer || Number.isInteger(v)) &&
        (rule.min === undefined || v >= rule.min) &&
        (rule.max === undefined || v <= rule.max);
      if (!ok)
        return `只允许${rule.integer ? "整数" : "数字"}${rule.min !== undefined && rule.max !== undefined ? `（${rule.min} 到 ${rule.max}）` : rule.min !== undefined ? `（≥ ${rule.min}）` : rule.max !== undefined ? `（≤ ${rule.max}）` : ""}`;
    }
  }
  return undefined;
}

/** Style of the first matching conditional format at (r, c), if any. */
function conditionalStyle(list: ConditionalFormat[], r: number, c: number, v: Cell): ConditionalFormat["style"] | undefined {
  for (const f of list) {
    if (r < f.r0 || r > f.r1 || c < f.c0 || c > f.c1 || v === null || v === "") continue;
    const w = f.when;
    let hit = false;
    if (w.type === "contains") hit = String(v).includes(w.text);
    else if (w.type === "between") hit = typeof v === "number" && v >= Math.min(w.min, w.max) && v <= Math.max(w.min, w.max);
    else {
      const num = typeof w.value === "number";
      if (num && typeof v !== "number") continue;
      const a = num ? (v as number) : String(v);
      const b = w.value;
      hit = { gt: a > b, gte: a >= b, lt: a < b, lte: a <= b, eq: a === b, ne: a !== b }[w.op];
    }
    if (hit) return f.style;
  }
  return undefined;
}

/** Right-click menu on a column header. */
/** Right-click menu (on a cell or a column header): add the selection to the conversation. */
type Menu = { x: number; y: number };

/** Virtualized (canvas), read-only sheet: change highlights, deleted-row ghosts, "ask AI" on a column. */
export default function SheetPreview({
  docId,
  sheet,
  rev,
  initialRows,
  initialFormulas,
  initialStyles,
  rowCount,
  colCount,
  freeze,
  conditional,
  validations,
  diff,
  mode,
  onSelectionChange,
  selected = true,
  onPin,
  reveal,
  onRevealed,
}: Props) {
  const dark = useIsDark();
  // Memoized: colors feeds getCellContent, and a new object would make glide repaint every cell on each render.
  const colors = useMemo(() => palette(dark, mode), [dark, mode]);
  const store = useRowStore({ docId, sheet, rev, initialRows, initialFormulas, initialStyles, rowCount });
  const { cell, tick } = store;

  const changed = useMemo(() => new Map((diff?.changed ?? []).map(([r, c, old]) => [`${r}:${c}`, old])), [diff]);
  const addedRows = useMemo(() => new Set(diff?.addedRows ?? []), [diff]);
  const addedCols = useMemo(() => new Set(diff?.addedCols ?? []), [diff]);

  // Display rows: sheet rows with deleted-row ghosts interleaved while reviewing.
  // Ghost k sits at display row min(at, rowCount) + k; everything else maps back by subtraction.
  const ghosts = useMemo(
    () => (mode === "review" ? [...(diff?.removedRows ?? [])].sort((a, b) => a.at - b.at) : []),
    [diff, mode],
  );
  const ghostPos = useMemo(() => ghosts.map((g, k) => Math.min(g.at, rowCount) + k), [ghosts, rowCount]);
  const locate = useCallback(
    (y: number): { r: number } | { ghost: Cell[] } => {
      let lo = 0;
      let hi = ghostPos.length;
      while (lo < hi) {
        const mid = (lo + hi) >> 1;
        if (ghostPos[mid]! < y) lo = mid + 1;
        else hi = mid;
      }
      return ghostPos[lo] === y ? { ghost: ghosts[lo]!.cells } : { r: y - lo };
    },
    [ghostPos, ghosts],
  );
  const toReal = useCallback((y: number): number | null => {
    const item = locate(y);
    return "r" in item ? item.r : null;
  }, [locate]);
  /** Sheet row → display row (after the ghosts placed before it). */
  const toDisplay = useCallback((r: number) => r + ghostPos.filter((p, k) => p - k <= r).length, [ghostPos]);

  const dataCols = Math.max(colCount, 1);
  const displayRows = rowCount + ghosts.length;

  // Fetch the rows in view (plus a margin) whenever the view or the content version changes.
  const [visible, setVisible] = useState({ y: 0, height: 60 });
  useEffect(() => {
    const a = toReal(visible.y) ?? Math.max(0, visible.y - ghosts.length);
    const b = toReal(visible.y + visible.height) ?? visible.y + visible.height;
    void store.ensure(a - CHUNK / 2, b + CHUNK / 2);
  }, [visible, rev, toReal, ghosts.length, store.ensure]);

  const [widths, setWidths] = useState<Record<string, number>>({});
  const columns = useMemo<GridColumn[]>(
    () => [
      { id: "#", title: "", width: Math.max(44, String(rowCount).length * 9 + 18) },
      ...Array.from({ length: dataCols }, (_, i) => ({ id: String(i), title: colLetter(i), width: widths[String(i)] ?? 120 })),
    ],
    [dataCols, rowCount, widths],
  );

  const getCellContent = useCallback(
    ([col, row]: Item): GridCell => {
      const item = locate(row);
      if (col === 0) {
        const ghost = "ghost" in item;
        const real = ghost ? 0 : item.r;
        const label = ghost ? "−" : String(real + 1);
        const added = !ghost && real < rowCount && addedRows.has(real);
        return {
          kind: GridCellKind.Text,
          data: label,
          displayData: label,
          allowOverlay: false,
          readonly: true,
          contentAlign: "center",
          themeOverride: {
            bgCell: ghost ? colors.ghostBg : added ? colors.added : colors.marker,
            textDark: ghost ? colors.ghostText : colors.muted,
            baseFontStyle: "11px",
          },
        };
      }
      const c = col - 1;
      if ("ghost" in item) {
        const text = formatValue(item.ghost[c] ?? null);
        return {
          kind: GridCellKind.Text,
          data: text,
          displayData: text,
          allowOverlay: false,
          readonly: true,
          themeOverride: { bgCell: colors.ghostBg, textDark: colors.ghostText },
        };
      }
      const r = item.r;
      const info = cell(r, c);
      if (!info.loaded) return { kind: GridCellKind.Loading, allowOverlay: false };
      const { v, f, style } = info;
      const shown = v !== null ? formatValue(v, style?.numFmt ?? undefined) : f ? `=${f}` : "";
      const key = `${r}:${c}`;
      const bg = r < rowCount && (addedRows.has(r) || addedCols.has(c)) && (v !== null || f) ? colors.added : changed.has(key) ? colors.changed : undefined;
      const theme: Partial<Theme> = {};
      // Conditional formats win over the cell's own style (as in Excel); change highlights win over both.
      const cf = conditional?.length ? conditionalStyle(conditional, r, c, v) : undefined;
      const fill = cf?.fill ?? style?.fill;
      const color = cf?.color ?? style?.color;
      const bold = cf?.bold ?? style?.bold;
      if (bg) theme.bgCell = bg;
      else if (fill) theme.bgCell = `#${fill}`;
      const invalid = validations?.length ? violation(validations, r, c, v) : undefined;
      if (invalid) theme.textDark = colors.ghostText;
      else if (color) theme.textDark = `#${color}`;
      else if (f && v === null) theme.textDark = colors.muted;
      if (bold || style?.italic) theme.baseFontStyle = `${style?.italic ? "italic " : ""}${bold ? "bold " : ""}13px`;
      return {
        kind: GridCellKind.Text,
        data: f ? `=${f}` : v === null ? "" : String(v),
        displayData: shown,
        allowOverlay: false,
        readonly: true,
        contentAlign: style?.align ?? (typeof v === "number" ? "right" : undefined),
        themeOverride: Object.keys(theme).length ? theme : undefined,
      };
    },
    // tick: re-render when fetched chunks arrive
    // eslint-disable-next-line react-hooks/exhaustive-deps
    [locate, cell, tick, rowCount, changed, addedRows, addedCols, colors, conditional, validations],
  );

  // Copy needs every selected row, including ones never scrolled into view.
  const getCellsForSelection = useCallback(
    (rect: Rectangle): GetCellsThunk => async () => {
      const reals = [];
      for (let y = rect.y; y < rect.y + rect.height; y++) reals.push(toReal(y));
      const known = reals.filter((r): r is number => r !== null);
      // Loop, not Math.min(...known): selecting a whole column can exceed the argument limit.
      let lo = Infinity;
      let hi = -Infinity;
      for (const r of known) {
        if (r < lo) lo = r;
        if (r > hi) hi = r;
      }
      if (known.length) await store.ensure(lo, hi);
      return Array.from({ length: rect.height }, (_, i) =>
        Array.from({ length: rect.width }, (_, j) => getCellContent([rect.x + j, rect.y + i])),
      );
    },
    [toReal, store.ensure, getCellContent],
  );

  // ---- selection (controlled: Glide needs this when we also listen to changes)
  const [gridSelection, setGridSelection] = useState<GridSelection>({
    columns: CompactSelection.empty(),
    rows: CompactSelection.empty(),
  });
  const selection = useMemo<SheetSelection | null>(() => {
    const realSpan = (y0: number, y1: number): [number, number] | null => {
      let a: number | null = null;
      let b: number | null = null;
      for (let y = y0; y <= y1 && a === null; y++) a = toReal(y);
      for (let y = y1; y >= y0 && b === null; y--) b = toReal(y);
      return a === null || b === null ? null : [a, b];
    };
    if (gridSelection.columns.length > 0) {
      const c0 = Math.max(0, gridSelection.columns.first()! - 1);
      const c1 = Math.max(0, gridSelection.columns.last()! - 1);
      return { r0: 0, r1: Math.max(0, rowCount - 1), c0, c1 };
    }
    if (gridSelection.rows.length > 0) {
      const span = realSpan(gridSelection.rows.first()!, gridSelection.rows.last()!);
      return span ? { r0: span[0], r1: span[1], c0: 0, c1: Math.max(0, colCount - 1) } : null;
    }
    const range = gridSelection.current?.range;
    if (!range) return null;
    if (range.x === 0 && range.width === 1) {
      const span = realSpan(range.y, range.y + range.height - 1);
      return span ? { r0: span[0], r1: span[1], c0: 0, c1: Math.max(0, colCount - 1) } : null;
    }
    const span = realSpan(range.y, range.y + range.height - 1);
    if (!span) return null;
    return { r0: span[0], r1: span[1], c0: Math.max(0, range.x - 1), c1: Math.max(0, range.x + range.width - 2) };
  }, [gridSelection, toReal, rowCount, colCount]);

  const lastSent = useRef<string>("");
  /** The selection whose chip the user dismissed: not sent again until the grid selection changes. */
  const dismissed = useRef<SheetSelection | null>(null);
  const selectionNow = useRef(selection);
  selectionNow.current = selection;

  // ---- going to a selection referenced in the chat
  const gridRef = useRef<DataEditorRef>(null);
  const revealed = useRef<number | null>(null);
  useEffect(() => {
    if (!reveal || revealed.current === reveal.n) return;
    revealed.current = reveal.n;
    const { r0, r1, c0, c1 } = reveal.sel;
    const y0 = toDisplay(Math.min(r0, Math.max(0, rowCount - 1)));
    const y1 = toDisplay(Math.min(r1, Math.max(0, rowCount - 1)));
    const x = Math.min(c0, Math.max(0, colCount - 1)) + 1;
    const width = Math.max(1, Math.min(c1, colCount - 1) - c0 + 1);
    setGridSelection({
      columns: CompactSelection.empty(),
      rows: CompactSelection.empty(),
      current: { cell: [x, y0], range: { x, y: y0, width, height: y1 - y0 + 1 }, rangeStack: [] },
    });
    requestAnimationFrame(() => gridRef.current?.scrollTo(x, y0, "both", 0, 0, { hAlign: "start", vAlign: "center" }));
    onRevealed?.();
  }, [reveal, toDisplay, rowCount, colCount, onRevealed]);
  // The parent dropped what was sent (the chip's ×): selecting the same range again must send it again.
  useEffect(() => {
    if (selected || !lastSent.current) return;
    dismissed.current = selectionNow.current;
    lastSent.current = "";
  }, [selected]);
  useEffect(() => {
    const key = selection ? rangeLabel(selection) : "";
    if (key === lastSent.current || (selection && selection === dismissed.current)) return;
    dismissed.current = null;
    lastSent.current = key;
    onSelectionChange(selection);
  }, [selection, onSelectionChange]);

  // ---- context menu
  const [menu, setMenu] = useState<Menu | null>(null);
  useEffect(() => {
    if (!menu) return;
    const close = () => setMenu(null);
    const onKey = (e: KeyboardEvent) => e.key === "Escape" && close();
    window.addEventListener("pointerdown", close);
    window.addEventListener("keydown", onKey);
    window.addEventListener("blur", close);
    return () => {
      window.removeEventListener("pointerdown", close);
      window.removeEventListener("keydown", onKey);
      window.removeEventListener("blur", close);
    };
  }, [menu]);

  // ---- status strip: active cell content, previous value, selection size
  const active = gridSelection.current?.cell;
  const activeInfo = useMemo(() => {
    if (!active || active[0] === 0) return null;
    const item = locate(active[1]);
    type Info = { address: string; content: string; old?: string; raw: string; result?: string; cell?: { r: number; c: number } };
    if ("ghost" in item) {
      const text = formatValue(item.ghost[active[0] - 1] ?? null);
      return { address: "已删除的行", content: text, raw: text } as Info;
    }
    const r = item.r;
    const c = active[0] - 1;
    const info = cell(r, c);
    if (!info.loaded) return { address: addr(r, c), content: "加载中…", raw: "" } as Info;
    const { v, f } = info;
    const key = `${r}:${c}`;
    return {
      address: addr(r, c),
      content: f ? `=${f}${v !== null ? `  →  ${formatValue(v)}` : ""}` : formatValue(v),
      old: changed.has(key) ? showOld(changed.get(key) ?? null) : undefined,
      raw: f ? `=${f}` : v === null ? "" : String(v),
      result: f && v !== null ? formatValue(v) : undefined,
      cell: { r, c },
    } as Info;
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [active, locate, cell, tick, changed]);

  const activeInvalid = useMemo(() => {
    const at = activeInfo?.cell;
    if (!at || !validations?.length) return undefined;
    const info = cell(at.r, at.c);
    return info.loaded ? violation(validations, at.r, at.c, info.v) : undefined;
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [activeInfo, validations, cell, tick]);

  const frozenRows = Math.min(freeze?.rows ?? 0, rowCount);
  const frozenCols = Math.min(freeze?.cols ?? 0, dataCols);
  // Glide can freeze columns but not leading rows: frozen rows are drawn as an overlay under the
  // column header once the grid scrolls, following horizontal scrolling.
  const gridBox = useRef<HTMLDivElement>(null);
  const [scroll, setScroll] = useState({ left: 0, top: 0 });
  useEffect(() => {
    const el = gridBox.current?.querySelector<HTMLElement>(".dvn-scroller");
    if (!el || !frozenRows) return;
    // At most one state update per frame, and none when vertical-only scrolling keeps the overlay as is.
    let frame = 0;
    const read = () => {
      frame = 0;
      const left = el.scrollLeft;
      const top = el.scrollTop;
      setScroll((s) => (s.left === left && (s.top > 0) === (top > 0) ? s : { left, top }));
    };
    const on = () => {
      if (!frame) frame = requestAnimationFrame(read);
    };
    read();
    el.addEventListener("scroll", on, { passive: true });
    return () => {
      el.removeEventListener("scroll", on);
      cancelAnimationFrame(frame);
    };
  }, [frozenRows, displayRows]);

  return (
    <div className="flex h-full min-h-0 flex-col">
      <FormulaBar
        address={activeInfo?.address ?? ""}
        raw={activeInfo?.raw ?? ""}
        result={activeInfo?.result}
      />
      <div ref={gridBox} className="relative min-h-0 flex-1">
        <DataEditor
          ref={gridRef}
          columns={columns}
          rows={displayRows}
          getCellContent={getCellContent}
          onVisibleRegionChanged={(r) => setVisible((v) => (v.y === r.y && v.height === r.height ? v : { y: r.y, height: r.height }))}
          rowMarkers="none"
          freezeColumns={1 + frozenCols}
          smoothScrollX
          smoothScrollY
          getCellsForSelection={getCellsForSelection}
          gridSelection={gridSelection}
          onGridSelectionChange={setGridSelection}
          onPaste={false}
          onDelete={() => false}
          onColumnResize={(col, size) => setWidths((w) => ({ ...w, [col.id ?? ""]: size }))}
          onHeaderContextMenu={(col, e) => {
            if (!onPin || col === 0) return;
            e.preventDefault();
            // Right-clicking a column outside the selection selects that column first.
            if (!gridSelection.columns.hasIndex(col))
              setGridSelection({ columns: CompactSelection.fromSingleSelection(col), rows: CompactSelection.empty() });
            setMenu({ x: e.bounds.x + e.localEventX, y: e.bounds.y + e.localEventY });
          }}
          onCellContextMenu={([col, row], e) => {
            if (!onPin || col === 0) return;
            e.preventDefault();
            // Right-clicking outside the selection selects that cell first, as spreadsheets do.
            const r = gridSelection.current?.range;
            const inside = r && col >= r.x && col < r.x + r.width && row >= r.y && row < r.y + r.height;
            if (!inside)
              setGridSelection({
                columns: CompactSelection.empty(),
                rows: CompactSelection.empty(),
                current: { cell: [col, row], range: { x: col, y: row, width: 1, height: 1 }, rangeStack: [] },
              });
            setMenu({ x: e.bounds.x + e.localEventX, y: e.bounds.y + e.localEventY });
          }}
          theme={dark ? darkTheme : lightTheme}
          width="100%"
          height="100%"
        />
        {frozenRows > 0 && scroll.top > 0 && (
          <FrozenRows
            count={frozenRows}
            columns={columns}
            fixedCols={1 + frozenCols}
            scrollLeft={scroll.left}
            render={(row, col) => getCellContent([col, row])}
            onPick={(col, row) =>
              setGridSelection({
                columns: CompactSelection.empty(),
                rows: CompactSelection.empty(),
                current: { cell: [col, row], range: { x: col, y: row, width: 1, height: 1 }, rangeStack: [] },
              })
            }
          />
        )}
        {menu && (
          <div
            className="fixed z-50 min-w-40 rounded-md border bg-popover p-1 text-sm text-popover-foreground shadow-md"
            style={{ left: Math.min(menu.x, window.innerWidth - 180), top: Math.min(menu.y, window.innerHeight - 60) }}
            onPointerDown={(e) => e.stopPropagation()}
          >
            <button
              type="button"
              className="flex w-full items-center justify-between gap-4 rounded-sm px-2 py-1.5 text-left hover:bg-accent"
              onClick={() => {
                setMenu(null);
                onPin?.();
              }}
            >
              加入会话 <span className="text-xs text-muted-foreground">{MOD}L</span>
            </button>
          </div>
        )}
      </div>
      <div className="flex h-7 shrink-0 items-center gap-3 border-t px-3 text-xs text-muted-foreground">
        {activeInvalid ? (
          <span className="min-w-0 truncate rounded bg-red-500/10 px-1.5 text-red-700 dark:text-red-400">
            {activeInfo?.address} 不符合数据验证：{activeInvalid}
          </span>
        ) : activeInfo?.old !== undefined ? (
          <span className="min-w-0 truncate rounded bg-amber-500/15 px-1.5 text-amber-700 dark:text-amber-400">
            {activeInfo.address} 原值：{activeInfo.old}
          </span>
        ) : (
          <span>{mode === "review" ? "审阅中：接受或拒绝 AI 的修改" : "只读预览 · 需要修改请告诉 AI"}</span>
        )}
        {selection && (selection.r1 > selection.r0 || selection.c1 > selection.c0) && (
          <span className="ml-auto shrink-0">
            {selection.r1 - selection.r0 + 1} 行 × {selection.c1 - selection.c0 + 1} 列
          </span>
        )}
        {selection && selected && onPin && (
          <button
            type="button"
            title={`加入会话（${MOD}L），可继续选择其他区域或文件`}
            className={cn(
              "flex shrink-0 items-center gap-0.5 rounded px-1.5 py-0.5 text-foreground hover:bg-accent",
              !(selection.r1 > selection.r0 || selection.c1 > selection.c0) && "ml-auto",
            )}
            onClick={onPin}
          >
            <Plus className="size-3" /> 加入会话
          </button>
        )}
      </div>
    </div>
  );
}

/** Address box + raw cell content (formulas as "=..."), read-only; the text can be selected and copied. */
function FormulaBar({ address, raw, result }: { address: string; raw: string; result?: string }) {
  return (
    <div className="flex h-8 shrink-0 items-center gap-2 border-b px-2 text-xs">
      <span className="w-20 shrink-0 truncate rounded border bg-muted/40 px-1.5 py-0.5 text-center font-mono text-muted-foreground">
        {address || " "}
      </span>
      <span className="shrink-0 font-serif italic text-muted-foreground">fx</span>
      <input data-formula-bar readOnly className="h-6 min-w-0 flex-1 bg-transparent font-mono outline-none" value={raw} spellCheck={false} />
      {result !== undefined && <span className="max-w-[40%] shrink-0 truncate text-muted-foreground">= {result}</span>}
    </div>
  );
}

/** Frozen top rows, drawn over the scrolled grid just below the column header. */
function FrozenRows({
  count,
  columns,
  fixedCols,
  scrollLeft,
  render,
  onPick,
}: {
  count: number;
  columns: GridColumn[];
  fixedCols: number;
  scrollLeft: number;
  render: (row: number, col: number) => GridCell;
  onPick: (col: number, row: number) => void;
}) {
  const ROW_H = 34;
  const HEADER_H = 36;
  const widths = columns.map((c) => ("width" in c ? c.width : 120));
  const lefts: number[] = [];
  widths.reduce((x, w, i) => ((lefts[i] = x), x + w), 0);
  const fixedWidth = lefts[fixedCols] ?? 0;
  const cellBox = (row: number, col: number) => {
    const cell = render(row, col);
    const theme = (cell as { themeOverride?: Partial<Theme> }).themeOverride ?? {};
    const text = cell.kind === GridCellKind.Text ? cell.displayData : "";
    const fixed = col < fixedCols;
    return (
      <div
        key={`${row}:${col}`}
        className={cn(
          "absolute flex items-center truncate border-r border-b border-border/60 px-2 text-[13px]",
          col === 0 ? "justify-center text-[11px] text-muted-foreground" : "cursor-cell",
          fixed ? "z-10" : "",
        )}
        style={{
          top: row * ROW_H,
          height: ROW_H,
          left: fixed ? lefts[col] : lefts[col]! - scrollLeft,
          width: widths[col],
          background: theme.bgCell ?? "var(--background)",
          color: theme.textDark,
          font: theme.baseFontStyle ? `${theme.baseFontStyle} ${FONT}` : undefined,
          justifyContent: cell.contentAlign === "right" ? "flex-end" : cell.contentAlign === "center" ? "center" : undefined,
        }}
        onPointerDown={(e) => {
          e.preventDefault();
          if (col > 0) onPick(col, row);
        }}
      >
        {text}
      </div>
    );
  };
  return (
    <div
      className="pointer-events-auto absolute right-3 left-0 overflow-hidden shadow-[0_2px_4px_rgba(0,0,0,0.08)]"
      style={{ top: HEADER_H, height: count * ROW_H }}
    >
      {Array.from({ length: count }, (_, row) =>
        columns.map((_, col) => {
          const left = col < fixedCols ? lefts[col]! : lefts[col]! - scrollLeft;
          // Skip scrolled columns hidden behind the fixed ones or far off-screen.
          if (col >= fixedCols && (left + widths[col]! <= fixedWidth || left > 4000)) return null;
          return cellBox(row, col);
        }),
      )}
    </div>
  );
}
