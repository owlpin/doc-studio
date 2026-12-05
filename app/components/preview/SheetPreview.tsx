import "@glideapps/glide-data-grid/dist/index.css";
import {
  CompactSelection,
  DataEditor,
  GridCellKind,
  type EditListItem,
  type GridCell,
  type GridColumn,
  type GetCellsThunk,
  type DataEditorRef,
  type DataEditorProps,
  type GridSelection,
  type Item,
  type Rectangle,
  type Theme,
} from "@glideapps/glide-data-grid";
import { AlignCenter, AlignLeft, AlignRight, Baseline, Bold, Italic, PaintBucket, Plus, RemoveFormatting, Search, TableCellsMerge, TableCellsSplit, Grid2x2, WrapText } from "lucide-react";
import { type MutableRefObject, useCallback, useEffect, useMemo, useRef, useState } from "react";
import { MOD } from "@/lib/keys";
import { type Cell, type CellStyle, type ConditionalFormat, type DataValidation, type DraftOp, type SheetDiff, type SheetFilter } from "@/lib/bridge";
import { useIsDark } from "@/lib/useIsDark";
import { hexOf, CHUNK, darkTheme, FONT, formatValue, lightTheme, parseInput, sameInput, showOld, useRowStore, type CellEdit } from "./sheetShared";
import { cn } from "@/lib/utils";
import { fillSeries, type Series } from "./fillSeries";
import { wrapLines } from "./cellText";
import { BORDER_KINDS, borderOps, type BorderKind } from "./sheetBorders";
import { SheetFindBar } from "./SheetFindBar";
import { SheetFilterPopover } from "./SheetFilterPopover";
import { copiedBlock, pasteFormats, rememberCopy } from "./sheetClipboard";
import { commitOpenEditor, guardEditorKeys, startTypeAhead } from "./typeAhead";
import { displayFormula } from "../../../agent/lib/formats/excel/array-formula";

/** A draft op on this sheet (the parent fills in `sheet`). */
export type SheetOp = DraftOp extends infer O ? (O extends { sheet: string } ? Omit<O, "sheet"> : never) : never;

/** Empty rows / columns shown past the data while editing, to type into. */
const PAD_ROWS = 50;
const PAD_COLS = 5;
/**
 * Column widths: Excel's unit is the width of a digit in the default font (7 px for Calibri 11), the
 * file stores it with the cell padding included. Columns without a width: Excel's default (64 px)
 * next to columns that have one, roomier when the sheet sets none.
 */
const PX_PER_CHAR = 7;
const DEFAULT_COL_PX = 64;
const ROOMY_COL_PX = 120;
const MIN_COL_PX = 16;
const MAX_COL_PX = 1200;
const widthToPx = (w: number) => Math.max(MIN_COL_PX, Math.min(MAX_COL_PX, Math.round(w * PX_PER_CHAR)));
const pxToWidth = (px: number) => Math.min(255, Math.max(0.5, Math.round((px / PX_PER_CHAR) * 100) / 100));
/** The grid's row height; a height from the file (points) is its pixels plus the room the grid's rows have around text. */
const ROW_PX = 34;
/** The grid's horizontal padding inside a cell (Glide's cellHorizontalPadding). */
const CELL_PAD = 8;
const heightToPx = (pt: number) => Math.max(8, Math.round((pt * 4) / 3) + 14);
/** Pixel size of a font size in points: the default 11 pt is the grid's 13 px. */
const fontPx = (pt: number | null | undefined) => (pt ? Math.max(6, Math.round((pt * 13) / 11)) : 13);
/** Extra drawing for a cell the grid returned (see drawCell), keyed by the cell object. */
const decorations = new WeakMap<
  GridCell,
  {
    underline?: boolean;
    wrap?: boolean;
    valign?: "top" | "middle" | "bottom";
    custom: boolean;
    border?: CellStyle["border"];
    /** A filter dropdown button ("on": the column is filtered). */
    filterBtn?: "on" | "off";
  }
>();

/** Size of the filter button at the right of a filter header cell. */
const FILTER_BTN = 16;

/** The filter dropdown button: a small box with ▾, filled with the accent color when the column is filtered. */
function drawFilterButton(ctx: CanvasRenderingContext2D, rect: Rectangle, on: boolean, accent: string, dark: boolean) {
  const x = rect.x + rect.width - FILTER_BTN - 4;
  const y = rect.y + (rect.height - FILTER_BTN) / 2;
  ctx.save();
  ctx.fillStyle = on ? accent : dark ? "#2a2a2a" : "#ffffff";
  ctx.strokeStyle = on ? accent : dark ? "#555555" : "#c8c8c8";
  ctx.lineWidth = 1;
  ctx.beginPath();
  ctx.roundRect(x + 0.5, y + 0.5, FILTER_BTN - 1, FILTER_BTN - 1, 3);
  ctx.fill();
  ctx.stroke();
  ctx.fillStyle = on ? "#ffffff" : dark ? "#cccccc" : "#555555";
  ctx.beginPath();
  ctx.moveTo(x + 4.5, y + 6.5);
  ctx.lineTo(x + FILTER_BTN - 4.5, y + 6.5);
  ctx.lineTo(x + FILTER_BTN / 2, y + 11);
  ctx.closePath();
  ctx.fill();
  ctx.restore();
}

/** Draws the cell's border lines just inside its edges (the grid's own lines are on the edges). */
function drawBorder(ctx: CanvasRenderingContext2D, rect: Rectangle, border: NonNullable<CellStyle["border"]>, fallback: string) {
  const sides = [
    ["top", rect.x, rect.y, rect.x + rect.width, rect.y],
    ["bottom", rect.x, rect.y + rect.height, rect.x + rect.width, rect.y + rect.height],
    ["left", rect.x, rect.y, rect.x, rect.y + rect.height],
    ["right", rect.x + rect.width, rect.y, rect.x + rect.width, rect.y + rect.height],
  ] as const;
  for (const [side, x0, y0, x1, y1] of sides) {
    const b = border[side];
    if (!b || b === "none") continue;
    const w = b.style === "thick" ? 3 : b.style === "medium" || b.style === "double" ? 2 : 1;
    // Inset by half the width (plus the grid line) so the line stays in this cell.
    const inset = w / 2 + (side === "top" || side === "left" ? 0 : 1);
    const dx = side === "left" ? inset : side === "right" ? -inset : 0;
    const dy = side === "top" ? inset : side === "bottom" ? -inset : 0;
    ctx.save();
    ctx.strokeStyle = b.color ? `#${b.color}` : fallback;
    ctx.lineWidth = w;
    ctx.setLineDash(b.style === "dashed" ? [4, 2] : b.style === "dotted" ? [1, 2] : []);
    ctx.beginPath();
    ctx.moveTo(x0 + dx, y0 + dy);
    ctx.lineTo(x1 + dx, y1 + dy);
    ctx.stroke();
    ctx.restore();
  }
}
/** Excel's sheet size: a paste stops at its edge. */
const MAX_ROWS = 1_048_576;
const MAX_COLS = 16_384;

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
  /** Column widths in Excel's units (characters), by column; null: the default width. */
  colWidths?: (number | null)[];
  /** [row, height in points] of rows with a height of their own. */
  rowHeights?: [number, number][];
  /** Hidden rows and columns (0-based). */
  hiddenRows?: number[];
  hiddenCols?: number[];
  /** The AutoFilter: range and, by column, the texts shown. */
  filter?: SheetFilter | null;
  /** Merged ranges ("A1:C1"). */
  merges?: string[];
  conditional?: ConditionalFormat[];
  validations?: DataValidation[];
  diff: SheetDiff | null;
  /** Cells can be edited (false: read-only, e.g. while the AI is working). */
  editable?: boolean;
  /** Counts manual edits that failed to apply: the rows shown (with their optimistic values) are reloaded. */
  failedEdits?: number;
  /** Set to a function that hands over what the cell editor or formula bar holds (before a save). */
  commitRef?: MutableRefObject<(() => Promise<void>) | null>;
  /** Why the sheet is read-only now (shown in the status line). */
  readOnlyReason?: string;
  /** The file is a CSV (formatting it turns it into an .xlsx: said in the status line). */
  csv?: boolean;
  /** A manual edit: ops on this sheet, with a short label for the history. */
  onEdit?: (ops: SheetOp[], label: string) => void;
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

/** Highlight colors for changes not yet written to the file (subtle). */
function palette(dark: boolean) {
  return {
    changed: dark ? "rgba(56, 189, 248, 0.18)" : "rgba(56, 189, 248, 0.16)",
    added: "rgba(34, 197, 94, 0.14)",
    /** Text of a value its data validation rejects. */
    invalidText: dark ? "#fca5a5" : "#b91c1c",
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
/**
 * The grid moved the active cell onto a hidden row or column (arrow keys, Tab): move on past the hidden
 * ones in the same direction, or stay where it was when there's nothing visible that way.
 */
function skipHidden(next: GridSelection, prev: GridSelection, rows: Set<number>, cols: Set<number>, nRows: number, nCols: number): GridSelection {
  const cur = next.current;
  if (!cur || (!rows.has(cur.cell[1]) && !cols.has(cur.cell[0] - 1))) return next;
  const [pc, pr] = prev.current?.cell ?? cur.cell;
  let [c, r] = cur.cell;
  const dr = Math.sign(r - pr) || 1;
  const dc = Math.sign(c - pc) || 1;
  while (rows.has(r) && r >= 0 && r < nRows) r += dr;
  while (cols.has(c - 1) && c >= 1 && c < nCols) c += dc;
  if (r < 0 || r >= nRows || c < 1 || c >= nCols) return prev;
  if (r === cur.cell[1] && c === cur.cell[0]) return next;
  const moved = r !== cur.cell[1] || c !== cur.cell[0];
  return moved && cur.range.width === 1 && cur.range.height === 1
    ? { ...next, current: { ...cur, cell: [c, r], range: { x: c, y: r, width: 1, height: 1 } } }
    : next;
}

/** "B2:D3" -> 0-based inclusive range. */
function parseRange(a1: string): SheetSelection | undefined {
  const p = /^([A-Z]+)(\d+):([A-Z]+)(\d+)$/.exec(a1.toUpperCase());
  if (!p) return undefined;
  const col = (s: string) => [...s].reduce((n, ch) => n * 26 + ch.charCodeAt(0) - 64, 0) - 1;
  const [a, b, x, y] = [col(p[1]!), col(p[3]!), Number(p[2]) - 1, Number(p[4]) - 1];
  return { r0: Math.min(x, y), r1: Math.max(x, y), c0: Math.min(a, b), c1: Math.max(a, b) };
}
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

/** Right-click menu on a cell (r, c), a row number (c null) or a column header (r null). */
type Menu = { x: number; y: number; r: number | null; c: number | null };

/** Virtualized (canvas) sheet: manual edits, change highlights, "add to the conversation". */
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
  colWidths,
  rowHeights,
  hiddenRows,
  hiddenCols,
  filter,
  merges,
  conditional,
  validations,
  diff,
  editable = false,
  failedEdits = 0,
  commitRef,
  readOnlyReason,
  csv,
  onEdit,
  onSelectionChange,
  selected = true,
  onPin,
  reveal,
  onRevealed,
}: Props) {
  const dark = useIsDark();
  // Memoized: colors feeds getCellContent, and a new object would make glide repaint every cell on each render.
  const colors = useMemo(() => palette(dark), [dark]);
  const store = useRowStore({ docId, sheet, rev, initialRows, initialFormulas, initialStyles, rowCount });
  const { cell, tick } = store;

  const changed = useMemo(() => new Map((diff?.changed ?? []).map(([r, c, old]) => [`${r}:${c}`, old])), [diff]);
  const addedRows = useMemo(() => new Set(diff?.addedRows ?? []), [diff]);
  const addedCols = useMemo(() => new Set(diff?.addedCols ?? []), [diff]);

  /** Merged rectangles, and the one covering a cell. */
  const mergeRects = useMemo(() => (merges ?? []).map(parseRange).filter((x): x is SheetSelection => !!x), [merges]);
  const mergeAt = useCallback(
    (r: number, c: number) => mergeRects.find((m) => r >= m.r0 && r <= m.r1 && c >= m.c0 && c <= m.c1),
    [mergeRects],
  );

  const dataCols = Math.max(colCount + (editable ? PAD_COLS : 0), 1);
  /** Row heights in pixels (rows the file sets a height for; the rest are ROW_PX). */
  const rowsHidden = useMemo(() => new Set(hiddenRows ?? []), [hiddenRows]);
  const colsHidden = useMemo(() => new Set(hiddenCols ?? []), [hiddenCols]);
  // Rows with wrapped text and no height of their own grow to fit it, as Excel's automatic row height.
  const [autoHeights, setAutoHeights] = useState<ReadonlyMap<number, number>>(new Map());
  // Hidden rows are 0 px high.
  const heights = useMemo(() => {
    const m = new Map((rowHeights ?? []).map(([r, pt]) => [r, heightToPx(pt)]));
    for (const [r, px] of autoHeights) if (!m.has(r)) m.set(r, px);
    for (const r of rowsHidden) m.set(r, 0);
    return m;
  }, [rowHeights, rowsHidden, autoHeights]);
  const rowHeight = useCallback((r: number) => heights.get(r) ?? ROW_PX, [heights]);
  const displayRows = rowCount + (editable ? PAD_ROWS : 0);

  // Fetch the rows in view (plus a margin) whenever the view or the content version changes.
  const [visible, setVisible] = useState({ y: 0, height: 60 });
  useEffect(() => {
    void store.ensure(visible.y - CHUNK / 2, visible.y + visible.height + CHUNK / 2);
  }, [visible, rev, store.ensure]);

  // Widths being dragged, in pixels: shown until the draft (and so `colWidths`) has them.
  const [widths, setWidths] = useState<Record<string, number>>({});
  useEffect(() => setWidths({}), [colWidths]);
  const columns = useMemo<GridColumn[]>(() => {
    // A sheet that sets no widths gets roomy columns; one that does, Excel's default for the others.
    const fallback = colWidths?.some((w) => w !== null) ? DEFAULT_COL_PX : ROOMY_COL_PX;
    return [
      { id: "#", title: "", width: Math.max(44, String(displayRows).length * 9 + 18) },
      ...Array.from({ length: dataCols }, (_, i) => {
        const w = colWidths?.[i];
        if (colsHidden.has(i)) return { id: String(i), title: colLetter(i), width: 0 };
        return { id: String(i), title: colLetter(i), width: widths[String(i)] ?? (w ? widthToPx(w) : fallback) };
      }),
    ];
  }, [dataCols, displayRows, widths, colWidths, colsHidden]);

  useEffect(() => {
    const fixed = new Set((rowHeights ?? []).map(([r]) => r));
    const ctx = document.createElement("canvas").getContext("2d");
    if (!ctx) return;
    const next = new Map<number, number>();
    for (const [r, c, st] of store.styledCells()) {
      if (!st.wrap || fixed.has(r) || rowsHidden.has(r) || mergeAt(r, c)) continue;
      const info = cell(r, c);
      if (!info.loaded || info.v === null) continue;
      const size = fontPx(st.fontSize);
      ctx.font = `${st.italic ? "italic " : ""}${st.bold ? "bold " : ""}${size}px ${st.fontName ? `"${st.fontName}", ` : ""}${FONT}`;
      const width = ((columns[c + 1] as { width?: number } | undefined)?.width ?? ROOMY_COL_PX) - 2 * CELL_PAD;
      const lines = wrapLines(formatValue(info.v, st.numFmt ?? undefined), Math.max(1, width), (t) => ctx.measureText(t).width).length;
      const px = lines * Math.round(size * 1.35) + 10;
      if (px > ROW_PX) next.set(r, Math.max(next.get(r) ?? 0, px));
    }
    setAutoHeights((cur) => (cur.size === next.size && [...next].every(([r, px]) => cur.get(r) === px) ? cur : next));
    // tick: rows loaded or edited
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [tick, rev, columns, rowHeights, rowsHidden, mergeAt]);

  const getCellContent = useCallback(
    ([col, r]: Item): GridCell => {
      if (col === 0) {
        const label = String(r + 1);
        const added = r < rowCount && addedRows.has(r);
        return {
          kind: GridCellKind.Text,
          data: label,
          displayData: label,
          allowOverlay: false,
          readonly: true,
          contentAlign: "center",
          themeOverride: {
            bgCell: added ? colors.added : colors.marker,
            textDark: colors.muted,
            baseFontStyle: "11px",
          },
        };
      }
      // A merged range shows its top-left cell; each of its rows is drawn as one cell spanning its
      // columns (the grid can't span rows: the rows below the first are drawn blank in its colors).
      const m = mergeAt(r, col - 1);
      const c = m ? (r === m.r0 ? m.c0 : col - 1) : col - 1;
      const info = m && r > m.r0 ? cell(m.r0, m.c0) : cell(r, c);
      if (!info.loaded) return { kind: GridCellKind.Loading, allowOverlay: false };
      const { style } = info;
      const blankRow = Boolean(m && r > m.r0);
      const v = blankRow ? null : info.v;
      const f = blankRow ? undefined : info.f;
      const span = m && m.c1 > m.c0 ? ([m.c0 + 1, m.c1 + 1] as const) : undefined;
      const shown = v !== null ? formatValue(v, style?.numFmt ?? undefined) : f ? displayFormula(f) : "";
      const key = `${r}:${c}`;
      const bg = r < rowCount && (addedRows.has(r) || addedCols.has(c)) && (v !== null || f) ? colors.added : changed.has(key) ? colors.changed : undefined;
      const theme: Partial<Theme> = {};
      // Conditional formats win over the cell's own style (as in Excel); change highlights win over both.
      const cf = conditional?.length ? conditionalStyle(conditional, r, c, v) : undefined;
      const fill = cf?.fill ?? hexOf(style?.fill);
      const color = cf?.color ?? hexOf(style?.color);
      const bold = cf?.bold ?? style?.bold;
      if (bg) theme.bgCell = bg;
      else if (fill) theme.bgCell = `#${fill}`;
      const invalid = validations?.length ? violation(validations, r, c, v) : undefined;
      if (invalid) theme.textDark = colors.invalidText;
      else if (color) theme.textDark = `#${color}`;
      else if (f && v === null) theme.textDark = colors.muted;
      if (bold || style?.italic || style?.fontSize)
        theme.baseFontStyle = `${style?.italic ? "italic " : ""}${bold ? "bold " : ""}${fontPx(style?.fontSize)}px`;
      if (style?.fontName) theme.fontFamily = `"${style.fontName}", ${FONT}`;
      const out: GridCell = {
        kind: GridCellKind.Text,
        data: f ? displayFormula(f) : v === null ? "" : String(v),
        displayData: shown,
        allowOverlay: editable && !blankRow,
        readonly: !editable || blankRow,
        span,
        contentAlign: style?.align && style.align !== "general" ? style.align : typeof v === "number" ? "right" : undefined,
        themeOverride: Object.keys(theme).length ? theme : undefined,
      };
      // Wrapped or top / bottom aligned text is drawn by drawCell; underline too.
      const custom = Boolean(style?.wrap || (style?.valign && style.valign !== "middle"));
      let border = style?.border && Object.values(style.border).some((b) => b && b !== "none") ? style.border : undefined;
      // A line shared with the cell on the left / above is drawn by that cell only (else it shows twice).
      if (border) {
        const line = (b: unknown) => Boolean(b) && b !== "none";
        const left = c > 0 && line(border.left) ? cell(r, c - 1) : undefined;
        const up = r > 0 && line(border.top) ? cell(r - 1, c) : undefined;
        if (left?.loaded && line(left.style?.border?.right)) border = { ...border, left: undefined };
        if (up?.loaded && line(up.style?.border?.bottom)) border = { ...border, top: undefined };
      }
      // The filter's header row has a dropdown button in each of its columns.
      const filterBtn = filter && r === filter.r0 && col - 1 >= filter.c0 && col - 1 <= filter.c1 ? (filter.criteria[col - 1] ? "on" : "off") : undefined;
      if ((shown && (custom || style?.underline)) || border || filterBtn)
        decorations.set(out, {
          underline: (shown && style?.underline) || undefined,
          wrap: style?.wrap ?? undefined,
          valign: style?.valign ?? undefined,
          custom: Boolean(shown) && custom,
          border,
          filterBtn,
        });
      return out;
    },
    // tick: re-render when fetched chunks arrive
    // eslint-disable-next-line react-hooks/exhaustive-deps
    [cell, tick, rowCount, changed, addedRows, addedCols, colors, conditional, validations, editable, mergeAt, filter],
  );

  // What the grid can't draw itself (underline), drawn over its cell.
  // What the grid can't draw itself: wrapped text, top / bottom alignment, underline.
  const drawCell = useCallback<NonNullable<DataEditorProps["drawCell"]>>((args, drawContent) => {
    // A hidden row (0 px high) or column: nothing of it shows (the grid would still draw its text, centred on the line).
    if (args.rect.height < 1 || args.rect.width < 1) return;
    const deco = decorations.get(args.cell);
    if (!deco?.custom) drawContent();
    if (!deco || args.cell.kind !== GridCellKind.Text) return;
    const { ctx, rect, theme } = args;
    if (deco.border) drawBorder(ctx, rect, deco.border, dark ? "#d4d4d4" : "#000000");
    if (deco.filterBtn) drawFilterButton(ctx, rect, deco.filterBtn === "on", theme.accentColor, dark);
    if (!deco.custom && !deco.underline) return;
    const pad = theme.cellHorizontalPadding;
    const size = Number(/(\d+(?:\.\d+)?)px/.exec(theme.baseFontStyle)?.[1] ?? 13);
    ctx.save();
    ctx.beginPath();
    ctx.rect(rect.x, rect.y, rect.width, rect.height);
    ctx.clip();
    ctx.font = `${theme.baseFontStyle} ${theme.fontFamily}`;
    const measure = (t: string) => ctx.measureText(t).width;
    const text = args.cell.displayData;
    const lines = deco.wrap ? wrapLines(text, Math.max(1, rect.width - 2 * pad), measure) : [text];
    const lineH = Math.round(size * 1.35);
    const blockH = lines.length * lineH;
    const top =
      deco.valign === "top" ? rect.y + 4 : deco.valign === "bottom" ? rect.y + rect.height - 4 - blockH : rect.y + (rect.height - blockH) / 2;
    const align = args.cell.contentAlign;
    ctx.fillStyle = theme.textDark;
    ctx.strokeStyle = theme.textDark;
    ctx.textBaseline = "middle";
    ctx.lineWidth = 1;
    lines.forEach((line, i) => {
      const w = Math.min(measure(line), rect.width - 2 * pad);
      const x = align === "right" ? rect.x + rect.width - pad - w : align === "center" ? rect.x + (rect.width - w) / 2 : rect.x + pad;
      const mid = top + i * lineH + lineH / 2;
      if (deco.custom) ctx.fillText(line, x, mid);
      if (deco.underline) {
        const y = Math.round(mid + size * 0.55) + 0.5;
        ctx.beginPath();
        ctx.moveTo(x, y);
        ctx.lineTo(x + w, y);
        ctx.stroke();
      }
    });
    ctx.restore();
  }, [dark]);

  // Copy needs every selected row, including ones never scrolled into view.
  const getCellsForSelection = useCallback(
    (rect: Rectangle): GetCellsThunk => async () => {
      if (rect.height <= 0) return [];
      // Held: a selection larger than the row cache would lose its first rows while its last load.
      const release = store.hold(rect.y, rect.y + rect.height - 1);
      try {
        await store.ensure(rect.y, rect.y + rect.height - 1);
        return Array.from({ length: rect.height }, (_, i) =>
          Array.from({ length: rect.width }, (_, j) => getCellContent([rect.x + j, rect.y + i])),
        );
      } finally {
        release();
      }
    },
    [store.ensure, store.hold, getCellContent],
  );

  // ---- editing: typing, the overlay editor, paste, fill handle and Delete all arrive here
  const commitCells = useCallback(
    (cells: CellEdit[], verb = "编辑", more: SheetOp[] = []) => {
      if ((!cells.length && !more.length) || !onEdit) return;
      // A loop: spreading a large paste into Math.min overflows the call stack.
      const span = { r0: Infinity, r1: -Infinity, c0: Infinity, c1: -Infinity };
      const cover = (r0: number, r1: number, c0: number, c1: number) => {
        span.r0 = Math.min(span.r0, r0);
        span.r1 = Math.max(span.r1, r1);
        span.c0 = Math.min(span.c0, c0);
        span.c1 = Math.max(span.c1, c1);
      };
      for (const x of cells) cover(x.r, x.r, x.c, x.c);
      for (const o of more) if ("r0" in o) cover(o.r0, o.r1, o.c0, o.c1);
      store.patch(cells);
      const n = (span.r1 - span.r0 + 1) * (span.c1 - span.c0 + 1);
      onEdit(
        [...(cells.length ? [{ kind: "setCells" as const, cells }] : []), ...more],
        n === 1 ? `${verb} ${rangeLabel(span)}` : `${verb} ${rangeLabel(span)}（${cells.length || n} 格）`,
      );
    },
    [store.patch, onEdit],
  );
  // The fill handle hands every filled cell a copy of its pattern cell (see onFillPattern below): a
  // formula is sent with the cell it came from, so the draft moves its relative references.
  const filling = useRef<{ src: Rectangle; dst: Rectangle; at: number } | null>(null);
  const onCellsEdited = useCallback(
    (items: readonly EditListItem[]) => {
      const fill = filling.current && Date.now() - filling.current.at < 5000 ? filling.current : null;
      filling.current = null;
      const cells: CellEdit[] = [];
      // The series each line of the fill continues (null: it is copied), by column (dragged up or
      // down) or by row (dragged left or right).
      const down = fill ? fill.dst.height > fill.src.height : false;
      const lines = new Map<number, Series | null>();
      const lineSeries = (col: number, r: number): Series | null => {
        if (!fill) return null;
        const key = down ? col : r;
        if (!lines.has(key)) {
          const src: Cell[] = [];
          const n = down ? fill.src.height : fill.src.width;
          for (let i = 0; i < n; i++) {
            const info = down ? cell(fill.src.y + i, col - 1) : cell(r, fill.src.x + i - 1);
            // Not loaded, or a formula (its references move instead): copied.
            if (!info.loaded || info.f) {
              lines.set(key, null);
              return null;
            }
            src.push(info.v);
          }
          lines.set(key, fillSeries(src));
        }
        return lines.get(key)!;
      };
      for (const { location, value } of items) {
        let [col, r] = location;
        if (col === 0) continue;
        // Typed into a merged range: the value is its top-left cell's.
        const m = !fill ? mergeAt(r, col - 1) : undefined;
        if (m) [col, r] = [m.c0 + 1, m.r0];
        const text = value.kind === GridCellKind.Text ? value.data : String((value as { data?: unknown }).data ?? "");
        let parsed = parseInput(text);
        const inFill = fill && col >= fill.dst.x && col < fill.dst.x + fill.dst.width && r >= fill.dst.y && r < fill.dst.y + fill.dst.height;
        const series = inFill ? lineSeries(col, r) : null;
        if (fill && series) parsed = { v: series(down ? r - fill.src.y : col - fill.src.x) };
        else if (parsed.f && inFill) {
          // As the grid picks the pattern cell: tiled from the destination's corner.
          const from = { r: fill.src.y + ((r - fill.dst.y) % fill.src.height), c: fill.src.x + ((col - fill.dst.x) % fill.src.width) - 1 };
          cells.push({ r, c: col - 1, ...parsed, from });
          continue;
        }
        const cur = cell(r, col - 1);
        if (cur.loaded && sameInput(cur, parsed)) continue; // unchanged
        cells.push({ r, c: col - 1, ...parsed });
      }
      commitCells(cells, fill ? "填充" : undefined);
      return true;
    },
    [cell, commitCells, mergeAt],
  );

  // Pasted here rather than by the grid, which drops whatever falls past the rows and columns it shows
  // (only PAD_ROWS / PAD_COLS past the data): the sheet grows to hold the whole block, as in Excel.
  const onPaste = useCallback(
    ([col, r0]: Item, values: readonly (readonly string[])[]) => {
      if (!editable) return false;
      const c0 = Math.max(0, col - 1);
      // Copied from a sheet here: formulas move (unless cut) and formatting comes along.
      const block = copiedBlock(values);
      const cells: CellEdit[] = [];
      for (let i = 0; i < values.length && r0 + i < MAX_ROWS; i++) {
        const row = values[i]!;
        for (let j = 0; j < row.length && c0 + j < MAX_COLS; j++) {
          const parsed = parseInput(row[j]!);
          if (parsed.f && block && !block.cut) {
            cells.push({ r: r0 + i, c: c0 + j, ...parsed, from: { r: block.r0 + i, c: block.c0 + j } });
            continue;
          }
          const cur = cell(r0 + i, c0 + j);
          if (cur.loaded && sameInput(cur, parsed)) continue;
          cells.push({ r: r0 + i, c: c0 + j, ...parsed });
        }
      }
      const formats = block
        ? pasteFormats(
            block,
            r0,
            c0,
            (r, c) => {
              const info = cell(r, c);
              return info.loaded ? info.style : null;
            },
            (r, c) => r < MAX_ROWS && c < MAX_COLS,
          )
        : [];
      commitCells(cells, "粘贴", formats);
      // Cut cells are moved once, as in Excel: pasting again pastes the text only.
      if (block?.cut) rememberCopy(null);
      return false;
    },
    [editable, cell, commitCells],
  );

  // ---- selection (controlled: Glide needs this when we also listen to changes)
  const [gridSelection, setGridSelection] = useState<GridSelection>({
    columns: CompactSelection.empty(),
    rows: CompactSelection.empty(),
  });
  const selection = useMemo<SheetSelection | null>(() => {
    if (gridSelection.columns.length > 0) {
      const c0 = Math.max(0, gridSelection.columns.first()! - 1);
      const c1 = Math.max(0, gridSelection.columns.last()! - 1);
      return { r0: 0, r1: Math.max(0, rowCount - 1), c0, c1 };
    }
    if (gridSelection.rows.length > 0) {
      return { r0: gridSelection.rows.first()!, r1: gridSelection.rows.last()!, c0: 0, c1: Math.max(0, colCount - 1) };
    }
    const range = gridSelection.current?.range;
    if (!range) return null;
    const r0 = range.y;
    const r1 = range.y + range.height - 1;
    if (range.x === 0 && range.width === 1) return { r0, r1: Math.min(r1, displayRows - 1), c0: 0, c1: Math.max(0, colCount - 1) };
    return { r0, r1, c0: Math.max(0, range.x - 1), c1: Math.max(0, range.x + range.width - 2) };
  }, [gridSelection, rowCount, colCount, displayRows]);

  const lastSent = useRef<string>("");
  /** The selection whose chip the user dismissed: not sent again until the grid selection changes. */
  // Held as the grid's own selection: the range derived from it is a new object whenever the row
  // count changes (the AI starting or finishing), which must not bring a dismissed chip back.
  const dismissed = useRef<GridSelection | null>(null);
  const gridSelectionNow = useRef(gridSelection);
  gridSelectionNow.current = gridSelection;

  // ---- what is copied or cut here, for pasting it back with formulas and formatting (see sheetClipboard)
  useEffect(() => {
    const onCopy = (cut: boolean) => () => {
      if (!gridBox.current?.contains(document.activeElement)) return;
      const range = gridSelectionNow.current.current?.range;
      // Only a block of cells (row numbers, whole rows or columns, a huge block: pasted as values).
      if (!range || range.x === 0 || range.width * range.height > 100_000) return rememberCopy(null);
      const raws: string[][] = [];
      const styles: (CellStyle | undefined)[][] = [];
      for (let r = range.y; r < range.y + range.height; r++) {
        const rawRow: string[] = [];
        const styleRow: (CellStyle | undefined)[] = [];
        for (let c = range.x - 1; c < range.x - 1 + range.width; c++) {
          const info = cell(r, c);
          if (!info.loaded) return rememberCopy(null);
          rawRow.push(info.f ? displayFormula(info.f) : info.v === null ? "" : String(info.v));
          styleRow.push(info.style);
        }
        raws.push(rawRow);
        styles.push(styleRow);
      }
      rememberCopy({ r0: range.y, c0: range.x - 1, raws, styles, cut });
    };
    const copy = onCopy(false);
    const cut = onCopy(true);
    window.addEventListener("copy", copy);
    window.addEventListener("cut", cut);
    return () => {
      window.removeEventListener("copy", copy);
      window.removeEventListener("cut", cut);
    };
  }, [cell]);

  // ---- going to a selection referenced in the chat
  const gridRef = useRef<DataEditorRef>(null);
  /** The filter list open for a column, where it shows. */
  const [filtering, setFiltering] = useState<{ col: number; x: number; y: number } | null>(null);
  const closeFilter = useCallback(() => setFiltering(null), []);
  /** The find bar is open (`replace`: opened for replacing). */
  const [finding, setFinding] = useState<{ replace: boolean; n: number } | null>(null);
  /** Select one cell and scroll it into view. */
  const goTo = useCallback((r: number, c: number) => {
    setGridSelection({
      columns: CompactSelection.empty(),
      rows: CompactSelection.empty(),
      current: { cell: [c + 1, r], range: { x: c + 1, y: r, width: 1, height: 1 }, rangeStack: [] },
    });
    requestAnimationFrame(() => gridRef.current?.scrollTo(c + 1, r, "both", 0, 0, { hAlign: "center", vAlign: "center" }));
  }, []);
  const revealed = useRef<number | null>(null);
  useEffect(() => {
    if (!reveal || revealed.current === reveal.n) return;
    revealed.current = reveal.n;
    const { r0, r1, c0, c1 } = reveal.sel;
    const y0 = Math.min(r0, Math.max(0, rowCount - 1));
    const y1 = Math.min(r1, Math.max(0, rowCount - 1));
    const x = Math.min(c0, Math.max(0, colCount - 1)) + 1;
    const width = Math.max(1, Math.min(c1, colCount - 1) - c0 + 1);
    setGridSelection({
      columns: CompactSelection.empty(),
      rows: CompactSelection.empty(),
      current: { cell: [x, y0], range: { x, y: y0, width, height: y1 - y0 + 1 }, rangeStack: [] },
    });
    requestAnimationFrame(() => gridRef.current?.scrollTo(x, y0, "both", 0, 0, { hAlign: "start", vAlign: "center" }));
    onRevealed?.();
  }, [reveal, rowCount, colCount, onRevealed]);
  // The parent dropped what was sent (the chip's ×): selecting the same range again must send it again.
  useEffect(() => {
    if (selected || !lastSent.current) return;
    dismissed.current = gridSelectionNow.current;
    lastSent.current = "";
  }, [selected]);
  useEffect(() => {
    const key = selection ? rangeLabel(selection) : "";
    if (key === lastSent.current || (selection && gridSelectionNow.current === dismissed.current)) return;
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

  /**
   * Whether clearing `span` would change anything: false only when every cell in it is loaded and
   * empty (a big or not-yet-loaded range counts as having content).
   */
  const hasContent = (span: SheetSelection) => {
    if ((span.r1 - span.r0 + 1) * (span.c1 - span.c0 + 1) > 5000) return true;
    for (let r = span.r0; r <= span.r1; r++)
      for (let c = span.c0; c <= span.c1; c++) {
        const info = cell(r, c);
        if (!info.loaded || info.v !== null || info.f) return true;
      }
    return false;
  };

  /**
   * Hidden rows / columns a 取消隐藏 on `span` shows: those inside it and right next to it (as in
   * Excel, selecting the rows around hidden ones and unhiding shows them).
   */
  const hiddenIn = (axis: "row" | "col", span: SheetSelection) => {
    const set = axis === "row" ? rowsHidden : colsHidden;
    const [a, b] = axis === "row" ? [span.r0, span.r1] : [span.c0, span.c1];
    const out: number[] = [];
    for (let i = a - 1; i >= 0 && set.has(i); i--) out.push(i);
    for (let i = a; i <= b; i++) if (set.has(i)) out.push(i);
    for (let i = b + 1; set.has(i); i++) out.push(i);
    return out.sort((x, y) => x - y);
  };

  /** The rows / columns a menu acts on: the selection when the click was inside it, else what was clicked. */
  const menuSpan = (m: Menu) => {
    const inRows = selection && m.r !== null && m.r >= selection.r0 && m.r <= selection.r1;
    const inCols = selection && m.c !== null && m.c >= selection.c0 && m.c <= selection.c1;
    return {
      r0: inRows || m.r === null ? (selection?.r0 ?? 0) : m.r,
      r1: inRows || m.r === null ? (selection?.r1 ?? 0) : m.r,
      c0: inCols || m.c === null ? (selection?.c0 ?? 0) : m.c,
      c1: inCols || m.c === null ? (selection?.c1 ?? 0) : m.c,
    };
  };

  function runMenu(action: string) {
    if (!menu) return;
    const s = menuSpan(menu);
    const nr = s.r1 - s.r0 + 1;
    const nc = s.c1 - s.c0 + 1;
    setMenu(null);
    if (action === "pin") return onPin?.();
    if (!onEdit) return;
    switch (action) {
      case "rowAbove":
        return onEdit([{ kind: "insertRows", at: s.r0, count: nr }], `插入 ${nr} 行`);
      case "rowBelow":
        return onEdit([{ kind: "insertRows", at: s.r1 + 1, count: nr }], `插入 ${nr} 行`);
      case "rowDelete":
        return onEdit([{ kind: "deleteRows", at: s.r0, count: nr }], nr > 1 ? `删除第 ${s.r0 + 1}-${s.r1 + 1} 行` : `删除第 ${s.r0 + 1} 行`);
      case "colLeft":
        return onEdit([{ kind: "insertCols", at: s.c0, count: nc }], `插入 ${nc} 列`);
      case "colRight":
        return onEdit([{ kind: "insertCols", at: s.c1 + 1, count: nc }], `插入 ${nc} 列`);
      case "colDelete":
        return onEdit([{ kind: "deleteCols", at: s.c0, count: nc }], nc > 1 ? `删除 ${colLetter(s.c0)}-${colLetter(s.c1)} 列` : `删除 ${colLetter(s.c0)} 列`);
      case "clear":
        if (!hasContent(s)) return;
        return onEdit([{ kind: "clearRange", ...s }], `清除 ${rangeLabel(s)}`);
      // Sorted by the clicked column: rows below the header (found by the draft), titles above stay.
      case "sortAsc":
      case "sortDesc": {
        const c = menu.c ?? s.c0;
        const desc = action === "sortDesc";
        return onEdit([{ kind: "sortRows", col: c, desc }], `按 ${colLetter(c)} 列${desc ? "降序" : "升序"}排序`);
      }
      case "freezeTop":
        return onEdit([{ kind: "freeze", rows: 1, cols: 0 }], "冻结首行");
      case "unfreeze":
        return onEdit([{ kind: "freeze", rows: 0, cols: 0 }], "取消冻结");
      case "filterCol":
        return setFiltering({ col: menu.c ?? s.c0, x: menu.x, y: menu.y });
      case "clearFilter":
        return onEdit([{ kind: "clearFilter" }], "关闭筛选");
      case "rowHide":
        return onEdit([{ kind: "hideRows", at: s.r0, count: nr, hidden: true }], nr > 1 ? `隐藏第 ${s.r0 + 1}-${s.r1 + 1} 行` : `隐藏第 ${s.r0 + 1} 行`);
      case "colHide":
        return onEdit([{ kind: "hideCols", at: s.c0, count: nc, hidden: true }], nc > 1 ? `隐藏 ${colLetter(s.c0)}-${colLetter(s.c1)} 列` : `隐藏 ${colLetter(s.c0)} 列`);
      case "rowShow":
      case "colShow": {
        const axis = action === "rowShow" ? "row" : "col";
        const list = hiddenIn(axis, s);
        if (!list.length) return;
        return onEdit(
          list.map((i) => ({ kind: axis === "row" ? ("hideRows" as const) : ("hideCols" as const), at: i, count: 1, hidden: false })),
          axis === "row" ? `取消隐藏 ${list.length} 行` : `取消隐藏 ${list.length} 列`,
        );
      }
    }
  }

  // ---- status strip: active cell content, previous value, selection size
  const active = gridSelection.current?.cell;
  const activeInfo = useMemo(() => {
    if (!active || active[0] === 0) return null;
    type Info = { address: string; content: string; old?: string; raw: string; result?: string; cell?: { r: number; c: number } };
    // A merged range is its top-left cell.
    const m = mergeAt(active[1], active[0] - 1);
    const r = m ? m.r0 : active[1];
    const c = m ? m.c0 : active[0] - 1;
    const info = cell(r, c);
    if (!info.loaded) return { address: addr(r, c), content: "加载中…", raw: "" } as Info;
    const { v, f } = info;
    const key = `${r}:${c}`;
    return {
      address: addr(r, c),
      content: f ? `${displayFormula(f)}${v !== null ? `  →  ${formatValue(v)}` : ""}` : formatValue(v),
      old: changed.has(key) ? showOld(changed.get(key) ?? null) : undefined,
      raw: f ? displayFormula(f) : v === null ? "" : String(v),
      result: f && v !== null ? formatValue(v) : undefined,
      cell: { r, c },
    } as Info;
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [active, cell, tick, changed, mergeAt]);

  const activeInvalid = useMemo(() => {
    const at = activeInfo?.cell;
    if (!at || !validations?.length) return undefined;
    const info = cell(at.r, at.c);
    return info.loaded ? violation(validations, at.r, at.c, info.v) : undefined;
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [activeInfo, validations, cell, tick]);

  const commitFormulaBar = useCallback(
    (text: string, target?: { r: number; c: number }) => {
      const at = target ?? activeInfo?.cell;
      if (!at || !editable) return;
      const parsed = parseInput(text);
      const cur = cell(at.r, at.c);
      if (cur.loaded && sameInput(cur, parsed)) return;
      commitCells([{ r: at.r, c: at.c, ...parsed }]);
    },
    [activeInfo, editable, cell, commitCells],
  );

  // ---- formatting (toolbar + ⌘B / ⌘I)
  const activeStyle = useMemo(() => {
    const at = activeInfo?.cell;
    if (!at) return undefined;
    const info = cell(at.r, at.c);
    return info.loaded ? info.style : undefined;
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [activeInfo, cell, tick]);
  const applyFormat = useCallback(
    (style: CellStyle, what: string) => {
      if (!selection || !editable || !onEdit) return;
      // A range picked by hand is formatted as is, empty cells past the data included.
      onEdit([{ kind: "format", ...selection, style, grow: true }], `${what} ${rangeLabel(selection)}`);
    },
    [selection, editable, onEdit],
  );
  const applyBorder = useCallback(
    (kind: BorderKind, label: string) => {
      if (!selection || !editable || !onEdit) return;
      onEdit(borderOps(selection, kind), `${label} ${rangeLabel(selection)}`);
    },
    [selection, editable, onEdit],
  );
  /** The selection overlaps a merged range (the merge button then undoes it). */
  const selectionMerged = useMemo(
    () => !!selection && mergeRects.some((m) => m.r0 <= selection.r1 && m.r1 >= selection.r0 && m.c0 <= selection.c1 && m.c1 >= selection.c0),
    [selection, mergeRects],
  );
  // 合并后居中 as in Excel: merge and center, or undo the merges in the selection.
  const toggleMerge = useCallback(() => {
    if (!selection || !editable || !onEdit) return;
    const label = rangeLabel(selection);
    if (selectionMerged) return onEdit([{ kind: "unmerge", ...selection }], `取消合并 ${label}`);
    if (selection.r0 === selection.r1 && selection.c0 === selection.c1) return;
    const n = (selection.r1 - selection.r0 + 1) * (selection.c1 - selection.c0 + 1);
    if (n > 100_000) return void window.alert("选区太大，不能合并");
    let others = false;
    for (let r = selection.r0; r <= selection.r1 && !others; r++)
      for (let c = selection.c0; c <= selection.c1; c++) {
        if (r === selection.r0 && c === selection.c0) continue;
        const info = cell(r, c);
        if (!info.loaded || info.v !== null || info.f) {
          others = true;
          break;
        }
      }
    if (others && !window.confirm("合并后只保留左上角单元格的内容，其他单元格的内容会被删除。继续合并？")) return;
    onEdit(
      [
        { kind: "merge", ...selection },
        { kind: "format", ...selection, style: { align: "center" }, grow: true },
      ],
      `合并后居中 ${label}`,
    );
  }, [selection, selectionMerged, editable, onEdit, cell]);
  const onGridKeyDown = useCallback(
    (e: { metaKey: boolean; ctrlKey: boolean; shiftKey: boolean; altKey: boolean; key: string; preventDefault: () => void; cancel?: () => void }) => {
      // A key the grid starts editing with (see editOnType in glide's data-editor): hold the keys
      // typed until its editor has focus (see typeAhead.ts).
      if (editable && !e.metaKey && !e.ctrlKey && e.key.length === 1 && /[ -~]/.test(e.key) && gridBox.current) startTypeAhead(gridBox.current);
      if (!(e.metaKey || e.ctrlKey) || e.shiftKey || e.altKey) return;
      const k = e.key.toLowerCase();
      if (k === "f") {
        setFinding({ replace: false, n: Date.now() });
        e.preventDefault();
        e.cancel?.();
        return;
      }
      if (!editable) return;
      if (k === "b") applyFormat({ bold: !activeStyle?.bold }, activeStyle?.bold ? "取消加粗" : "加粗");
      else if (k === "i") applyFormat({ italic: !activeStyle?.italic }, activeStyle?.italic ? "取消斜体" : "斜体");
      else return;
      e.preventDefault();
      e.cancel?.();
    },
    [editable, applyFormat, activeStyle],
  );

  const frozenRows = Math.min(freeze?.rows ?? 0, rowCount);
  const frozenCols = Math.min(freeze?.cols ?? 0, dataCols);
  // Glide can freeze columns but not leading rows: frozen rows are drawn as an overlay under the
  // column header once the grid scrolls, following horizontal scrolling.
  const gridBox = useRef<HTMLDivElement>(null);
  // Enter / Tab in the cell editor wait for the editor's own pending work (see typeAhead.ts).
  useEffect(() => (editable ? guardEditorKeys(() => gridBox.current) : undefined), [editable]);
  // An edit that didn't apply: forget the value patch() showed for it.
  const firstFailed = useRef(failedEdits);
  useEffect(() => {
    if (failedEdits !== firstFailed.current) store.invalidate();
  }, [failedEdits, store.invalidate]);
  // Before a save or export: the value being typed in the cell editor or the formula bar goes in first.
  useEffect(() => {
    if (!commitRef) return;
    const commit = async () => {
      const el = document.activeElement;
      if (el instanceof HTMLInputElement && el.hasAttribute("data-formula-bar")) el.blur(); // its blur commits
      else await commitOpenEditor();
    };
    commitRef.current = commit;
    return () => {
      if (commitRef.current === commit) commitRef.current = null;
    };
  }, [commitRef]);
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
  }, [frozenRows, rowCount]);

  return (
    <div className="flex h-full min-h-0 flex-col">
      {editable && <FormatBar style={activeStyle} disabled={!selection} onApply={applyFormat} merged={selectionMerged} onMerge={toggleMerge} onBorder={applyBorder} />}
      {finding && (
        <SheetFindBar
          key={`${docId}:${sheet}`}
          docId={docId}
          sheet={sheet}
          rev={rev}
          editable={editable}
          active={activeInfo?.cell}
          replaceMode={finding.replace}
          onGo={goTo}
          onReplace={(req, label) => onEdit?.([{ kind: "replace", ...req }], label)}
          onClose={() => {
            setFinding(null);
            gridRef.current?.focus();
          }}
        />
      )}
      <FormulaBar
        onFind={() => setFinding({ replace: false, n: Date.now() })}
        address={activeInfo?.address ?? ""}
        raw={activeInfo?.raw ?? ""}
        result={activeInfo?.result}
        target={activeInfo?.cell}
        editable={Boolean(editable && activeInfo?.cell)}
        onCommit={commitFormulaBar}
      />
      <div ref={gridBox} className="relative min-h-0 flex-1">
        <DataEditor
          ref={gridRef}
          columns={columns}
          rows={displayRows}
          getCellContent={getCellContent}
          onVisibleRegionChanged={(r) => setVisible((v) => (v.y === r.y && v.height === r.height ? v : { y: r.y, height: r.height }))}
          rowMarkers="none"
          rowHeight={heights.size ? rowHeight : ROW_PX}
          freezeColumns={1 + frozenCols}
          smoothScrollX
          smoothScrollY
          getCellsForSelection={getCellsForSelection}
          gridSelection={gridSelection}
          onGridSelectionChange={(next) => setGridSelection((prev) => skipHidden(next, prev, rowsHidden, colsHidden, displayRows, dataCols + 1))}
          onCellsEdited={editable ? onCellsEdited : undefined}
          onPaste={editable ? onPaste : false}
          onDelete={() => {
            // One clearRange op instead of an edit per cell (a whole column can be 100k cells).
            if (!editable || !selection || !onEdit) return false;
            const span = { ...selection, r1: Math.min(selection.r1, Math.max(0, rowCount - 1)), c1: Math.min(selection.c1, Math.max(0, colCount - 1)) };
            if (span.r0 > span.r1 || span.c0 > span.c1 || !hasContent(span)) return false;
            const n = (span.r1 - span.r0 + 1) * (span.c1 - span.c0 + 1);
            if (n <= 5000) {
              const cells: CellEdit[] = [];
              for (let r = span.r0; r <= span.r1; r++) for (let c = span.c0; c <= span.c1; c++) cells.push({ r, c, v: null });
              store.patch(cells);
            }
            onEdit([{ kind: "clearRange", ...span }], `清除 ${rangeLabel(span)}`);
            return false;
          }}
          fillHandle={editable}
          onFillPattern={(e) => (filling.current = { src: e.patternSource, dst: e.fillDestination, at: Date.now() })}
          onKeyDown={onGridKeyDown}
          onColumnResize={(col, size) => setWidths((w) => ({ ...w, [col.id ?? ""]: size }))}
          onColumnResizeEnd={(col, size) => {
            const c = Number(col.id);
            if (!editable || !onEdit || !Number.isInteger(c)) return;
            const width = pxToWidth(size);
            if (colWidths?.[c] && Math.abs(colWidths[c]! - width) < 0.01) return;
            onEdit([{ kind: "colWidth", c0: c, c1: c, width }], `调整 ${colLetter(c)} 列宽`);
          }}
          minColumnWidth={MIN_COL_PX}
          maxColumnWidth={MAX_COL_PX}
          onHeaderContextMenu={(col, e) => {
            if ((!onPin && !editable) || col === 0) return;
            e.preventDefault();
            // Right-clicking a column outside the selection selects that column first.
            if (!gridSelection.columns.hasIndex(col))
              setGridSelection({ columns: CompactSelection.fromSingleSelection(col), rows: CompactSelection.empty() });
            setMenu({ x: e.bounds.x + e.localEventX, y: e.bounds.y + e.localEventY, r: null, c: col - 1 });
          }}
          onCellClicked={([col, row], e) => {
            // The filter button at the right of a filter header cell.
            if (!editable || !filter || row !== filter.r0 || col - 1 < filter.c0 || col - 1 > filter.c1) return;
            if (e.localEventX < e.bounds.width - FILTER_BTN - 6) return;
            e.preventDefault(); // no editing of the header cell
            setFiltering({ col: col - 1, x: e.bounds.x + e.bounds.width - 256, y: e.bounds.y + e.bounds.height + 2 });
          }}
          onCellContextMenu={([col, row], e) => {
            if (!onPin && !editable) return;
            if (col === 0 && !editable) return;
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
            setMenu({ x: e.bounds.x + e.localEventX, y: e.bounds.y + e.localEventY, r: row, c: col === 0 ? null : col - 1 });
          }}
          theme={dark ? darkTheme : lightTheme}
          drawCell={drawCell}
          width="100%"
          height="100%"
        />
        {frozenRows > 0 && scroll.top > 0 && (
          <FrozenRows
            count={frozenRows}
            columns={columns}
            fixedCols={1 + frozenCols}
            scrollLeft={scroll.left}
            rowHeight={rowHeight}
            render={(row, col) => getCellContent([col, row])}
            onFilter={editable ? (col, x, y) => setFiltering({ col: col - 1, x: x - 256, y }) : undefined}
            onPick={(col, row) =>
              setGridSelection({
                columns: CompactSelection.empty(),
                rows: CompactSelection.empty(),
                current: { cell: [col, row], range: { x: col, y: row, width: 1, height: 1 }, rangeStack: [] },
              })
            }
          />
        )}
        {filtering && (
          <SheetFilterPopover
            docId={docId}
            sheet={sheet}
            col={filtering.col}
            colName={(() => {
              const h = filter ? cell(filter.r0, filtering.col) : null;
              return h?.loaded && h.v !== null && h.v !== "" ? String(h.v) : `${colLetter(filtering.col)} 列`;
            })()}
            x={filtering.x}
            y={filtering.y}
            onClose={closeFilter}
            onApply={(values) => {
              const col = filtering.col;
              setFiltering(null);
              if (!editable || !onEdit) return;
              onEdit([{ kind: "filter", col, values }], values ? `筛选 ${colLetter(col)} 列` : `清除 ${colLetter(col)} 列的筛选`);
            }}
          />
        )}
        {menu && (
          <div
            className="fixed z-50 max-h-[calc(100vh-16px)] min-w-40 overflow-y-auto rounded-md border bg-popover p-1 text-sm text-popover-foreground shadow-md"
            style={{ left: Math.min(menu.x, window.innerWidth - 200), top: Math.max(8, Math.min(menu.y, window.innerHeight - (editable ? 520 : 60))) }}
            onPointerDown={(e) => e.stopPropagation()}
          >
            {menuItems(menu, Boolean(onPin), editable, Boolean(freeze?.rows || freeze?.cols), { rows: hiddenIn("row", menuSpan(menu)).length > 0, cols: hiddenIn("col", menuSpan(menu)).length > 0 }, Boolean(filter))
              .filter(([k], i, arr) => !(k === "-" && (i === 0 || i === arr.length - 1 || arr[i - 1]![0] === "-")))
              .map(([key, label], i) =>
                key === "-" ? (
                  <div key={`sep${i}`} className="my-1 h-px bg-border" />
                ) : (
                  <button
                    key={key}
                    type="button"
                    className={cn(
                      "flex w-full items-center justify-between gap-4 rounded-sm px-2 py-1.5 text-left hover:bg-accent",
                      key.endsWith("Delete") && "text-destructive",
                    )}
                    onClick={() => runMenu(key)}
                  >
                    {label}
                    {key === "pin" ? (
                      <span className="text-xs text-muted-foreground">{MOD}L</span>
                    ) : key === "rowDelete" || key === "colDelete" ? (
                      (() => {
                        const sp = menuSpan(menu);
                        const n = key === "rowDelete" ? sp.r1 - sp.r0 + 1 : sp.c1 - sp.c0 + 1;
                        return n > 1 ? <span className="text-xs text-muted-foreground">{n}</span> : null;
                      })()
                    ) : null}
                  </button>
                ),
              )}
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
          <span className="min-w-0 truncate">
            {editable
              ? csv
                ? "CSV 文件只存内容：改了格式会转为 .xlsx 保存"
                : "双击或直接输入编辑，右键插入/删除行列"
              : (readOnlyReason ?? "只读预览 · 需要修改请告诉 AI")}
          </span>
        )}
        {(rowsHidden.size > 0 || colsHidden.size > 0) && (
          <span className="ml-auto shrink-0" title="选中隐藏处两侧的行或列，右键「取消隐藏」">
            已隐藏{rowsHidden.size ? ` ${rowsHidden.size} 行` : ""}
            {colsHidden.size ? ` ${colsHidden.size} 列` : ""}
          </span>
        )}
        {selection && (selection.r1 > selection.r0 || selection.c1 > selection.c0) && (
          <span className={cn("shrink-0", !(rowsHidden.size || colsHidden.size) && "ml-auto")}>
            {selection.r1 - selection.r0 + 1} 行 × {selection.c1 - selection.c0 + 1} 列
          </span>
        )}
        {selection && selected && onPin && (
          <button
            type="button"
            title={`加入会话（${MOD}L），可继续选择其他区域或文件`}
            className={cn(
              "flex shrink-0 items-center gap-0.5 rounded px-1.5 py-0.5 text-foreground hover:bg-accent",
              !(selection.r1 > selection.r0 || selection.c1 > selection.c0) && !(rowsHidden.size || colsHidden.size) && "ml-auto",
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

/** Context-menu entries: [action, label]; "-" is a separator. */
function menuItems(
  m: Menu,
  canPin: boolean,
  editable: boolean,
  frozen: boolean,
  hidden: { rows: boolean; cols: boolean },
  filtered: boolean,
): [string, string][] {
  const items: [string, string][] = [];
  if (canPin && (m.c !== null || m.r !== null)) items.push(["pin", "加入会话"]);
  if (!editable) return items;
  if (m.r !== null) items.push(["-", ""], ["rowAbove", "在上方插入行"], ["rowBelow", "在下方插入行"], ["rowDelete", "删除行"], ["rowHide", "隐藏行"]);
  if (m.r !== null && hidden.rows) items.push(["rowShow", "取消隐藏行"]);
  if (m.c !== null) items.push(["-", ""], ["colLeft", "在左侧插入列"], ["colRight", "在右侧插入列"], ["colDelete", "删除列"], ["colHide", "隐藏列"]);
  if (m.c !== null && hidden.cols) items.push(["colShow", "取消隐藏列"]);
  items.push(["-", ""], ["clear", "清除内容"]);
  if (m.c !== null) items.push(["-", ""], ["sortAsc", "按此列升序排序"], ["sortDesc", "按此列降序排序"], ["filterCol", "按此列筛选…"]);
  if (filtered) items.push(["clearFilter", "关闭筛选"]);
  items.push(["-", ""]);
  items.push(["freezeTop", "冻结首行"]);
  if (frozen) items.push(["unfreeze", "取消冻结"]);
  return items;
}

/** Address box + raw cell content (formulas as "=..."); editable like Excel's formula bar. */
function FormulaBar({
  address,
  raw,
  result,
  target,
  editable,
  onCommit,
  onFind,
}: {
  onFind: () => void;
  address: string;
  raw: string;
  result?: string;
  /** The cell it edits. */
  target?: { r: number; c: number };
  editable: boolean;
  onCommit: (text: string, target?: { r: number; c: number }) => void;
}) {
  const [text, setText] = useState(raw);
  const [focused, setFocused] = useState(false);
  /** The cell and content when focus came: leaving the field commits a change to that cell (as Excel does). */
  const editing = useRef<{ target?: { r: number; c: number }; raw: string } | null>(null);
  // Follow the active cell unless the user is typing here.
  useEffect(() => {
    if (!focused) setText(raw);
  }, [raw, focused]);
  return (
    <div className="flex h-8 shrink-0 items-center gap-2 border-b px-2 text-xs">
      <span className="w-20 shrink-0 truncate rounded border bg-muted/40 px-1.5 py-0.5 text-center font-mono text-muted-foreground">
        {address || " "}
      </span>
      <span className="shrink-0 font-serif italic text-muted-foreground">fx</span>
      <input
        data-formula-bar
        data-own-undo
        readOnly={!editable}
        className="h-6 min-w-0 flex-1 bg-transparent font-mono outline-none placeholder:text-muted-foreground/60"
        value={text}
        placeholder={editable ? "输入值或以 = 开头的公式，回车确认" : ""}
        spellCheck={false}
        onFocus={() => {
          setFocused(true);
          editing.current = { target, raw };
        }}
        onBlur={() => {
          const was = editing.current;
          editing.current = null;
          setFocused(false);
          setText(raw);
          if (was && editable && text !== was.raw) onCommit(text, was.target);
        }}
        onChange={(e) => setText(e.target.value)}
        onKeyDown={(e) => {
          if (!editable) return;
          if (e.key === "Enter" && !e.nativeEvent.isComposing) {
            e.preventDefault();
            const was = editing.current;
            editing.current = null;
            onCommit(text, was?.target);
            (e.target as HTMLInputElement).blur();
          } else if (e.key === "Escape") {
            editing.current = null;
            setText(raw);
            (e.target as HTMLInputElement).blur();
          }
        }}
      />
      {result !== undefined && !(focused && editable) && <span className="max-w-[40%] shrink-0 truncate text-muted-foreground">= {result}</span>}
      <button type="button" title={`查找和替换（${MOD}F）`} className="shrink-0 rounded p-0.5 text-muted-foreground hover:bg-accent" onClick={onFind}>
        <Search className="size-3.5" />
      </button>
    </div>
  );
}

const FONT_SIZES = [8, 9, 10, 11, 12, 14, 16, 18, 20, 24, 28, 36, 48];
const COLORS = ["000000", "595959", "C00000", "E36C09", "BF8F00", "00B050", "0070C0", "7030A0"];
const FILLS = ["FFF2CC", "FCE4D6", "E2EFDA", "DDEBF7", "EDE7F6", "F2F2F2", "FFFF00", "FFC7CE"];
const NUM_FORMATS: [string, string][] = [
  // General (not null): also removes a number format saved in the file.
  ["常规", "General"],
  ["数值 0.00", "0.00"],
  ["千分位 1,234", "#,##0"],
  ["千分位 1,234.00", "#,##0.00"],
  ["百分比 12%", "0%"],
  ["百分比 12.34%", "0.00%"],
  ["货币 ¥1,234.00", "¥#,##0.00"],
  ["日期 2026-01-31", "yyyy-mm-dd"],
];

/** Formatting toolbar acting on the current selection. */
function FormatBar({
  style,
  disabled,
  onApply,
  merged,
  onMerge,
  onBorder,
}: {
  style?: CellStyle;
  disabled: boolean;
  onApply: (s: CellStyle, what: string) => void;
  onBorder: (kind: BorderKind, label: string) => void;
  /** The selection has merged cells: the merge button undoes them. */
  merged: boolean;
  onMerge: () => void;
}) {
  const [open, setOpen] = useState<"color" | "fill" | "border" | null>(null);
  useEffect(() => {
    if (!open) return;
    const close = () => setOpen(null);
    window.addEventListener("pointerdown", close);
    window.addEventListener("blur", close);
    return () => {
      window.removeEventListener("pointerdown", close);
      window.removeEventListener("blur", close);
    };
  }, [open]);
  const btn = (active: boolean) =>
    cn("flex size-6 items-center justify-center rounded hover:bg-accent disabled:opacity-40 [&_svg]:size-3.5", active && "bg-accent text-foreground");
  const swatches = (kind: "color" | "fill") => (
    <div
      className="absolute top-7 left-0 z-50 grid w-max grid-cols-4 gap-1 rounded-md border bg-popover p-1.5 shadow-md"
      onPointerDown={(e) => e.stopPropagation()}
    >
      {(kind === "color" ? COLORS : FILLS).map((c) => (
        <button
          key={c}
          type="button"
          aria-label={`#${c}`}
          className="size-5 rounded border"
          style={{ background: `#${c}` }}
          onClick={() => {
            setOpen(null);
            onApply(kind === "color" ? { color: c } : { fill: c }, kind === "color" ? "文字颜色" : "填充色");
          }}
        />
      ))}
      <button
        type="button"
        className="col-span-4 rounded px-1 py-0.5 text-left text-xs hover:bg-accent"
        onClick={() => {
          setOpen(null);
          onApply(kind === "color" ? { color: "auto" } : { fill: "none" }, kind === "color" ? "清除文字颜色" : "清除填充色");
        }}
      >
        {kind === "color" ? "默认颜色" : "无填充"}
      </button>
    </div>
  );
  return (
    // Wraps onto a second line when the preview is narrow (the controls keep their size).
    <div className="flex min-h-8 shrink-0 flex-wrap items-center gap-0.5 border-b px-2 py-0.5 text-muted-foreground [&>*]:shrink-0">
      <button type="button" title={`加粗（${MOD}B）`} disabled={disabled} className={btn(Boolean(style?.bold))} onClick={() => onApply({ bold: !style?.bold }, style?.bold ? "取消加粗" : "加粗")}>
        <Bold />
      </button>
      <button type="button" title={`斜体（${MOD}I）`} disabled={disabled} className={btn(Boolean(style?.italic))} onClick={() => onApply({ italic: !style?.italic }, style?.italic ? "取消斜体" : "斜体")}>
        <Italic />
      </button>
      <div className="relative">
        <button type="button" title="文字颜色" disabled={disabled} className={btn(false)} onPointerDown={(e) => e.stopPropagation()} onClick={() => setOpen(open === "color" ? null : "color")}>
          <Baseline style={hexOf(style?.color) ? { color: `#${style!.color}` } : undefined} />
        </button>
        {open === "color" && swatches("color")}
      </div>
      <div className="relative">
        <button type="button" title="填充色" disabled={disabled} className={btn(false)} onPointerDown={(e) => e.stopPropagation()} onClick={() => setOpen(open === "fill" ? null : "fill")}>
          <PaintBucket style={hexOf(style?.fill) ? { color: `#${style!.fill}` } : undefined} />
        </button>
        {open === "fill" && swatches("fill")}
      </div>
      <span className="mx-1 h-4 w-px bg-border" />
      {(
        [
          ["left", AlignLeft, "左对齐"],
          ["center", AlignCenter, "居中"],
          ["right", AlignRight, "右对齐"],
        ] as const
      ).map(([a, Icon, label]) => (
        <button
          key={a}
          type="button"
          title={label}
          disabled={disabled}
          className={btn(style?.align === a)}
          // Clicking the active alignment goes back to general, removing a saved alignment too.
          onClick={() => onApply({ align: style?.align === a ? "general" : a }, style?.align === a ? `取消${label}` : label)}
        >
          <Icon />
        </button>
      ))}
      <button type="button" title="自动换行" disabled={disabled} className={btn(Boolean(style?.wrap))} onClick={() => onApply({ wrap: !style?.wrap }, style?.wrap ? "取消自动换行" : "自动换行")}>
        <WrapText />
      </button>
      <span className="mx-1 h-4 w-px bg-border" />
      <select
        title="数字格式"
        disabled={disabled}
        className="h-6 rounded bg-transparent px-1 text-xs outline-none hover:bg-accent disabled:opacity-40"
        value={style?.numFmt && style.numFmt !== "General" ? style.numFmt : "General"}
        onChange={(e) => {
          const fmt = NUM_FORMATS.find(([, f]) => f === e.target.value);
          if (fmt) onApply({ numFmt: fmt[1] }, `数字格式「${fmt[0].split(" ")[0]}」`);
        }}
      >
        {NUM_FORMATS.map(([label, f]) => (
          <option key={label} value={f}>
            {label}
          </option>
        ))}
        {style?.numFmt && !NUM_FORMATS.some(([, f]) => f === style.numFmt) && <option value={style.numFmt}>{style.numFmt}</option>}
      </select>
      <span className="mx-1 h-4 w-px bg-border" />
      <select
        title="字号"
        disabled={disabled}
        className="h-6 rounded bg-transparent px-1 text-xs outline-none hover:bg-accent disabled:opacity-40"
        value={String(style?.fontSize ?? 11)}
        onChange={(e) => onApply({ fontSize: Number(e.target.value) }, `字号 ${e.target.value}`)}
      >
        {[...new Set([...FONT_SIZES, style?.fontSize ?? 11])]
          .sort((a, b) => a - b)
          .map((n) => (
            <option key={n} value={String(n)}>
              {n}
            </option>
          ))}
      </select>
      <div className="relative">
        <button type="button" title="边框" disabled={disabled} className={btn(false)} onPointerDown={(e) => e.stopPropagation()} onClick={() => setOpen(open === "border" ? null : "border")}>
          <Grid2x2 />
        </button>
        {open === "border" && (
          <div className="absolute top-7 left-0 z-50 w-max rounded-md border bg-popover p-1 text-xs shadow-md" onPointerDown={(e) => e.stopPropagation()}>
            {BORDER_KINDS.map(([kind, label]) => (
              <button
                key={kind}
                type="button"
                className="block w-full rounded px-2 py-1 text-left hover:bg-accent"
                onClick={() => {
                  setOpen(null);
                  onBorder(kind, label);
                }}
              >
                {label}
              </button>
            ))}
          </div>
        )}
      </div>
      <button type="button" title={merged ? "取消合并单元格" : "合并后居中"} disabled={disabled} className={btn(merged)} onClick={onMerge}>
        {merged ? <TableCellsSplit /> : <TableCellsMerge />}
      </button>
      <button type="button" title="清除格式" disabled={disabled} className={btn(false)} onClick={() => onApply({ clear: true }, "清除格式")}>
        <RemoveFormatting />
      </button>
    </div>
  );
}

/** Frozen top rows, drawn over the scrolled grid just below the column header. */
function FrozenRows({
  count,
  columns,
  fixedCols,
  scrollLeft,
  rowHeight,
  render,
  onPick,
  onFilter,
}: {
  count: number;
  columns: GridColumn[];
  fixedCols: number;
  scrollLeft: number;
  rowHeight: (row: number) => number;
  render: (row: number, col: number) => GridCell;
  onPick: (col: number, row: number) => void;
  /** A filter button was clicked: its column (grid index) and the button's bottom-right corner. */
  onFilter?: (col: number, x: number, y: number) => void;
}) {
  const HEADER_H = 36;
  const tops: number[] = [];
  for (let r = 0, y = 0; r <= count; r++) {
    tops[r] = y;
    y += r < count ? rowHeight(r) : 0;
  }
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
          top: tops[row],
          height: rowHeight(row),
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
        {decorations.get(cell)?.filterBtn && onFilter && (
          <button
            type="button"
            aria-label="筛选"
            className={cn(
              "absolute right-1 flex size-4 items-center justify-center rounded border text-[9px] leading-none",
              decorations.get(cell)?.filterBtn === "on" ? "border-primary bg-primary text-primary-foreground" : "bg-background text-muted-foreground",
            )}
            onPointerDown={(e) => e.stopPropagation()}
            onClick={(e) => {
              const b = (e.currentTarget as HTMLElement).getBoundingClientRect();
              onFilter(col, b.right, b.bottom + 2);
            }}
          >
            ▾
          </button>
        )}
      </div>
    );
  };
  return (
    <div
      className="pointer-events-auto absolute right-3 left-0 overflow-hidden shadow-[0_2px_4px_rgba(0,0,0,0.08)]"
      style={{ top: HEADER_H, height: tops[count] }}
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
