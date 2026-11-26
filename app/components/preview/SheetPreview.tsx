import "@glideapps/glide-data-grid/dist/index.css";
import {
  CompactSelection,
  DataEditor,
  GridCellKind,
  type EditListItem,
  type GridCell,
  type GridColumn,
  type GetCellsThunk,
  type GridSelection,
  type Item,
  type Rectangle,
  type Theme,
} from "@glideapps/glide-data-grid";
import { useCallback, useEffect, useMemo, useRef, useState } from "react";
import { AlignCenter, AlignLeft, AlignRight, Baseline, Bold, Highlighter, Italic, ListChecks, PaintBucket, RemoveFormatting, Snowflake } from "lucide-react";
import { bridge, type Cell, type CellStyle, type ConditionalFormat, type DataValidation, type SheetDiff } from "@/lib/bridge";
import { useIsDark } from "@/lib/useIsDark";
import { cn } from "@/lib/utils";

export type CellEdit = { r: number; c: number; v: Cell; f?: string };
export type StructureOp =
  | { kind: "insertRows" | "deleteRows" | "insertCols" | "deleteCols"; at: number; count: number }
  | { kind: "clearRange"; r0: number; r1: number; c0: number; c1: number }
  | { kind: "sortRows"; col: number; desc: boolean }
  | { kind: "format"; r0: number; r1: number; c0: number; c1: number; style: CellStyle }
  | { kind: "freeze"; rows: number; cols: number }
  | ({ kind: "addConditional"; r0: number; r1: number; c0: number; c1: number; rule: ConditionalRule })
  | { kind: "clearConditional"; r0: number; r1: number; c0: number; c1: number }
  | { kind: "addValidation"; r0: number; r1: number; c0: number; c1: number; rule: DataValidation["rule"] }
  | { kind: "clearValidation"; r0: number; r1: number; c0: number; c1: number };
type ConditionalRule = Pick<ConditionalFormat, "when" | "style">;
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
  editable: boolean;
  onEdit: (cells: CellEdit[], label: string) => void;
  onStructure: (op: StructureOp, label: string) => void;
  onSelectionChange: (sel: SheetSelection | null) => void;
  /** "Ask AI about this column": c is 0-based. */
  onAskColumn?: (c: number) => void;
};

const UNDO_KEY = (bridge ? bridge.platform === "darwin" : /mac/i.test(navigator.platform)) ? "⌘Z" : "Ctrl+Z";
const PAD_ROWS = 50;
const PAD_COLS = 5;
const FONT = "-apple-system, BlinkMacSystemFont, 'Segoe UI', 'PingFang SC', 'Microsoft YaHei UI', 'Microsoft YaHei', sans-serif";

const darkTheme: Partial<Theme> = {
  accentColor: "#8c96ff",
  accentLight: "rgba(202, 206, 255, 0.15)",
  textDark: "#ededed",
  textMedium: "#b8b8b8",
  textLight: "#a0a0a0",
  textBubble: "#ffffff",
  bgIconHeader: "#b8b8b8",
  fgIconHeader: "#000000",
  textHeader: "#a1a1a1",
  textHeaderSelected: "#000000",
  bgCell: "#171717",
  bgCellMedium: "#202020",
  bgHeader: "#1f1f1f",
  bgHeaderHasFocus: "#2a2a2a",
  bgHeaderHovered: "#2a2a2a",
  bgBubble: "#212121",
  bgBubbleSelected: "#000000",
  bgSearchResult: "#423c24",
  borderColor: "rgba(225,225,225,0.12)",
  drilldownBorder: "rgba(225,225,225,0.4)",
  linkColor: "#4F5DFF",
  headerFontStyle: "600 12px",
  baseFontStyle: "13px",
  fontFamily: FONT,
};
const lightTheme: Partial<Theme> = { headerFontStyle: "600 12px", baseFontStyle: "13px", fontFamily: FONT };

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

/** Common number formats: [prefix]#,##0[.00][%] (currency symbols, thousands, decimals, percent). */
function applyNumFmt(v: number, fmt: string): string | undefined {
  const m = /^"?([^#0"]*)"?([#,0]+)(?:\.(0+))?(%?)$/.exec(fmt.split(";")[0]!.trim());
  if (!m) return undefined;
  const [, prefix = "", int = "", dec = "", pct] = m;
  const x = pct ? v * 100 : v;
  const body = x.toLocaleString("en-US", {
    minimumFractionDigits: dec.length,
    maximumFractionDigits: dec.length,
    useGrouping: int.includes(","),
  });
  return `${prefix.replace(/\\/g, "")}${body}${pct ?? ""}`;
}

function formatValue(v: Cell, numFmt?: string): string {
  if (v === null) return "";
  if (typeof v === "number" && numFmt) {
    const out = applyNumFmt(v, numFmt);
    if (out !== undefined) return out;
  }
  if (typeof v === "number") return v.toLocaleString(undefined, { maximumFractionDigits: 10 });
  if (typeof v === "boolean") return v ? "TRUE" : "FALSE";
  return v;
}

/** Typed text -> cell, the way Excel reads input. */
function parseInput(text: string): { v: Cell; f?: string } {
  const t = text.trim();
  if (t === "") return { v: null };
  if (t.startsWith("=") && t.length > 1) return { v: null, f: t.slice(1) };
  if (/^[-+]?(\d+|\d{1,3}(,\d{3})+)(\.\d+)?$/.test(t)) return { v: Number(t.replace(/,/g, "")) };
  if (/^(true|false)$/i.test(t)) return { v: t.toLowerCase() === "true" };
  return { v: text };
}

/** Previous value for the status line; quoted when whitespace is what changed. */
function showOld(v: Cell): string {
  if (v === null || v === "") return "（空）";
  if (typeof v === "string" && v !== v.trim()) return JSON.stringify(v);
  return formatValue(v);
}

/** Rows are fetched in chunks as they scroll into view; far-away chunks are evicted. */
const CHUNK = 500;
const MAX_CHUNKS = 200;
type Chunk = { rev: string; rows: Cell[][]; formulas: Map<string, string>; styles: Map<string, CellStyle> };
type CellInfo = { loaded: false } | { loaded: true; v: Cell; f: string | undefined; style: CellStyle | undefined };

function toChunks(
  from: number,
  rows: Cell[][],
  formulas: [number, number, string][],
  styles: [number, number, CellStyle][],
  rev: string,
  rowCount: number,
) {
  const out = new Map<number, Chunk>();
  for (let start = from; start < from + rows.length; start += CHUNK) {
    const idx = Math.floor(start / CHUNK);
    const slice = rows.slice(start - from, start - from + CHUNK);
    // Only keep complete chunks (or the last one), so a partial window is never mistaken for a full chunk.
    if (start % CHUNK !== 0 || (slice.length < CHUNK && start + slice.length < rowCount)) continue;
    out.set(idx, { rev, rows: slice, formulas: new Map(), styles: new Map() });
  }
  // Tolerate responses without these lists (e.g. a renderer newer than the main process in dev).
  for (const [r, c, f] of formulas ?? []) out.get(Math.floor(r / CHUNK))?.formulas.set(`${r}:${c}`, f);
  for (const [r, c, st] of styles ?? []) out.get(Math.floor(r / CHUNK))?.styles.set(`${r}:${c}`, st);
  return out;
}

function useRowStore(p: Pick<Props, "docId" | "sheet" | "rev" | "initialRows" | "initialFormulas" | "initialStyles" | "rowCount">) {
  const chunks = useRef(new Map<number, Chunk>());
  const inflight = useRef(new Map<string, Promise<void>>());
  const [tick, setTick] = useState(0);
  const latest = useRef(p);
  latest.current = p;

  // Seed (or refresh) the first window synchronously when a new preview arrives; other chunks
  // keep showing their previous content until they are re-fetched.
  const seeded = useRef<string | null>(null);
  if (seeded.current !== p.rev) {
    seeded.current = p.rev;
    for (const [idx, ch] of toChunks(0, p.initialRows, p.initialFormulas, p.initialStyles, p.rev, p.rowCount)) chunks.current.set(idx, ch);
  }

  const fetchChunk = useCallback((idx: number): Promise<void> => {
    const { docId, sheet, rev } = latest.current;
    const key = `${rev}:${idx}`;
    const existing = inflight.current.get(key);
    if (existing) return existing;
    const job = (async () => {
      try {
        const res = await bridge!.rows(docId, sheet, idx * CHUNK, (idx + 1) * CHUNK);
        const got = toChunks(res.from, res.rows, res.formulas, res.styles, res.rev, res.rowCount).get(idx) ?? {
          rev: res.rev,
          rows: [],
          formulas: new Map(),
          styles: new Map(),
        };
        chunks.current.set(idx, got);
        if (chunks.current.size > MAX_CHUNKS) {
          const far = [...chunks.current.keys()].sort((a, b) => Math.abs(b - idx) - Math.abs(a - idx));
          for (const k of far.slice(0, chunks.current.size - MAX_CHUNKS)) chunks.current.delete(k);
        }
        setTick((t) => t + 1);
      } catch {
        // Leave the chunk missing; it is requested again when it scrolls into view.
      } finally {
        inflight.current.delete(key);
      }
    })();
    inflight.current.set(key, job);
    return job;
  }, []);

  /** Make sure rows [r0, r1] are loaded and current. */
  const ensure = useCallback(
    (r0: number, r1: number) => {
      const { rev, rowCount } = latest.current;
      const jobs: Promise<void>[] = [];
      const last = Math.min(r1, rowCount - 1);
      for (let idx = Math.floor(Math.max(0, r0) / CHUNK); idx * CHUNK <= last; idx++) {
        const ch = chunks.current.get(idx);
        if (!ch || ch.rev !== rev) jobs.push(fetchChunk(idx));
      }
      return Promise.all(jobs);
    },
    [fetchChunk],
  );

  const cell = useCallback((r: number, c: number): CellInfo => {
    const idx = Math.floor(r / CHUNK);
    const ch = chunks.current.get(idx);
    if (!ch) return r >= latest.current.rowCount ? { loaded: true, v: null, f: undefined, style: undefined } : { loaded: false };
    const key = `${r}:${c}`;
    return { loaded: true, v: ch.rows[r - idx * CHUNK]?.[c] ?? null, f: ch.formulas.get(key), style: ch.styles.get(key) };
  }, []);

  /** Optimistic local update; the next preview replaces it with the real draft state. */
  const patch = useCallback((cells: CellEdit[]) => {
    for (const x of cells) {
      const idx = Math.floor(x.r / CHUNK);
      let ch = chunks.current.get(idx);
      if (!ch && x.r >= latest.current.rowCount)
        chunks.current.set(idx, (ch = { rev: latest.current.rev, rows: [], formulas: new Map(), styles: new Map() }));
      if (!ch) continue;
      const i = x.r - idx * CHUNK;
      while (ch.rows.length <= i) ch.rows.push([]);
      const row = (ch.rows[i] = [...ch.rows[i]!]);
      row[x.c] = x.v;
      if (x.f) ch.formulas.set(`${x.r}:${x.c}`, x.f);
      else ch.formulas.delete(`${x.r}:${x.c}`);
    }
    setTick((t) => t + 1);
  }, []);

  return { cell, ensure, patch, tick };
}

type Menu = { x: number; y: number; r: number | null; c: number | null };

/** Virtualized (canvas) sheet: edits, change highlights, deleted-row ghosts, context menu. */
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
  editable,
  onEdit,
  onStructure,
  onSelectionChange,
  onAskColumn,
}: Props) {
  const dark = useIsDark();
  const colors = palette(dark, mode);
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

  const dataCols = Math.max(colCount + (editable ? PAD_COLS : 0), 1);
  const displayRows = rowCount + ghosts.length + (editable ? PAD_ROWS : 0);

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
      { id: "#", title: "", width: Math.max(44, String(rowCount + PAD_ROWS).length * 9 + 18) },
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
        allowOverlay: editable,
        readonly: !editable,
        contentAlign: style?.align ?? (typeof v === "number" ? "right" : undefined),
        themeOverride: Object.keys(theme).length ? theme : undefined,
      };
    },
    // tick: re-render when fetched chunks arrive
    // eslint-disable-next-line react-hooks/exhaustive-deps
    [locate, cell, tick, rowCount, changed, addedRows, addedCols, editable, colors, conditional, validations],
  );

  // Copy needs every selected row, including ones never scrolled into view.
  const getCellsForSelection = useCallback(
    (rect: Rectangle): GetCellsThunk => async () => {
      const reals = [];
      for (let y = rect.y; y < rect.y + rect.height; y++) reals.push(toReal(y));
      const known = reals.filter((r): r is number => r !== null);
      if (known.length) await store.ensure(Math.min(...known), Math.max(...known));
      return Array.from({ length: rect.height }, (_, i) =>
        Array.from({ length: rect.width }, (_, j) => getCellContent([rect.x + j, rect.y + i])),
      );
    },
    [toReal, store.ensure, getCellContent],
  );

  const onCellsEdited = useCallback(
    (items: readonly EditListItem[]) => {
      const cells: CellEdit[] = [];
      for (const { location, value } of items) {
        const [col, row] = location;
        const r = toReal(row);
        if (col === 0 || r === null) continue;
        const text = value.kind === GridCellKind.Text ? value.data : String((value as { data?: unknown }).data ?? "");
        const parsed = parseInput(text);
        const cur = cell(r, col - 1);
        if (cur.loaded && parsed.v === cur.v && parsed.f === cur.f) continue; // no-op edit
        cells.push({ r, c: col - 1, ...parsed });
      }
      if (!cells.length) return true;
      const span = {
        r0: Math.min(...cells.map((x) => x.r)),
        r1: Math.max(...cells.map((x) => x.r)),
        c0: Math.min(...cells.map((x) => x.c)),
        c1: Math.max(...cells.map((x) => x.c)),
      };
      store.patch(cells);
      onEdit(cells, cells.length === 1 ? `编辑 ${rangeLabel(span)}` : `编辑 ${rangeLabel(span)}（${cells.length} 格）`);
      return true;
    },
    [toReal, cell, store.patch, onEdit],
  );

  // ---- selection (controlled: Glide needs this when we also listen to changes)
  const [gridSelection, setGridSelection] = useState<GridSelection>({
    columns: CompactSelection.empty(),
    rows: CompactSelection.empty(),
  });
  const selection = useMemo<SheetSelection | null>(() => {
    const maxR = rowCount + PAD_ROWS - 1;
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
      return span ? { r0: span[0], r1: Math.min(span[1], maxR), c0: 0, c1: Math.max(0, colCount - 1) } : null;
    }
    const span = realSpan(range.y, range.y + range.height - 1);
    if (!span) return null;
    return { r0: span[0], r1: span[1], c0: Math.max(0, range.x - 1), c1: Math.max(0, range.x + range.width - 2) };
  }, [gridSelection, toReal, rowCount, colCount]);

  const lastSent = useRef<string>("");
  useEffect(() => {
    const key = selection ? rangeLabel(selection) : "";
    if (key === lastSent.current) return;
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

  const menuSpan = (m: Menu) => {
    const inSel = selection && m.r !== null && m.r >= selection.r0 && m.r <= selection.r1 && (m.c === null || (m.c >= selection.c0 && m.c <= selection.c1));
    const colInSel = selection && m.c !== null && m.c >= selection.c0 && m.c <= selection.c1 && (m.r === null || inSel);
    return {
      r0: inSel ? selection!.r0 : (m.r ?? 0),
      r1: inSel ? selection!.r1 : (m.r ?? 0),
      c0: colInSel ? selection!.c0 : (m.c ?? 0),
      c1: colInSel ? selection!.c1 : (m.c ?? 0),
    };
  };

  function runMenu(action: string) {
    if (!menu) return;
    const s = menuSpan(menu);
    const nr = s.r1 - s.r0 + 1;
    const nc = s.c1 - s.c0 + 1;
    setMenu(null);
    switch (action) {
      case "rowAbove":
        return onStructure({ kind: "insertRows", at: s.r0, count: nr }, `插入 ${nr} 行`);
      case "rowBelow":
        return onStructure({ kind: "insertRows", at: s.r1 + 1, count: nr }, `插入 ${nr} 行`);
      case "rowDelete":
        return onStructure({ kind: "deleteRows", at: s.r0, count: nr }, nr > 1 ? `删除第 ${s.r0 + 1}-${s.r1 + 1} 行` : `删除第 ${s.r0 + 1} 行`);
      case "colLeft":
        return onStructure({ kind: "insertCols", at: s.c0, count: nc }, `插入 ${nc} 列`);
      case "colRight":
        return onStructure({ kind: "insertCols", at: s.c1 + 1, count: nc }, `插入 ${nc} 列`);
      case "colDelete":
        return onStructure({ kind: "deleteCols", at: s.c0, count: nc }, nc > 1 ? `删除 ${colLetter(s.c0)}-${colLetter(s.c1)} 列` : `删除 ${colLetter(s.c0)} 列`);
      case "sortAsc":
      case "sortDesc":
        return onStructure({ kind: "sortRows", col: s.c0, desc: action === "sortDesc" }, `按 ${colLetter(s.c0)} 列${action === "sortDesc" ? "降序" : "升序"}排序`);
      case "askAI":
        return onAskColumn?.(s.c0);
      case "clear": {
        const rr = menu.r === null ? { r0: 0, r1: Math.max(0, rowCount - 1) } : s;
        return onStructure({ kind: "clearRange", r0: rr.r0, r1: rr.r1, c0: s.c0, c1: s.c1 }, `清除 ${rangeLabel({ ...s, ...rr })}`);
      }
    }
  }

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

  const commitFormulaBar = useCallback(
    (text: string) => {
      const at = activeInfo?.cell;
      if (!at || !editable) return;
      const parsed = parseInput(text);
      const cur = cell(at.r, at.c);
      if (cur.loaded && parsed.v === cur.v && parsed.f === cur.f) return;
      const edit = { r: at.r, c: at.c, ...parsed };
      store.patch([edit]);
      onEdit([edit], `编辑 ${addr(at.r, at.c)}`);
    },
    [activeInfo, editable, cell, store.patch, onEdit],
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
      if (!selection || !editable) return;
      onStructure({ kind: "format", ...selection, style }, `${what} ${rangeLabel(selection)}`);
    },
    [selection, editable, onStructure],
  );
  const onGridKeyDown = useCallback(
    (e: { metaKey: boolean; ctrlKey: boolean; key: string; preventDefault: () => void; cancel?: () => void }) => {
      if (!(e.metaKey || e.ctrlKey) || !editable) return;
      const k = e.key.toLowerCase();
      if (k === "b") applyFormat({ bold: !activeStyle?.bold }, activeStyle?.bold ? "取消加粗" : "加粗");
      else if (k === "i") applyFormat({ italic: !activeStyle?.italic }, activeStyle?.italic ? "取消斜体" : "斜体");
      else return;
      e.preventDefault();
      e.cancel?.();
    },
    [editable, applyFormat, activeStyle],
  );

  const activeInvalid = useMemo(() => {
    const at = activeInfo?.cell;
    if (!at || !validations?.length) return undefined;
    const info = cell(at.r, at.c);
    return info.loaded ? violation(validations, at.r, at.c, info.v) : undefined;
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [activeInfo, validations, cell, tick]);

  const frozenRows = Math.min(freeze?.rows ?? 0, rowCount);
  const frozenCols = Math.min(freeze?.cols ?? 0, dataCols);
  const setFreeze = useCallback(
    (rows: number, cols: number) => {
      onStructure({ kind: "freeze", rows, cols }, rows || cols ? `冻结窗格（${rows} 行 ${cols} 列）` : "取消冻结");
    },
    [onStructure],
  );

  // Glide can freeze columns but not leading rows: frozen rows are drawn as an overlay under the
  // column header once the grid scrolls, following horizontal scrolling.
  const gridBox = useRef<HTMLDivElement>(null);
  const [scroll, setScroll] = useState({ left: 0, top: 0 });
  useEffect(() => {
    const el = gridBox.current?.querySelector<HTMLElement>(".dvn-scroller");
    if (!el || !frozenRows) return;
    const on = () => setScroll({ left: el.scrollLeft, top: el.scrollTop });
    on();
    el.addEventListener("scroll", on, { passive: true });
    return () => el.removeEventListener("scroll", on);
  }, [frozenRows, displayRows]);

  return (
    <div className="flex h-full min-h-0 flex-col">
      {editable && (
        <FormatBar
          style={activeStyle}
          disabled={!selection}
          onApply={applyFormat}
          freezeAt={activeInfo?.cell ? { label: activeInfo.address, rows: activeInfo.cell.r, cols: activeInfo.cell.c } : undefined}
          frozen={Boolean(frozenRows || frozenCols)}
          onFreeze={setFreeze}
          onValidation={(rule) => {
            if (!selection) return;
            if (rule) onStructure({ kind: "addValidation", ...selection, rule }, `数据验证 ${rangeLabel(selection)}`);
            else onStructure({ kind: "clearValidation", ...selection }, `清除数据验证 ${rangeLabel(selection)}`);
          }}
          onConditional={(rule) => {
            if (!selection) return;
            if (rule) onStructure({ kind: "addConditional", ...selection, rule }, `条件格式 ${rangeLabel(selection)}`);
            else onStructure({ kind: "clearConditional", ...selection }, `清除条件格式 ${rangeLabel(selection)}`);
          }}
        />
      )}
      <FormulaBar
        address={activeInfo?.address ?? ""}
        raw={activeInfo?.raw ?? ""}
        result={activeInfo?.result}
        editable={Boolean(editable && activeInfo?.cell)}
        onCommit={commitFormulaBar}
      />
      <div
        ref={gridBox}
        className="relative min-h-0 flex-1"
        onContextMenu={(e) => {
          if (editable) e.preventDefault();
        }}
      >
        <DataEditor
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
          onCellsEdited={editable ? onCellsEdited : undefined}
          onPaste={editable}
          onDelete={() => editable}
          fillHandle={editable}
          onKeyDown={onGridKeyDown}
          onColumnResize={(col, size) => setWidths((w) => ({ ...w, [col.id ?? ""]: size }))}
          onCellContextMenu={([col, row], e) => {
            if (!editable) return;
            e.preventDefault();
            const r = toReal(row);
            setMenu({ x: e.bounds.x + e.localEventX, y: e.bounds.y + e.localEventY, r, c: col === 0 ? null : col - 1 });
          }}
          onHeaderContextMenu={(col, e) => {
            if (!editable || col === 0) return;
            e.preventDefault();
            setMenu({ x: e.bounds.x + e.localEventX, y: e.bounds.y + e.localEventY, r: null, c: col - 1 });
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
            style={{ left: Math.min(menu.x, window.innerWidth - 180), top: Math.min(menu.y, window.innerHeight - 280) }}
            onPointerDown={(e) => e.stopPropagation()}
          >
            {(menu.r !== null
              ? [
                  ["rowAbove", "在上方插入行"],
                  ["rowBelow", "在下方插入行"],
                  ["rowDelete", "删除行"],
                ]
              : []
            )
              .concat(
                menu.r === null && menu.c !== null
                  ? [
                      ["sortAsc", "升序排序"],
                      ["sortDesc", "降序排序"],
                      ...(onAskColumn ? [["askAI", "让 AI 处理这一列…"]] : []),
                    ]
                  : [],
              )
              .concat(menu.c !== null ? [["-", ""], ["colLeft", "在左侧插入列"], ["colRight", "在右侧插入列"], ["colDelete", "删除列"]] : [])
              .concat([["-", ""], ["clear", "清除内容"]])
              .filter(([k], i, arr) => !(k === "-" && (i === 0 || arr[i - 1]![0] === "-")))
              .map(([key, label], i) =>
                key === "-" ? (
                  <div key={`sep${i}`} className="my-1 h-px bg-border" />
                ) : (
                  <button
                    key={key}
                    type="button"
                    className={cn(
                      "flex w-full rounded-sm px-2 py-1.5 text-left hover:bg-accent",
                      key!.endsWith("Delete") && "text-destructive",
                    )}
                    onClick={() => runMenu(key!)}
                  >
                    {label}
                    {(key === "rowDelete" || key === "colDelete") && menu && (() => {
                      const s = menuSpan(menu);
                      const n = key === "rowDelete" ? s.r1 - s.r0 + 1 : s.c1 - s.c0 + 1;
                      return n > 1 ? <span className="ml-auto pl-3 text-xs text-muted-foreground">{n}</span> : null;
                    })()}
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
          <span>{editable ? `双击或直接输入编辑，右键插入/删除行列，${UNDO_KEY} 撤销` : mode === "review" ? "审阅中：接受或拒绝后可继续编辑" : ""}</span>
        )}
        {selection && (selection.r1 > selection.r0 || selection.c1 > selection.c0) && (
          <span className="ml-auto shrink-0">
            {selection.r1 - selection.r0 + 1} 行 × {selection.c1 - selection.c0 + 1} 列
          </span>
        )}
      </div>
    </div>
  );
}

/** Address box + raw cell content (formulas as "=..."), editable like Excel's formula bar. */
function FormulaBar({
  address,
  raw,
  result,
  editable,
  onCommit,
}: {
  address: string;
  raw: string;
  result?: string;
  editable: boolean;
  onCommit: (text: string) => void;
}) {
  const [text, setText] = useState(raw);
  const [focused, setFocused] = useState(false);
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
        className="h-6 min-w-0 flex-1 bg-transparent font-mono outline-none placeholder:text-muted-foreground/60 disabled:cursor-default"
        value={text}
        disabled={!editable}
        placeholder={editable ? "输入值或以 = 开头的公式，回车确认" : ""}
        spellCheck={false}
        onFocus={() => setFocused(true)}
        onBlur={() => {
          setFocused(false);
          setText(raw);
        }}
        onChange={(e) => setText(e.target.value)}
        onKeyDown={(e) => {
          if (e.key === "Enter" && !e.nativeEvent.isComposing) {
            e.preventDefault();
            onCommit(text);
            (e.target as HTMLInputElement).blur();
          } else if (e.key === "Escape") {
            setText(raw);
            (e.target as HTMLInputElement).blur();
          }
        }}
      />
      {result !== undefined && !focused && <span className="max-w-[40%] shrink-0 truncate text-muted-foreground">= {result}</span>}
    </div>
  );
}

const COLORS = ["000000", "595959", "C00000", "E36C09", "BF8F00", "00B050", "0070C0", "7030A0"];
const FILLS = ["FFF2CC", "FCE4D6", "E2EFDA", "DDEBF7", "EDE7F6", "F2F2F2", "FFFF00", "FFC7CE"];
const NUM_FORMATS: [string, string | null][] = [
  ["常规", null],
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
  freezeAt,
  frozen,
  onFreeze,
  onConditional,
  onValidation,
}: {
  style?: CellStyle;
  disabled: boolean;
  onApply: (s: CellStyle, what: string) => void;
  /** Active cell: "freeze panes here" freezes the rows above and columns left of it. */
  freezeAt?: { label: string; rows: number; cols: number };
  frozen: boolean;
  onFreeze: (rows: number, cols: number) => void;
  /** null: remove the rules overlapping the selection. */
  onConditional: (rule: ConditionalRule | null) => void;
  onValidation: (rule: DataValidation["rule"] | null) => void;
}) {
  const [open, setOpen] = useState<"color" | "fill" | "freeze" | "cf" | "dv" | null>(null);
  useEffect(() => {
    if (!open) return;
    const close = () => setOpen(null);
    window.addEventListener("pointerdown", close);
    return () => window.removeEventListener("pointerdown", close);
  }, [open]);
  const mod = UNDO_KEY.startsWith("⌘") ? "⌘" : "Ctrl+";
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
          onApply(kind === "color" ? { color: null } : { fill: null }, kind === "color" ? "清除文字颜色" : "清除填充色");
        }}
      >
        {kind === "color" ? "默认颜色" : "无填充"}
      </button>
    </div>
  );
  return (
    <div className="flex h-8 shrink-0 items-center gap-0.5 border-b px-2 text-muted-foreground">
      <button type="button" title={`加粗（${mod}B）`} disabled={disabled} className={btn(Boolean(style?.bold))} onClick={() => onApply({ bold: !style?.bold }, style?.bold ? "取消加粗" : "加粗")}>
        <Bold />
      </button>
      <button type="button" title={`斜体（${mod}I）`} disabled={disabled} className={btn(Boolean(style?.italic))} onClick={() => onApply({ italic: !style?.italic }, style?.italic ? "取消斜体" : "斜体")}>
        <Italic />
      </button>
      <div className="relative">
        <button type="button" title="文字颜色" disabled={disabled} className={btn(false)} onPointerDown={(e) => e.stopPropagation()} onClick={() => setOpen(open === "color" ? null : "color")}>
          <Baseline style={style?.color ? { color: `#${style.color}` } : undefined} />
        </button>
        {open === "color" && swatches("color")}
      </div>
      <div className="relative">
        <button type="button" title="填充色" disabled={disabled} className={btn(false)} onPointerDown={(e) => e.stopPropagation()} onClick={() => setOpen(open === "fill" ? null : "fill")}>
          <PaintBucket style={style?.fill ? { color: `#${style.fill}` } : undefined} />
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
          onClick={() => onApply({ align: style?.align === a ? null : a }, label)}
        >
          <Icon />
        </button>
      ))}
      <span className="mx-1 h-4 w-px bg-border" />
      <select
        title="数字格式"
        disabled={disabled}
        className="h-6 rounded bg-transparent px-1 text-xs outline-none hover:bg-accent disabled:opacity-40"
        value={style?.numFmt ?? ""}
        onChange={(e) => {
          const fmt = NUM_FORMATS.find(([, f]) => (f ?? "") === e.target.value);
          if (fmt) onApply({ numFmt: fmt[1] }, `数字格式「${fmt[0].split(" ")[0]}」`);
        }}
      >
        {NUM_FORMATS.map(([label, f]) => (
          <option key={label} value={f ?? ""}>
            {label}
          </option>
        ))}
        {style?.numFmt && !NUM_FORMATS.some(([, f]) => f === style.numFmt) && <option value={style.numFmt}>{style.numFmt}</option>}
      </select>
      <button type="button" title="清除格式" disabled={disabled} className={btn(false)} onClick={() => onApply({ clear: true }, "清除格式")}>
        <RemoveFormatting />
      </button>
      <div className="relative">
        <button type="button" title="条件格式" disabled={disabled} className={btn(false)} onPointerDown={(e) => e.stopPropagation()} onClick={() => setOpen(open === "cf" ? null : "cf")}>
          <Highlighter />
        </button>
        {open === "cf" && (
          <ConditionalForm
            onApply={(rule) => {
              setOpen(null);
              onConditional(rule);
            }}
          />
        )}
      </div>
      <div className="relative">
        <button type="button" title="数据验证" disabled={disabled} className={btn(false)} onPointerDown={(e) => e.stopPropagation()} onClick={() => setOpen(open === "dv" ? null : "dv")}>
          <ListChecks />
        </button>
        {open === "dv" && (
          <ValidationForm
            onApply={(rule) => {
              setOpen(null);
              onValidation(rule);
            }}
          />
        )}
      </div>
      <span className="mx-1 h-4 w-px bg-border" />
      <div className="relative">
        <button type="button" title="冻结窗格" className={btn(frozen)} onPointerDown={(e) => e.stopPropagation()} onClick={() => setOpen(open === "freeze" ? null : "freeze")}>
          <Snowflake />
        </button>
        {open === "freeze" && (
          <div className="absolute top-7 right-0 z-50 min-w-44 rounded-md border bg-popover p-1 text-sm text-popover-foreground shadow-md" onPointerDown={(e) => e.stopPropagation()}>
            {(
              [
                ["冻结首行", 1, 0],
                ["冻结首列", 0, 1],
                ...(freezeAt && (freezeAt.rows || freezeAt.cols) ? [[`冻结至 ${freezeAt.label} 左上方`, freezeAt.rows, freezeAt.cols] as const] : []),
                ...(frozen ? [["取消冻结", 0, 0] as const] : []),
              ] as const
            ).map(([label, r, c]) => (
              <button
                key={label}
                type="button"
                className="flex w-full rounded-sm px-2 py-1.5 text-left hover:bg-accent"
                onClick={() => {
                  setOpen(null);
                  onFreeze(r, c);
                }}
              >
                {label}
              </button>
            ))}
          </div>
        )}
      </div>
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

const CF_CONDITIONS = [
  ["gt", "大于"],
  ["gte", "大于或等于"],
  ["lt", "小于"],
  ["lte", "小于或等于"],
  ["eq", "等于"],
  ["ne", "不等于"],
  ["between", "介于"],
  ["contains", "文本包含"],
] as const;
const CF_STYLES: [string, ConditionalRule["style"]][] = [
  ["浅红填充 · 深红文字", { fill: "FFC7CE", color: "9C0006" }],
  ["黄色填充 · 深黄文字", { fill: "FFEB9C", color: "9C5700" }],
  ["绿色填充 · 深绿文字", { fill: "C6EFCE", color: "006100" }],
  ["红色加粗文字", { color: "C00000", bold: true }],
];

/** Small form: highlight cells in the selection that match a condition. */
function ConditionalForm({ onApply }: { onApply: (rule: ConditionalRule | null) => void }) {
  const [cond, setCond] = useState<(typeof CF_CONDITIONS)[number][0]>("gt");
  const [a, setA] = useState("");
  const [b, setB] = useState("");
  const [styleIdx, setStyleIdx] = useState(0);
  const num = (t: string) => (t.trim() !== "" && Number.isFinite(Number(t)) ? Number(t) : null);
  const valid = cond === "contains" ? a.trim() !== "" : cond === "between" ? num(a) !== null && num(b) !== null : a.trim() !== "";
  const submit = () => {
    if (!valid) return;
    const style = CF_STYLES[styleIdx]![1];
    if (cond === "contains") onApply({ when: { type: "contains", text: a.trim() }, style });
    else if (cond === "between") onApply({ when: { type: "between", min: num(a)!, max: num(b)! }, style });
    else onApply({ when: { type: "compare", op: cond, value: num(a) ?? a.trim() }, style });
  };
  const field = "h-7 w-full rounded border bg-background px-2 text-xs outline-none focus:ring-1 focus:ring-ring";
  return (
    <div
      className="absolute top-7 right-0 z-50 flex w-60 flex-col gap-2 rounded-md border bg-popover p-2.5 text-xs text-popover-foreground shadow-md"
      onPointerDown={(e) => e.stopPropagation()}
    >
      <div className="font-medium">突出显示选区中符合条件的单元格</div>
      <select className={field} value={cond} onChange={(e) => setCond(e.target.value as typeof cond)}>
        {CF_CONDITIONS.map(([k, label]) => (
          <option key={k} value={k}>
            {label}
          </option>
        ))}
      </select>
      <div className="flex items-center gap-1.5">
        <input className={field} value={a} placeholder={cond === "contains" ? "文本" : cond === "between" ? "最小值" : "值"} onChange={(e) => setA(e.target.value)} onKeyDown={(e) => e.key === "Enter" && submit()} autoFocus />
        {cond === "between" && (
          <>
            <span className="text-muted-foreground">到</span>
            <input className={field} value={b} placeholder="最大值" onChange={(e) => setB(e.target.value)} onKeyDown={(e) => e.key === "Enter" && submit()} />
          </>
        )}
      </div>
      <select className={field} value={styleIdx} onChange={(e) => setStyleIdx(Number(e.target.value))}>
        {CF_STYLES.map(([label], i) => (
          <option key={label} value={i}>
            {label}
          </option>
        ))}
      </select>
      <div className="flex items-center justify-between pt-0.5">
        <button type="button" className="text-muted-foreground underline-offset-2 hover:underline" onClick={() => onApply(null)}>
          清除选区内的规则
        </button>
        <button type="button" disabled={!valid} className="rounded bg-primary px-2.5 py-1 text-primary-foreground disabled:opacity-40" onClick={submit}>
          应用
        </button>
      </div>
    </div>
  );
}

/** Small form: restrict the selection to a dropdown list or a number range. */
function ValidationForm({ onApply }: { onApply: (rule: DataValidation["rule"] | null) => void }) {
  const [type, setType] = useState<"list" | "number">("list");
  const [items, setItems] = useState("");
  const [min, setMin] = useState("");
  const [max, setMax] = useState("");
  const [integer, setInteger] = useState(false);
  const num = (t: string) => (t.trim() !== "" && Number.isFinite(Number(t)) ? Number(t) : undefined);
  const values = [...new Set(items.split(/[,，、\n]/).map((x) => x.trim()).filter(Boolean))];
  const tooLong = values.join(",").length > 255;
  const valid = type === "list" ? values.length > 0 && !tooLong : true;
  const submit = () => {
    if (!valid) return;
    onApply(type === "list" ? { type, values } : { type, min: num(min), max: num(max), integer });
  };
  const field = "h-7 w-full rounded border bg-background px-2 text-xs outline-none focus:ring-1 focus:ring-ring";
  return (
    <div
      className="absolute top-7 right-0 z-50 flex w-60 flex-col gap-2 rounded-md border bg-popover p-2.5 text-xs text-popover-foreground shadow-md"
      onPointerDown={(e) => e.stopPropagation()}
    >
      <div className="font-medium">限制选区可以填写的内容</div>
      <select className={field} value={type} onChange={(e) => setType(e.target.value as typeof type)}>
        <option value="list">下拉列表</option>
        <option value="number">数字范围</option>
      </select>
      {type === "list" ? (
        <>
          <input className={field} value={items} placeholder="选项，用逗号分隔：待办,进行中,完成" onChange={(e) => setItems(e.target.value)} onKeyDown={(e) => e.key === "Enter" && submit()} autoFocus />
          {tooLong && <div className="text-destructive">选项合计超过 255 个字符（Excel 的限制）</div>}
        </>
      ) : (
        <>
          <div className="flex items-center gap-1.5">
            <input className={field} value={min} placeholder="最小值" onChange={(e) => setMin(e.target.value)} onKeyDown={(e) => e.key === "Enter" && submit()} autoFocus />
            <span className="text-muted-foreground">到</span>
            <input className={field} value={max} placeholder="最大值" onChange={(e) => setMax(e.target.value)} onKeyDown={(e) => e.key === "Enter" && submit()} />
          </div>
          <label className="flex items-center gap-1.5">
            <input type="checkbox" checked={integer} onChange={(e) => setInteger(e.target.checked)} /> 只允许整数
          </label>
        </>
      )}
      <div className="flex items-center justify-between pt-0.5">
        <button type="button" className="text-muted-foreground underline-offset-2 hover:underline" onClick={() => onApply(null)}>
          清除选区内的验证
        </button>
        <button type="button" disabled={!valid} className="rounded bg-primary px-2.5 py-1 text-primary-foreground disabled:opacity-40" onClick={submit}>
          应用
        </button>
      </div>
    </div>
  );
}
