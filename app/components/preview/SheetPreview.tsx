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
import { bridge, type Cell, type SheetDiff } from "@/lib/bridge";
import { useIsDark } from "@/lib/useIsDark";
import { cn } from "@/lib/utils";

export type CellEdit = { r: number; c: number; v: Cell; f?: string };
export type StructureOp =
  | { kind: "insertRows" | "deleteRows" | "insertCols" | "deleteCols"; at: number; count: number }
  | { kind: "clearRange"; r0: number; r1: number; c0: number; c1: number }
  | { kind: "sortRows"; col: number; desc: boolean };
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
  rowCount: number;
  colCount: number;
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

function formatValue(v: Cell): string {
  if (v === null) return "";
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
type Chunk = { rev: string; rows: Cell[][]; formulas: Map<string, string> };
type CellInfo = { loaded: false } | { loaded: true; v: Cell; f: string | undefined };

function toChunks(from: number, rows: Cell[][], formulas: [number, number, string][], rev: string, rowCount: number) {
  const out = new Map<number, Chunk>();
  for (let start = from; start < from + rows.length; start += CHUNK) {
    const idx = Math.floor(start / CHUNK);
    const slice = rows.slice(start - from, start - from + CHUNK);
    // Only keep complete chunks (or the last one), so a partial window is never mistaken for a full chunk.
    if (start % CHUNK !== 0 || (slice.length < CHUNK && start + slice.length < rowCount)) continue;
    out.set(idx, { rev, rows: slice, formulas: new Map() });
  }
  for (const [r, c, f] of formulas) out.get(Math.floor(r / CHUNK))?.formulas.set(`${r}:${c}`, f);
  return out;
}

function useRowStore(p: Pick<Props, "docId" | "sheet" | "rev" | "initialRows" | "initialFormulas" | "rowCount">) {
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
    for (const [idx, ch] of toChunks(0, p.initialRows, p.initialFormulas, p.rev, p.rowCount)) chunks.current.set(idx, ch);
  }

  const fetchChunk = useCallback((idx: number): Promise<void> => {
    const { docId, sheet, rev } = latest.current;
    const key = `${rev}:${idx}`;
    const existing = inflight.current.get(key);
    if (existing) return existing;
    const job = (async () => {
      try {
        const res = await bridge!.rows(docId, sheet, idx * CHUNK, (idx + 1) * CHUNK);
        const got = toChunks(res.from, res.rows, res.formulas, res.rev, res.rowCount).get(idx) ?? {
          rev: res.rev,
          rows: [],
          formulas: new Map(),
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
    if (!ch) return r >= latest.current.rowCount ? { loaded: true, v: null, f: undefined } : { loaded: false };
    return { loaded: true, v: ch.rows[r - idx * CHUNK]?.[c] ?? null, f: ch.formulas.get(`${r}:${c}`) };
  }, []);

  /** Optimistic local update; the next preview replaces it with the real draft state. */
  const patch = useCallback((cells: CellEdit[]) => {
    for (const x of cells) {
      const idx = Math.floor(x.r / CHUNK);
      let ch = chunks.current.get(idx);
      if (!ch && x.r >= latest.current.rowCount) chunks.current.set(idx, (ch = { rev: latest.current.rev, rows: [], formulas: new Map() }));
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
  rowCount,
  colCount,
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
  const store = useRowStore({ docId, sheet, rev, initialRows, initialFormulas, rowCount });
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
      const { v, f } = info;
      const shown = v !== null ? formatValue(v) : f ? `=${f}` : "";
      const key = `${r}:${c}`;
      const bg = r < rowCount && (addedRows.has(r) || addedCols.has(c)) && (v !== null || f) ? colors.added : changed.has(key) ? colors.changed : undefined;
      return {
        kind: GridCellKind.Text,
        data: f ? `=${f}` : v === null ? "" : String(v),
        displayData: shown,
        allowOverlay: editable,
        readonly: !editable,
        contentAlign: typeof v === "number" ? "right" : undefined,
        themeOverride: bg ? { bgCell: bg } : f && v === null ? { textDark: colors.muted } : undefined,
      };
    },
    // tick: re-render when fetched chunks arrive
    // eslint-disable-next-line react-hooks/exhaustive-deps
    [locate, cell, tick, rowCount, changed, addedRows, addedCols, editable, colors],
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

  return (
    <div className="flex h-full min-h-0 flex-col">
      <FormulaBar
        address={activeInfo?.address ?? ""}
        raw={activeInfo?.raw ?? ""}
        result={activeInfo?.result}
        editable={Boolean(editable && activeInfo?.cell)}
        onCommit={commitFormulaBar}
      />
      <div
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
          freezeColumns={1}
          smoothScrollX
          smoothScrollY
          getCellsForSelection={getCellsForSelection}
          gridSelection={gridSelection}
          onGridSelectionChange={setGridSelection}
          onCellsEdited={editable ? onCellsEdited : undefined}
          onPaste={editable}
          onDelete={() => editable}
          fillHandle={editable}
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
        {activeInfo?.old !== undefined ? (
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
