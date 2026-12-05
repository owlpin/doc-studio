/** Pieces shared by the sheet preview and the side-by-side sheet comparison. */
import { useCallback, useRef, useState } from "react";
import type { Theme } from "@glideapps/glide-data-grid";
import { bridge, type Cell, type CellStyle } from "@/lib/bridge";
import type { SheetRows } from "../../../electron/bridge-types";
import { arrayFormula, parseArrayFormula } from "../../../agent/lib/formats/excel/array-formula";

export const FONT = "-apple-system, BlinkMacSystemFont, 'Segoe UI', 'PingFang SC', 'Microsoft YaHei UI', 'Microsoft YaHei', sans-serif";

export const darkTheme: Partial<Theme> = {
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
export const lightTheme: Partial<Theme> = { headerFontStyle: "600 12px", baseFontStyle: "13px", fontFamily: FONT };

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

export function formatValue(v: Cell, numFmt?: string): string {
  if (v === null) return "";
  if (typeof v === "number" && numFmt) {
    const out = applyNumFmt(v, numFmt);
    if (out !== undefined) return out;
  }
  // General, as Excel shows it: no thousands separators (13800138000, not 13,800,138,000).
  if (typeof v === "number") return v.toLocaleString(undefined, { maximumFractionDigits: 10, useGrouping: false });
  if (typeof v === "boolean") return v ? "TRUE" : "FALSE";
  return v;
}

/** A style color as hex, or undefined for none / automatic ("none", "auto" or unset). */
export const hexOf = (c: string | null | undefined): string | undefined => (c && c !== "none" && c !== "auto" ? c : undefined);

/** A typed cell: value, or formula (without "=") whose value the draft computes. */
export type CellEdit = { r: number; c: number; v: Cell; f?: string; /** The cell `f` was filled from (see the setCells op). */ from?: { r: number; c: number } };

/** Typed text -> cell, the way Excel reads input. */
export function parseInput(text: string): { v: Cell; f?: string } {
  const t = text.trim();
  if (t === "") return { v: null };
  if (t.startsWith("=") && t.length > 1) return { v: null, f: t.slice(1) };
  // An array formula as the formula bar shows one ({=SUM(A2:A4*B2:B4)}).
  const array = parseArrayFormula(t);
  if (array && array.f.trim()) return { v: null, f: arrayFormula(array.f.trim()) };
  if (/^[-+]?(\d+|\d{1,3}(,\d{3})+)(\.\d+)?$/.test(t)) return { v: Number(t.replace(/,/g, "")) };
  if (/^(true|false)$/i.test(t)) return { v: t.toLowerCase() === "true" };
  return { v: text };
}

/**
 * Whether typed input (from parseInput) leaves the cell as it is. A formula cell's value is its computed
 * result while parsed input has none: only the formulas are compared then.
 */
export function sameInput(cur: { v: Cell; f?: string }, input: { v: Cell; f?: string }): boolean {
  if (cur.f || input.f) {
    // An array formula over several cells is typed back without its size: same formula, same cell.
    const a = cur.f ? parseArrayFormula(cur.f) : null;
    const b = input.f ? parseArrayFormula(input.f) : null;
    return a && b ? a.f === b.f : cur.f === input.f;
  }
  return cur.v === input.v;
}

/** Previous value for the status line; quoted when whitespace is what changed. */
export function showOld(v: Cell): string {
  if (v === null || v === "") return "（空）";
  if (typeof v === "string" && v !== v.trim()) return JSON.stringify(v);
  return formatValue(v);
}

/** Rows are fetched in chunks as they scroll into view; far-away chunks are evicted. */
export const CHUNK = 500;
const MAX_CHUNKS = 200;
type Chunk = { rev: string; rows: Cell[][]; formulas: Map<string, string>; styles: Map<string, CellStyle> };
export type CellInfo = { loaded: false } | { loaded: true; v: Cell; f: string | undefined; style: CellStyle | undefined };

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

export type RowStoreParams = {
  docId: string;
  sheet: string;
  rev: string;
  initialRows: Cell[][];
  initialFormulas: [number, number, string][];
  initialStyles: [number, number, CellStyle][];
  rowCount: number;
  /** Where rows come from (default: the document's current draft content). */
  fetchRows?: (from: number, to: number) => Promise<SheetRows>;
};

export function useRowStore(p: RowStoreParams) {
  const chunks = useRef(new Map<number, Chunk>());
  const inflight = useRef(new Map<string, Promise<void>>());
  /** Chunk ranges being read as a whole (a copy): not evicted while they are (see hold). */
  const held = useRef<[number, number][]>([]);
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
    const { docId, sheet, rev, fetchRows } = latest.current;
    const key = `${rev}:${idx}`;
    const existing = inflight.current.get(key);
    if (existing) return existing;
    const job = (async () => {
      try {
        const res = await (fetchRows ? fetchRows(idx * CHUNK, (idx + 1) * CHUNK) : bridge!.rows(docId, sheet, idx * CHUNK, (idx + 1) * CHUNK));
        const got = toChunks(res.from, res.rows, res.formulas, res.styles, res.rev, res.rowCount).get(idx) ?? {
          rev: res.rev,
          rows: [],
          formulas: new Map(),
          styles: new Map(),
        };
        // A response for an older revision must not replace rows already seeded for the current one.
        const current = latest.current.rev;
        if (got.rev !== current && chunks.current.get(idx)?.rev === current) return;
        chunks.current.set(idx, got);
        if (chunks.current.size > MAX_CHUNKS) {
          const isHeld = (k: number) => held.current.some(([a, b]) => k >= a && k <= b);
          const far = [...chunks.current.keys()].filter((k) => !isHeld(k)).sort((a, b) => Math.abs(b - idx) - Math.abs(a - idx));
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

  /**
   * Keep rows [r0, r1] loaded until the returned function is called: a copy of more rows than the cache
   * holds reads them all after ensure(), which would otherwise evict the first while fetching the last.
   */
  const hold = useCallback((r0: number, r1: number) => {
    const range: [number, number] = [Math.floor(Math.max(0, r0) / CHUNK), Math.floor(Math.max(0, r1) / CHUNK)];
    held.current.push(range);
    return () => {
      held.current = held.current.filter((x) => x !== range);
    };
  }, []);

  const cell = useCallback((r: number, c: number): CellInfo => {
    const idx = Math.floor(r / CHUNK);
    const ch = chunks.current.get(idx);
    if (!ch) return r >= latest.current.rowCount ? { loaded: true, v: null, f: undefined, style: undefined } : { loaded: false };
    const key = `${r}:${c}`;
    return { loaded: true, v: ch.rows[r - idx * CHUNK]?.[c] ?? null, f: ch.formulas.get(key), style: ch.styles.get(key) };
  }, []);

  /** Show edits right away; the next preview revision replaces them with the draft's real content. */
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

  /**
   * Drop every row held (edits shown by patch() included): the first window is seeded again from the
   * preview, the others fetched as they're needed. For an edit that didn't apply, whose preview
   * revision is the same as before.
   */
  const invalidate = useCallback(() => {
    chunks.current.clear();
    seeded.current = null;
    setTick((t) => t + 1);
  }, []);

  /** Every loaded cell with a style: [row, col, style]. */
  const styledCells = useCallback(function* (): Generator<[number, number, CellStyle]> {
    for (const ch of chunks.current.values())
      for (const [key, st] of ch.styles) {
        const i = key.indexOf(":");
        yield [Number(key.slice(0, i)), Number(key.slice(i + 1)), st];
      }
  }, []);

  return { cell, ensure, hold, patch, invalidate, tick, styledCells };
}

