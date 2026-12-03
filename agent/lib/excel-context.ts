import { store } from "./context";
import type { DocMeta } from "./document-store";
import { DraftService, type Materialized } from "./drafts/service";
import { findSheet, readWorkbook, type Cell, type SheetGrid, type WorkbookGrid } from "./formats/excel/read";
import { tableFromGrid, type Table, type TableView } from "./formats/excel/table";

export { store };

let sharedDrafts: DraftService | undefined;
/**
 * Every change is written to the file as it is made (one history entry each). Tests of the draft engine
 * turn it off (DOC_STUDIO_DRAFTS_ONLY=1, see vitest.config.ts) to look at changes before they are written.
 */
export const autosave = () => process.env.DOC_STUDIO_DRAFTS_ONLY !== "1";
export function drafts(): DraftService {
  return (sharedDrafts ??= new DraftService(store(), (p) => readWorkbook(p, { persist: true }), { autosave: autosave() }));
}

export type LoadedSheet = {
  meta: DocMeta;
  path: string;
  wb: WorkbookGrid;
  grid: SheetGrid;
  table: Table;
  /** 1-based Excel row number of the header. */
  headerRow: number;
  /** The table as statistics see it: 合计 rows left out, merged cells filled (see tableFromGrid). */
  view: TableView;
};

/**
 * A spreadsheet as the agent sees it: the saved file plus its draft (accepted and pending
 * changes), so a tool call right after an edit reads the edited values.
 */
export async function loadExcelDoc(docId: string): Promise<{ meta: DocMeta; path: string; wb: WorkbookGrid; draft: Materialized }> {
  const m = await drafts().load(docId);
  return { meta: m.meta, path: m.path, wb: m.current, draft: m };
}

/**
 * Tables built from a sheet state, by header row. Draft states are copy-on-write (an edit makes new
 * sheet objects and row arrays), so a sheet object with the same rows array and size has the same
 * table; this spares re-slicing every row of a large sheet on each tool call. Tables are read-only.
 */
const tables = new WeakMap<SheetGrid, Map<number | undefined, { rows: Cell[][]; n: number; cols: number; t: ReturnType<typeof tableFromGrid> }>>();

function cachedTable(grid: SheetGrid, headerRow?: number) {
  let byHeader = tables.get(grid);
  if (!byHeader) tables.set(grid, (byHeader = new Map()));
  const hit = byHeader.get(headerRow);
  if (hit && hit.rows === grid.rows && hit.n === grid.rows.length && hit.cols === grid.colCount) return hit.t;
  const t = tableFromGrid(grid, headerRow, { read: true });
  byHeader.set(headerRow, { rows: grid.rows, n: grid.rows.length, cols: grid.colCount, t });
  return t;
}

/** Load a sheet as a table. `headerRow` (1-based) overrides header detection. */
export async function loadSheet(docId: string, sheet?: string, headerRow?: number): Promise<LoadedSheet> {
  const doc = await loadExcelDoc(docId);
  const grid = findSheet(doc.wb, sheet);
  const t = cachedTable(grid, headerRow !== undefined ? headerRow - 1 : undefined);
  return { ...doc, grid, table: { columns: t.columns, rows: t.rows }, headerRow: t.headerRow + 1, view: t };
}

/** Keep model-facing cells short. */
export function clipCell(v: Cell, max = 200): Cell {
  return typeof v === "string" && v.length > max ? v.slice(0, max) + "…" : v;
}

export function clipRows(rows: Cell[][], maxRows: number, maxChars = 200): Cell[][] {
  return rows.slice(0, maxRows).map((r) => r.map((v) => clipCell(v, maxChars)));
}

/** Characters of table text one tool result may give the model, in line with word_read / pdf_read. */
export const MODEL_TABLE_CHARS = 12_000;

/**
 * How many leading rows fit in `budget` characters once rendered by toMarkdownTable
 * (the header always counts; at least one row is kept so a wide row still shows).
 */
export function rowsWithinBudget(columns: string[], rows: Cell[][], budget = MODEL_TABLE_CHARS): number {
  const header = toMarkdownTable(columns, []).length;
  let used = header;
  for (let i = 0; i < rows.length; i++) {
    used += toMarkdownTable(columns, [rows[i]]).length - header;
    if (used > budget && i > 0) return i;
  }
  return rows.length;
}

/** Compact markdown table for model output (cheaper than JSON for tabular data). */
export function toMarkdownTable(columns: string[], rows: Cell[][]): string {
  const esc = (v: Cell) => (v === null ? "" : String(v).replace(/\|/g, "\\|").replace(/\n/g, " "));
  return [
    `| ${columns.map((c) => esc(c)).join(" | ")} |`,
    `| ${columns.map(() => "---").join(" | ")} |`,
    ...rows.map((r) => `| ${columns.map((_, i) => esc(r[i] ?? null)).join(" | ")} |`),
  ].join("\n");
}
