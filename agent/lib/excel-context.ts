import { DocumentStore, type DocMeta } from "./document-store";
import { findSheet, readWorkbook, type Cell, type SheetGrid, type WorkbookGrid } from "./formats/excel/read";
import { tableFromGrid, type Table } from "./formats/excel/table";

let shared: DocumentStore | undefined;
export function store(): DocumentStore {
  return (shared ??= new DocumentStore());
}

export type LoadedSheet = {
  meta: DocMeta;
  path: string;
  wb: WorkbookGrid;
  grid: SheetGrid;
  table: Table;
  /** 1-based Excel row number of the header. */
  headerRow: number;
};

export async function loadExcelDoc(docId: string): Promise<{ meta: DocMeta; path: string; wb: WorkbookGrid }> {
  const s = store();
  const meta = await s.get(docId);
  if (meta.format !== "excel") throw new Error(`文档「${meta.name}」不是表格（格式：${meta.format}）`);
  const path = s.filePath(meta);
  return { meta, path, wb: await readWorkbook(path) };
}

/** Load a sheet as a table. `headerRow` (1-based) overrides header detection. */
export async function loadSheet(docId: string, sheet?: string, headerRow?: number): Promise<LoadedSheet> {
  const doc = await loadExcelDoc(docId);
  const grid = findSheet(doc.wb, sheet);
  const t = tableFromGrid(grid, headerRow !== undefined ? headerRow - 1 : undefined);
  return { ...doc, grid, table: { columns: t.columns, rows: t.rows }, headerRow: t.headerRow + 1 };
}

/** Keep model-facing cells short. */
export function clipCell(v: Cell, max = 200): Cell {
  return typeof v === "string" && v.length > max ? v.slice(0, max) + "…" : v;
}

export function clipRows(rows: Cell[][], maxRows: number, maxChars = 200): Cell[][] {
  return rows.slice(0, maxRows).map((r) => r.map((v) => clipCell(v, maxChars)));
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
