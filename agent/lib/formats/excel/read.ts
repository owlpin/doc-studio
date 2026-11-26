import { readFile, stat } from "node:fs/promises";
import { colLetter } from "./a1";

export type Cell = string | number | boolean | null;

export type SheetGrid = {
  name: string;
  hidden: boolean;
  /** Row-major values aligned to A1 (rows[0][0] is A1). */
  rows: Cell[][];
  rowCount: number;
  colCount: number;
  merges: string[];
  formulaCount: number;
  /** Names of other sheets that this sheet's formulas reference (e.g. =SUM(明细!D2:D9)). */
  referencedSheets: string[];
  /** Formulas (without "="), row-aligned with `rows`: formulas[r]?.[c]. Sparse. */
  formulas?: (Record<number, string> | undefined)[];
};

export type WorkbookGrid = {
  sheets: SheetGrid[];
  /** Workbook-level defined names and what they refer to (e.g. 销售额 -> 明细!$D$2:$D$9). */
  definedNames: { name: string; ref: string }[];
};

const cache = new Map<string, { mtimeMs: number; size: number; wb: WorkbookGrid }>();
const CACHE_LIMIT = 6;

/** Read any supported spreadsheet (xlsx/xlsm/xls/csv) into plain grids. Cached by mtime. */
export async function readWorkbook(filePath: string): Promise<WorkbookGrid> {
  const st = await stat(filePath);
  const hit = cache.get(filePath);
  if (hit && hit.mtimeMs === st.mtimeMs && hit.size === st.size) {
    cache.delete(filePath);
    cache.set(filePath, hit); // LRU bump
    return hit.wb;
  }
  const wb = await parseWorkbook(filePath);
  cache.set(filePath, { mtimeMs: st.mtimeMs, size: st.size, wb });
  while (cache.size > CACHE_LIMIT) cache.delete(cache.keys().next().value!);
  return wb;
}

async function parseWorkbook(filePath: string): Promise<WorkbookGrid> {
  const XLSX = await import("xlsx");
  const buf = await readFile(filePath);
  const opts = { cellFormula: true, cellNF: true, cellDates: false, dense: true, sheetStubs: true } as const;
  const wb = filePath.toLowerCase().endsWith(".csv")
    ? XLSX.read(decodeText(buf), { ...opts, type: "string" })
    : XLSX.read(buf, { ...opts, type: "buffer" });

  const hiddenFlags = wb.Workbook?.Sheets ?? [];
  return {
    sheets: wb.SheetNames.map((name, i) => {
      const ws = wb.Sheets[name]!;
      const ref = ws["!ref"];
      const range = ref ? XLSX.utils.decode_range(ref) : { e: { r: -1, c: -1 } };
      const rowCount = range.e.r + 1;
      const colCount = range.e.c + 1;
      const data = (ws["!data"] ?? []) as (XlsxCell | undefined)[][];
      let formulaCount = 0;
      const refs = new Set<string>();
      const rows: Cell[][] = [];
      const formulas: (Record<number, string> | undefined)[] = [];
      for (let r = 0; r < rowCount; r++) {
        const src = data[r];
        const row: Cell[] = new Array(colCount).fill(null);
        if (src) {
          for (let c = 0; c < colCount; c++) {
            const cell = src[c];
            if (!cell) continue;
            if (cell.f) {
              formulaCount++;
              (formulas[r] ??= {})[c] = cell.f;
              for (const ref of sheetRefs(cell.f)) refs.add(ref);
            }
            row[c] = cellValue(cell, XLSX.SSF);
          }
        }
        rows.push(row);
      }
      const merges = ((ws["!merges"] ?? []) as { s: { r: number; c: number }; e: { r: number; c: number } }[]).map(
        (m) => `${colLetter(m.s.c)}${m.s.r + 1}:${colLetter(m.e.c)}${m.e.r + 1}`,
      );
      return {
        name,
        hidden: Boolean(hiddenFlags[i]?.Hidden),
        rows,
        rowCount,
        colCount,
        merges,
        formulaCount,
        referencedSheets: [...refs].filter((r) => r.toLowerCase() !== name.toLowerCase()),
        formulas,
      };
    }),
    definedNames: ((wb.Workbook?.Names ?? []) as { Name: string; Ref: string }[]).map((n) => ({ name: n.Name, ref: n.Ref })),
  };
}

/** Sheet names referenced in a formula: 'My Sheet'!A1, 明细!D2:D9, [ext.xlsx]Sheet1!A1 (external refs skipped). */
export function sheetRefs(formula: string): string[] {
  const out: string[] = [];
  const re = /(?:'((?:[^']|'')+)'|([^\s!'"(),:=+\-*/^&<>{};%[\]]+))!/g;
  for (let m = re.exec(formula); m; m = re.exec(formula)) {
    // External workbook references ([book.xlsx]Sheet!A1 or '[book.xlsx]Sheet'!A1) don't point into this file.
    if (m.index > 0 && formula[m.index - 1] === "]") continue;
    const name = m[1] !== undefined ? m[1].replace(/''/g, "'") : m[2]!;
    if (!name.startsWith("[")) out.push(name);
  }
  return out;
}

type XlsxCell = { t: string; v?: unknown; w?: string; z?: string | number; f?: string };
type Ssf = typeof import("xlsx").SSF;

function cellValue(cell: XlsxCell, SSF: Ssf): Cell {
  switch (cell.t) {
    case "n": {
      const v = cell.v as number;
      if (!Number.isFinite(v)) return null;
      if (cell.z !== undefined && SSF.is_date(cell.z)) return excelDateToString(v, SSF);
      return v;
    }
    case "b":
      return Boolean(cell.v);
    case "s":
    case "str":
      return cell.v == null || cell.v === "" ? null : String(cell.v);
    case "d":
      return cell.v instanceof Date ? isoLocal(cell.v) : String(cell.v);
    case "e":
      return cell.w ?? "#ERROR";
    default:
      return null;
  }
}

/** Serial date -> "YYYY-MM-DD" or "YYYY-MM-DD HH:mm:ss" (no timezone shifting). */
function excelDateToString(serial: number, SSF: Ssf): string {
  const d = SSF.parse_date_code(serial);
  const date = `${d.y}-${pad(d.m)}-${pad(d.d)}`;
  return d.H || d.M || d.S ? `${date} ${pad(d.H)}:${pad(d.M)}:${pad(Math.floor(d.S))}` : date;
}

function isoLocal(d: Date): string {
  const date = `${d.getFullYear()}-${pad(d.getMonth() + 1)}-${pad(d.getDate())}`;
  return d.getHours() || d.getMinutes() || d.getSeconds()
    ? `${date} ${pad(d.getHours())}:${pad(d.getMinutes())}:${pad(d.getSeconds())}`
    : date;
}

function pad(n: number) {
  return String(n).padStart(2, "0");
}

/** CSV text: UTF-8 (with/without BOM), falling back to GBK/GB18030 common for Chinese Excel exports. */
export function decodeText(buf: Uint8Array): string {
  try {
    return new TextDecoder("utf-8", { fatal: true }).decode(buf).replace(/^﻿/, "");
  } catch {
    return new TextDecoder("gb18030").decode(buf);
  }
}

export function findSheet(wb: WorkbookGrid, sheet?: string): SheetGrid {
  if (sheet === undefined || sheet === "") {
    const first = wb.sheets.find((s) => !s.hidden) ?? wb.sheets[0];
    if (!first) throw new Error("工作簿中没有工作表。");
    return first;
  }
  const found =
    wb.sheets.find((s) => s.name === sheet) ??
    wb.sheets.find((s) => s.name.trim().toLowerCase() === sheet.trim().toLowerCase());
  if (!found) {
    throw new Error(`找不到工作表「${sheet}」。可用的工作表：${wb.sheets.map((s) => s.name).join("、")}`);
  }
  return found;
}
