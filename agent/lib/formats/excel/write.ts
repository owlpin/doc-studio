import { colLetter } from "./a1";
import { isExcelError } from "./expr";
import { withFuturePrefixes } from "./formula-compat";
import type { Cell, SheetGrid } from "./read";
import { columnType, resolveFormula, type Table } from "./table";

type ExcelJS = typeof import("exceljs");
type Worksheet = import("exceljs").Worksheet;
type Workbook = import("exceljs").Workbook;

export type SheetOut =
  | { name: string; table: Table }
  /** Copy a sheet's raw grid unchanged (used when the base isn't an .xlsx we can preserve). */
  | { name: string; grid: SheetGrid; /** The grid is a sheet read from a file: keep its formulas, and its dates as dates. */ typed?: boolean };

async function loadExcelJS(): Promise<ExcelJS> {
  const mod = (await import("exceljs")) as unknown as { default?: ExcelJS } & ExcelJS;
  return mod.default ?? mod;
}

/** Write a brand-new .xlsx with one styled sheet per table. */
export async function writeNewWorkbook(outPath: string, sheets: SheetOut[]): Promise<void> {
  const ExcelJS = await loadExcelJS();
  const wb = new ExcelJS.Workbook();
  wb.creator = "Doc Studio";
  for (const s of sheets) {
    const ws = wb.addWorksheet(safeSheetName(s.name));
    if ("table" in s) fillTable(ws, s.table);
    else fillGrid(ws, s.grid, s.typed);
  }
  await wb.xlsx.writeFile(outPath);
}

/**
 * Copy an existing .xlsx and replace one sheet's contents with `table`, keeping the
 * other sheets (styles, formulas, charts ExcelJS understands) as they were. The
 * replaced sheet keeps its position, tab color, and column widths by header name.
 */
export async function writeReplacingSheet(basePath: string, outPath: string, sheetName: string, table: Table) {
  const ExcelJS = await loadExcelJS();
  const wb = new ExcelJS.Workbook();
  await wb.xlsx.readFile(basePath);
  const old = wb.getWorksheet(sheetName);
  if (!old) throw new Error(`工作表「${sheetName}」不存在`);

  const widthsByHeader = new Map<string, number>();
  const headerRowNo = findHeaderRow(old);
  old.getRow(headerRowNo).eachCell((cell, col) => {
    const w = old.getColumn(col).width;
    if (w) widthsByHeader.set(String(cell.value ?? "").trim(), w);
  });
  const props = { tabColor: old.properties.tabColor };
  const orderNo = (old as unknown as { orderNo: number }).orderNo;
  wb.removeWorksheet(old.id);

  const ws = wb.addWorksheet(sheetName, { properties: props });
  (ws as unknown as { orderNo: number }).orderNo = orderNo;
  fillTable(ws, table, widthsByHeader);
  await wb.xlsx.writeFile(outPath);
}

/** Add sheets to a copy of an existing .xlsx (e.g. a report sheet). Resolves to warnings about charts that couldn't be kept. */
export async function writeAppendingSheets(basePath: string, outPath: string, sheets: SheetOut[]): Promise<string[]> {
  const ExcelJS = await loadExcelJS();
  const wb = new ExcelJS.Workbook();
  await wb.xlsx.readFile(basePath);
  const kept = wb.worksheets.map((w) => w.name);
  for (const s of sheets) {
    const ws = wb.addWorksheet(uniqueSheetName(s.name, wb.worksheets.map((w) => w.name)));
    if ("table" in s) fillTable(ws, s.table);
    else fillGrid(ws, s.grid, s.typed);
  }
  await wb.xlsx.writeFile(outPath);
  // ExcelJS drops charts, text boxes, filter criteria, newer data validations and sparklines: carry
  // the workbook's own over from the base file.
  const { readFile, writeFile } = await import("node:fs/promises");
  const { carryOverCharts } = await import("./carry-charts");
  const { carryOverExtensions } = await import("./carry-ext");
  const { fileFilters, writeFilterCriteria } = await import("./filter-xml");
  const written = await readFile(outPath);
  const base = await readFile(basePath);
  const sheetsKept = kept.map((name) => ({ from: name, to: name, restructured: false }));
  const carried = await carryOverCharts({ base, out: written, sheets: sheetsKept });
  const ext = await carryOverExtensions({ base, out: carried.out, sheets: sheetsKept });
  const filters = await fileFilters(base);
  const out = filters.length ? await writeFilterCriteria(ext.out, filters) : ext.out;
  if (out !== written) await writeFile(outPath, out);
  return [...carried.warnings, ...ext.warnings];
}

function findHeaderRow(ws: Worksheet): number {
  for (let r = 1; r <= Math.min(ws.rowCount, 20); r++) {
    if (ws.getRow(r).actualCellCount > 0) return r;
  }
  return 1;
}

function fillTable(ws: Worksheet, table: Table, widths = new Map<string, number>()) {
  const header = ws.addRow(table.columns);
  header.font = { bold: true };
  header.alignment = { vertical: "middle" };
  header.eachCell((cell) => {
    cell.fill = { type: "pattern", pattern: "solid", fgColor: { argb: "FFF2F2F2" } };
    cell.border = { bottom: { style: "thin", color: { argb: "FFBFBFBF" } } };
  });
  ws.views = [{ state: "frozen", ySplit: 1 }];

  const types = table.columns.map((_, c) => columnType(table.rows, c));
  const formulas = table.columns.map((_, c) => {
    const tpl = table.formulas?.[c];
    if (!tpl) return undefined;
    try {
      return resolveFormula(tpl, table.columns);
    } catch {
      return undefined; // referenced column was dropped -> keep computed values only
    }
  });

  table.rows.forEach((r, i) => {
    const excelRow = i + 2;
    ws.addRow(
      table.columns.map((_, c) => {
        const v = r[c] ?? null;
        const f = formulas[c];
        if (f) {
          const formula = f.replaceAll("{row}", String(excelRow));
          // Cached result: Excel errors are stored as error values, not text.
          return { formula, result: isExcelError(v) ? { error: v } : (v ?? undefined) };
        }
        if (types[c] === "date" && typeof v === "string") return toDate(v) ?? v;
        return v;
      }),
    );
  });

  table.columns.forEach((name, c) => {
    const col = ws.getColumn(c + 1);
    col.width = widths.get(name) ?? autoWidth(name, table.rows, c);
    if (types[c] === "date") {
      const hasTime = table.rows.some((r) => typeof r[c] === "string" && (r[c] as string).length > 10);
      col.numFmt = hasTime ? "yyyy-mm-dd hh:mm:ss" : "yyyy-mm-dd";
    }
  });
  if (table.rows.length > 0 && table.columns.length > 0) {
    ws.autoFilter = { from: "A1", to: `${colLetter(table.columns.length - 1)}1` };
  }
}

const GRID_DATE = /^\d{4}-\d{2}-\d{2}( \d{2}:\d{2}(:\d{2})?)?$/;

function fillGrid(ws: Worksheet, grid: SheetGrid, typed = false) {
  grid.rows.forEach((row, r) => {
    const added = ws.addRow(row.map((v) => v ?? null));
    if (!typed) return;
    // A sheet read from a file (.xls, CSV) holds dates as ISO text and formulas beside the values.
    row.forEach((v, c) => {
      const f = grid.formulas?.[r]?.[c];
      const cell = added.getCell(c + 1);
      if (f) cell.value = { formula: withFuturePrefixes(f), result: isExcelError(v) ? { error: v } : (v ?? undefined) } as never;
      else if (typeof v === "string" && GRID_DATE.test(v)) {
        const d = toDate(v);
        if (!d) return;
        cell.value = d;
        cell.numFmt = v.length > 10 ? "yyyy-mm-dd hh:mm:ss" : "yyyy-mm-dd";
      }
    });
  });
  for (const m of grid.merges) {
    try {
      ws.mergeCells(m);
    } catch {
      /* overlapping merges in odd files — skip */
    }
  }
}

function autoWidth(name: string, rows: Cell[][], c: number): number {
  const len = (s: string) => [...s].reduce((n, ch) => n + (ch.charCodeAt(0) > 255 ? 2 : 1), 0);
  let w = len(name);
  for (let i = 0; i < Math.min(rows.length, 500); i++) {
    const v = rows[i]![c];
    if (v != null) w = Math.max(w, len(String(v)));
  }
  return Math.min(Math.max(w + 2, 8), 60);
}

export function toDate(s: string): Date | undefined {
  const m = /^(\d{4})-(\d{2})-(\d{2})(?: (\d{2}):(\d{2})(?::(\d{2}))?)?$/.exec(s);
  if (!m) return undefined;
  // ExcelJS writes Dates as UTC serials; build in UTC so the cell shows the same wall time.
  return new Date(Date.UTC(+m[1]!, +m[2]! - 1, +m[3]!, +(m[4] ?? 0), +(m[5] ?? 0), +(m[6] ?? 0)));
}

export function safeSheetName(name: string): string {
  // Excel rejects \ / * ? : [ ], a leading or trailing apostrophe, and the reserved name "History".
  let cleaned = name.replace(/[\\/*?:[\]]/g, "_").trim().slice(0, 31).replace(/^'+|'+$/g, "").trim();
  if (!cleaned) cleaned = "Sheet";
  if (cleaned.toLowerCase() === "history") cleaned = `${cleaned}_`;
  return cleaned;
}

/** `safeSheetName(name)`, numbered ("名称 2") until it differs from `taken` ignoring case, as Excel requires. */
export function uniqueSheetName(name: string, taken: Iterable<string>): string {
  const used = new Set([...taken].map((t) => t.toLowerCase()));
  const base = safeSheetName(name);
  if (!used.has(base.toLowerCase())) return base;
  for (let i = 2; ; i++) {
    const suffix = ` ${i}`;
    const candidate = safeSheetName(`${base.slice(0, 31 - suffix.length)}${suffix}`);
    if (!used.has(candidate.toLowerCase())) return candidate;
  }
}

/** Grid -> CSV text (UTF-8 with BOM so Excel opens Chinese correctly). */
/** How a CSV file is written: separator, line break, BOM, a line break after the last row. */
export type CsvFormat = { sep: string; eol: string; bom: boolean; trailing: boolean };
const DEFAULT_CSV: CsvFormat = { sep: ",", eol: "\r\n", bom: true, trailing: false };

/**
 * The format of an existing CSV file, so a save writes it the same way: the separator its first line
 * uses most (outside quotes), its line break, whether it ends with one. A BOM is kept when there was one
 * or the file wasn't UTF-8 (a GBK export, written back as UTF-8: Excel needs the BOM to read it as such).
 */
export function csvFormatOf(buf: Uint8Array): CsvFormat {
  let text: string;
  let utf8 = true;
  try {
    text = new TextDecoder("utf-8", { fatal: true, ignoreBOM: true }).decode(buf);
  } catch {
    text = new TextDecoder("gb18030").decode(buf);
    utf8 = false;
  }
  if (!text) return DEFAULT_CSV;
  const bom = text.startsWith("﻿") || !utf8;
  const body = text.replace(/^﻿/, "");
  const counts = new Map<string, number>([[",", 0], [";", 0], ["\t", 0], ["|", 0]]);
  let quoted = false;
  let eol = "";
  for (let i = 0; i < body.length; i++) {
    const ch = body[i]!;
    if (ch === '"') quoted = !quoted;
    else if (!quoted && (ch === "\n" || ch === "\r")) {
      eol = ch === "\r" && body[i + 1] === "\n" ? "\r\n" : ch;
      break;
    } else if (!quoted && counts.has(ch)) counts.set(ch, counts.get(ch)! + 1);
  }
  let sep = ",";
  for (const [ch, n] of counts) if (n > counts.get(sep)!) sep = ch;
  return { sep, eol: eol || DEFAULT_CSV.eol, bom, trailing: /[\r\n]$/.test(body) };
}

export function gridToCsv(rows: Cell[][], fmt: CsvFormat = DEFAULT_CSV): string {
  const esc = (v: Cell) => {
    if (v === null) return "";
    const s = String(v);
    return s.includes(fmt.sep) || /["\n\r]/.test(s) ? `"${s.replaceAll('"', '""')}"` : s;
  };
  return (fmt.bom ? "﻿" : "") + rows.map((r) => r.map(esc).join(fmt.sep)).join(fmt.eol) + (fmt.trailing && rows.length ? fmt.eol : "");
}
