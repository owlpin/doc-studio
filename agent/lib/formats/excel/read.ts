import { randomBytes } from "node:crypto";
import { readFile, rename, rm, stat, writeFile } from "node:fs/promises";
import path from "node:path";
import v8 from "node:v8";
import type { Border, ConditionalFormat, DataValidation, SheetFilter } from "../../drafts/ops";
import { colLetter } from "./a1";
import { arrayFormula } from "./array-formula";
import { parseBorders, parseConditional, parseDxfs, parseFilter, parseFreeze, parseValidations } from "./rules";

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
  /**
   * The file's own formatting that the preview shows (fill and number format), row-aligned with
   * `rows` like `formulas`. Sparse; undefined for CSV.
   */
  fileStyles?: (Record<number, FileStyle> | undefined)[];
  /** Frozen panes in the file. */
  freeze?: { rows: number; cols: number };
  /** Hidden rows / columns (true at their index; sparse). As the draft has them once it changed them. */
  rowHidden?: boolean[];
  colHidden?: boolean[];
  /** Row heights set in the file, in points (null: the default height). Undefined for CSV. */
  rowHeights?: (number | null)[];
  /** Column widths set in the file, in Excel's units (characters; null: the default width). Undefined for CSV. */
  colWidths?: (number | null)[];
  /** The file's conditional formats of the kinds the draft can add (others are left out). */
  conditional?: ConditionalFormat[];
  /** The file's data validations of the kinds the draft can add (others are left out). */
  validations?: DataValidation[];
  /** The AutoFilter (range and the value criteria the draft can show). */
  filter?: SheetFilter;
};

/**
 * Formatting read from the file: a solid fill and an explicit font color (6-digit hex), a number
 * format other than General, horizontal alignment, bold and italic.
 */
export type FileStyle = {
  fill?: string;
  numFmt?: string;
  align?: "left" | "center" | "right";
  bold?: boolean;
  italic?: boolean;
  color?: string;
  /** Font size (points) and name when they differ from the workbook's default font; underline. */
  fontSize?: number;
  fontName?: string;
  underline?: boolean;
  /** Wrap text; vertical alignment when set. */
  wrap?: boolean;
  valign?: "top" | "middle" | "bottom";
  /** The sides with a line. */
  border?: Border;
};

export type WorkbookGrid = {
  sheets: SheetGrid[];
  /** Workbook-level defined names and what they refer to (e.g. 销售额 -> 明细!$D$2:$D$9). */
  definedNames: { name: string; ref: string }[];
};

const cache = new Map<string, { mtimeMs: number; size: number; wb: WorkbookGrid; cells: number }>();
/** Cells kept in memory across cached workbooks (a 200k × 8 sheet is 1.6M cells, ~150 MB); the newest is always kept. */
const CELL_BUDGET = 2_000_000;
/** Bump when the parsed shape changes, so stale on-disk caches are ignored. */
const GRID_FORMAT = 13;
/** Only persist parses slow enough to be worth it. */
const PERSIST_MIN_MS = 300;

const cellsOf = (wb: WorkbookGrid) => wb.sheets.reduce((n, s) => n + s.rows.length * Math.max(1, s.colCount), 0);
const gridCachePath = (filePath: string) => path.join(path.dirname(filePath), `.${path.basename(filePath)}.grid`);

/**
 * Read any supported spreadsheet (xlsx/xlsm/xls/csv) into plain grids. Cached in memory by
 * mtime. `persist` also keeps the parsed result next to the file (v8-serialized): loading it
 * takes ~60 ms instead of ~2 s for a 200k-row workbook, and the other process (agent server /
 * preview worker) and later app launches reuse it. Only for files we own (the workspace).
 */
export async function readWorkbook(
  filePath: string,
  opts: { persist?: boolean; persistMinMs?: number } = {},
): Promise<WorkbookGrid> {
  const st = await stat(filePath);
  const hit = cache.get(filePath);
  if (hit && hit.mtimeMs === st.mtimeMs && hit.size === st.size) {
    cache.delete(filePath);
    cache.set(filePath, hit); // LRU bump
    return hit.wb;
  }
  let wb = opts.persist ? await readPersisted(filePath, st) : undefined;
  if (!wb) {
    const t0 = performance.now();
    wb = await parseWorkbook(filePath);
    if (opts.persist && performance.now() - t0 >= (opts.persistMinMs ?? PERSIST_MIN_MS)) void persist(filePath, st, wb);
  }
  cache.set(filePath, { mtimeMs: st.mtimeMs, size: st.size, wb, cells: cellsOf(wb) });
  let total = 0;
  for (const e of cache.values()) total += e.cells;
  // Evict least recently used workbooks over the budget (always keep the newest one).
  for (const [key, e] of cache) {
    if (total <= CELL_BUDGET || cache.size <= 1) break;
    cache.delete(key);
    total -= e.cells;
  }
  return wb;
}

type Persisted = { format: number; size: number; mtimeMs: number; wb: WorkbookGrid };

async function readPersisted(filePath: string, st: { size: number; mtimeMs: number }): Promise<WorkbookGrid | undefined> {
  try {
    const data = v8.deserialize(await readFile(gridCachePath(filePath))) as Persisted;
    if (data.format === GRID_FORMAT && data.size === st.size && data.mtimeMs === st.mtimeMs) return data.wb;
  } catch {
    // missing or unreadable cache: parse the file
  }
  return undefined;
}

async function persist(filePath: string, st: { size: number; mtimeMs: number }, wb: WorkbookGrid) {
  const target = gridCachePath(filePath);
  const tmp = `${target}.${randomBytes(4).toString("hex")}.tmp`;
  try {
    const data: Persisted = { format: GRID_FORMAT, size: st.size, mtimeMs: st.mtimeMs, wb };
    await writeFile(tmp, v8.serialize(data));
    await rename(tmp, target); // atomic: a concurrent reader sees the old file or the new one
  } catch {
    await rm(tmp, { force: true }).catch(() => {});
  }
}

async function parseWorkbook(filePath: string): Promise<WorkbookGrid> {
  const XLSX = await import("xlsx");
  const buf = await readFile(filePath);
  const opts = { cellFormula: true, cellNF: true, cellStyles: true, bookFiles: true, cellDates: false, dense: true, sheetStubs: true } as const;
  const csv = filePath.toLowerCase().endsWith(".csv");
  const wb = csv
    ? XLSX.read(decodeText(buf), { ...opts, type: "string" })
    : XLSX.read(buf, { ...opts, type: "buffer" });

  // What SheetJS leaves out: a cell's alignment and font, frozen panes, conditional formats, validations.
  const extrasOf = csv ? () => ({}) as SheetExtras : sheetExtras(XLSX, wb);
  const hiddenFlags = wb.Workbook?.Sheets ?? [];
  // Older Mac workbooks count days from 1904: serial 0 is 1904-01-01, not 1900-01-00.
  const date1904 = Boolean((wb.Workbook?.WBProps as { date1904?: boolean } | undefined)?.date1904);
  return {
    sheets: wb.SheetNames.map((name, i) => {
      const ws = wb.Sheets[name]!;
      const ref = ws["!ref"];
      const range = ref ? XLSX.utils.decode_range(ref) : { e: { r: -1, c: -1 } };
      const data = (ws["!data"] ?? []) as (XlsxCell | undefined)[][];
      // Some exporters write a wrong <dimension> (e.g. A1:A21349 for a 30-column sheet): trust the cells too.
      let rowCount = range.e.r + 1;
      let colCount = range.e.c + 1;
      for (let r = 0; r < data.length; r++) {
        const src = data[r];
        if (!src) continue;
        for (let c = src.length - 1; c >= colCount; c--) {
          if (src[c]) {
            colCount = c + 1;
            break;
          }
        }
        if (r >= rowCount && src.some(Boolean)) rowCount = r + 1;
      }
      let formulaCount = 0;
      const refs = new Set<string>();
      const rows: Cell[][] = [];
      const formulas: (Record<number, string> | undefined)[] = [];
      const fileStyles: (Record<number, FileStyle> | undefined)[] = [];
      for (let r = 0; r < rowCount; r++) {
        const src = data[r];
        const row: Cell[] = new Array(colCount).fill(null);
        if (src) {
          for (let c = 0; c < colCount; c++) {
            const cell = src[c];
            if (!cell) continue;
            if (cell.f) {
              formulaCount++;
              // An array formula (its anchor cell; the others of its range hold values): see array-formula.
              const range = typeof cell.F === "string" ? XLSX.utils.decode_range(cell.F) : undefined;
              (formulas[r] ??= {})[c] = range ? arrayFormula(cell.f, range.e.r - range.s.r + 1, range.e.c - range.s.c + 1) : cell.f;
              for (const ref of sheetRefs(cell.f)) refs.add(ref);
            }
            row[c] = csv ? csvCellValue(cell, XLSX.SSF, date1904) : cellValue(cell, XLSX.SSF, date1904);
            if (!csv) {
              const style = fileStyle(cell);
              if (style) (fileStyles[r] ??= {})[c] = style;
            }
          }
        }
        rows.push(row);
      }
      const extras = extrasOf(i);
      extras.styles?.((r, c, style) => {
        if (r >= rowCount || c >= colCount) return;
        const row = (fileStyles[r] ??= {});
        row[c] = { ...row[c], ...style };
      });
      const merges = ((ws["!merges"] ?? []) as { s: { r: number; c: number }; e: { r: number; c: number } }[]).map(
        (m) => `${colLetter(m.s.c)}${m.s.r + 1}:${colLetter(m.e.c)}${m.e.r + 1}`,
      );
      const colWidths = Array.from(((ws["!cols"] ?? []) as ({ width?: number } | undefined)[]), (col) =>
        col?.width && Number.isFinite(col.width) ? col.width : null,
      );
      while (colWidths.length && colWidths.at(-1) === null) colWidths.pop();
      const rowHeights = Array.from(((ws["!rows"] ?? []) as ({ hpt?: number } | undefined)[]), (row) =>
        row?.hpt && Number.isFinite(row.hpt) ? row.hpt : null,
      );
      while (rowHeights.length && rowHeights.at(-1) === null) rowHeights.pop();
      const flags = (list: ({ hidden?: boolean } | undefined)[] | undefined) => {
        const out: boolean[] = [];
        (list ?? []).forEach((x, i) => x?.hidden && (out[i] = true));
        return out.length ? out : undefined;
      };
      const rowHidden = csv ? undefined : flags(ws["!rows"] as never);
      const colHidden = csv ? undefined : flags(ws["!cols"] as never);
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
        ...(csv ? {} : { fileStyles }),
        ...(colWidths.length && !csv ? { colWidths } : {}),
        ...(rowHeights.length && !csv ? { rowHeights } : {}),
        ...(rowHidden ? { rowHidden } : {}),
        ...(colHidden ? { colHidden } : {}),
        ...(extras.freeze ? { freeze: extras.freeze } : {}),
        ...(extras.conditional ? { conditional: extras.conditional } : {}),
        ...(extras.validations ? { validations: extras.validations } : {}),
        ...(extras.filter ? { filter: extras.filter } : {}),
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

type XlsxCell = {
  t: string;
  v?: unknown;
  w?: string;
  z?: string | number;
  f?: string;
  /** The range of the array formula the cell is in. */
  F?: string;
  /** With cellStyles: the cell's fill (SheetJS reads fills, not fonts or alignment). */
  s?: { patternType?: string; fgColor?: { rgb?: string } };
};

/** The fill and number format the preview shows for a cell, if it has either. */
function fileStyle(cell: XlsxCell): FileStyle | undefined {
  const rgb = cell.s?.patternType === "solid" ? cell.s.fgColor?.rgb : undefined;
  const fill = rgb && /^([0-9A-Fa-f]{2})?[0-9A-Fa-f]{6}$/.test(rgb) ? rgb.slice(-6).toUpperCase() : undefined;
  const numFmt = typeof cell.z === "string" && cell.z !== "General" ? cell.z : undefined;
  if (!fill && !numFmt) return undefined;
  return { ...(fill ? { fill } : {}), ...(numFmt ? { numFmt } : {}) };
}
type Ssf = typeof import("xlsx").SSF;

type Xf = { fontId?: number; borderId?: number | string; alignment?: { horizontal?: string; vertical?: string; wrapText?: boolean | string | number } };
type Font = {
  bold?: boolean | number;
  italic?: boolean | number;
  underline?: boolean | number | string;
  sz?: number | string;
  name?: string;
  color?: { rgb?: string; theme?: number; index?: number; auto?: boolean };
};

/** Alignment, bold, italic and an explicit color from a cell style (the default font is ignored). */
function xfStyle(xf: Xf, fonts: Font[], borders: (Border | undefined)[]): FileStyle | undefined {
  const o: FileStyle = {};
  const border = xf.borderId !== undefined ? borders[Number(xf.borderId)] : undefined;
  if (border) o.border = border;
  const h = xf.alignment?.horizontal;
  if (h === "left" || h === "center" || h === "right") o.align = h;
  const v = xf.alignment?.vertical;
  if (v === "top" || v === "bottom") o.valign = v;
  else if (v === "center") o.valign = "middle";
  const wrap = xf.alignment?.wrapText;
  if (wrap === true || wrap === 1 || wrap === "1" || wrap === "true") o.wrap = true;
  const font = xf.fontId ? fonts[xf.fontId] : undefined;
  if (font?.bold) o.bold = true;
  if (font?.italic) o.italic = true;
  if (font?.underline && font.underline !== "none") o.underline = true;
  // Size and name only where they differ from the default font (fonts[0]), which the preview uses.
  const sz = Number(font?.sz);
  if (font && sz > 0 && sz !== Number(fonts[0]?.sz ?? 11)) o.fontSize = sz;
  if (font?.name && font.name !== fonts[0]?.name) o.fontName = font.name;
  const col = font?.color;
  // Theme and indexed colors are left out: only a color picked as RGB is shown.
  if (col?.rgb && col.theme === undefined && col.index === undefined && !col.auto && /^[0-9A-Fa-f]{6}$/.test(col.rgb)) o.color = col.rgb.toUpperCase();
  return Object.keys(o).length ? o : undefined;
}

/** What a sheet's XML adds to SheetJS's parse: cell alignment and fonts, frozen panes, our kinds of rules. */
type SheetExtras = {
  /** Calls `each` with the alignment / font of every cell whose style sets them. */
  styles?: (each: (r: number, c: number, style: FileStyle) => void) => void;
  freeze?: { rows: number; cols: number };
  conditional?: ConditionalFormat[];
  validations?: DataValidation[];
  /** The AutoFilter (range and the value criteria the draft can show). */
  filter?: SheetFilter;
};

/**
 * Per sheet (in workbook order), what SheetJS leaves out of an .xlsx: a cell's alignment and font
 * (it keeps only the fill), frozen panes, conditional formats and data validations. Read from the
 * zip entries SheetJS already inflated (`bookFiles`).
 */
function sheetExtras(XLSX: typeof import("xlsx"), wb: import("xlsx").WorkBook): (i: number) => SheetExtras {
  const files = (wb as { files?: Record<string, { content?: Uint8Array }> }).files;
  const bytes = (p: string) => {
    const c = files?.[p]?.content;
    return c ? Buffer.from(c.buffer, c.byteOffset, c.byteLength) : undefined;
  };
  const text = (p: string) => bytes(p)?.toString("utf8") ?? "";
  try {
    const styles = (wb as { Styles?: { CellXf?: Xf[]; Fonts?: Font[] } }).Styles;
    const borders = parseBorders(text("xl/styles.xml"));
    const byXf = (styles?.CellXf ?? []).map((xf) => xfStyle(xf, styles?.Fonts ?? [], borders));
    const anyXf = byXf.some(Boolean);
    let dxfs: ReturnType<typeof parseDxfs> | undefined;
    const targets = new Map<string, string>();
    for (const m of text("xl/_rels/workbook.xml.rels").matchAll(/<Relationship\b[^>]*>/g)) {
      const id = /\bId="([^"]+)"/.exec(m[0])?.[1];
      const target = /\bTarget="([^"]+)"/.exec(m[0])?.[1];
      if (id && target) targets.set(id, target.startsWith("/") ? target.slice(1) : `xl/${target}`);
    }
    const paths = [...text("xl/workbook.xml").matchAll(/<(?:\w+:)?sheet\b[^>]*>/g)].map((m) => {
      const id = /\s(?:\w+:)?id="([^"]+)"/.exec(m[0])?.[1];
      return id ? targets.get(id) : undefined;
    });
    return (i) => {
      const p = paths[i];
      const xml = p ? bytes(p) : undefined;
      if (!xml) return {};
      try {
        // Panes come before the cells, rules after them: only those ends are decoded.
        const start = xml.indexOf("<sheetData");
        const end = xml.lastIndexOf("</sheetData>");
        const head = xml.subarray(0, start < 0 ? xml.length : start).toString("utf8");
        const tail = end < 0 ? "" : xml.subarray(end).toString("utf8");
        const out: SheetExtras = {};
        const freeze = parseFreeze(head);
        if (freeze) out.freeze = freeze;
        if (tail.includes("<conditionalFormatting")) {
          dxfs ??= parseDxfs(text("xl/styles.xml"));
          const cf = parseConditional(tail, dxfs);
          if (cf.length) out.conditional = cf;
        }
        if (tail.includes("<autoFilter")) {
          const filter = parseFilter(tail);
          if (filter) out.filter = filter;
        }
        if (tail.includes("<dataValidation")) {
          const dv = parseValidations(tail);
          if (dv.length) out.validations = dv;
        }
        if (anyXf)
          out.styles = (each) => {
            let r = -1;
            let c = -1;
            for (const m of xml.toString("utf8").matchAll(/<(row|c)\b([^>]*)>/g)) {
              const attrs = m[2]!;
              const ref = /\br="([^"]+)"/.exec(attrs)?.[1];
              if (m[1] === "row") {
                r = ref ? Number(ref) - 1 : r + 1;
                c = -1;
                continue;
              }
              if (ref) {
                const a = XLSX.utils.decode_cell(ref);
                r = a.r;
                c = a.c;
              } else c++;
              const s = /\bs="(\d+)"/.exec(attrs)?.[1];
              const style = s ? byXf[Number(s)] : undefined;
              if (style) each(r, c, style);
            }
          };
        return out;
      } catch {
        return {};
      }
    };
  } catch {
    return () => ({});
  }
}

function cellValue(cell: XlsxCell, SSF: Ssf, date1904 = false): Cell {
  switch (cell.t) {
    case "n": {
      const v = cell.v as number;
      if (!Number.isFinite(v)) return null;
      if (cell.z !== undefined && SSF.is_date(cell.z)) return excelDateToString(v, SSF, String(cell.z), date1904);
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

/**
 * CSV has no types: SheetJS guesses them, which loses data once the sheet is written back
 * (ID numbers past 15 digits round, "00123" loses its zeros, "45%" becomes 0.45, "TRUE" becomes
 * "true"). Keep a guessed number only when it is a plain decimal that survives the round trip;
 * everything else stays as the text that was in the file.
 */
function csvCellValue(cell: XlsxCell, SSF: Ssf, date1904 = false): Cell {
  if ((cell.t === "n" || cell.t === "b" || cell.t === "d") && !cell.f && typeof cell.w === "string") {
    const w = cell.w.trim();
    if (cell.t === "n" && isPlainNumber(w)) return Number(w);
    return cell.w === "" ? null : cell.w;
  }
  return cellValue(cell, SSF, date1904);
}

/** "12", "-3.5", "0.25", "1.50" — but not "00123", "1e5", "45%" or digits past double precision. */
function isPlainNumber(s: string): boolean {
  if (!/^-?(0|[1-9]\d*)(\.\d+)?$/.test(s)) return false;
  const digits = s.replace(/^-/, "").replace(".", "").replace(/^0+/, "");
  return digits.length <= 15;
}

/**
 * Serial date -> "YYYY-MM-DD" or "YYYY-MM-DD HH:mm:ss" (no timezone shifting). A time-only format
 * (hh:mm, [h]:mm:ss…) gives "HH:mm[:ss]" instead of a date on 1900-01-00; elapsed formats ([h])
 * keep hours past 24.
 */
function excelDateToString(serial: number, SSF: Ssf, format = "", date1904 = false): string {
  const fmt = format
    .toLowerCase()
    .replace(/"[^"]*"/g, "")
    .replace(/\\./g, "")
    .replace(/\[(?![hms]+\])[^\]]*\]/g, "");
  if (!/[yd]/.test(fmt) && /[hs]/.test(fmt)) {
    const elapsed = /\[h+\]/.test(fmt);
    const secs = Math.round((elapsed ? serial : serial - Math.floor(serial)) * 86_400);
    const h = Math.floor(secs / 3600);
    const time = `${elapsed ? String(h) : pad(h % 24)}:${pad(Math.floor(secs / 60) % 60)}`;
    return /s/.test(fmt) ? `${time}:${pad(secs % 60)}` : time;
  }
  const d = SSF.parse_date_code(serial, { date1904 });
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
