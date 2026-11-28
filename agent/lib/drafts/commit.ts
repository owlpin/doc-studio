import { carryOverCharts, type SheetFate } from "../formats/excel/carry-charts";
import { isExcelError } from "../formats/excel/expr";
import { withFuturePrefixes } from "../formats/excel/formula-compat";
import type { Cell } from "../formats/excel/read";
import { gridToCsv, safeSheetName, toDate } from "../formats/excel/write";
import type { DraftState, SheetState } from "./engine";

type ExcelJS = typeof import("exceljs");
type Worksheet = import("exceljs").Worksheet;
type ExcelCell = import("exceljs").Cell;
type Style = Partial<import("exceljs").Style>;

const DATE_RE = /^\d{4}-\d{2}-\d{2}( \d{2}:\d{2}(:\d{2})?)?$/;

async function loadExcelJS(): Promise<ExcelJS> {
  const mod = (await import("exceljs")) as unknown as { default?: ExcelJS } & ExcelJS;
  return mod.default ?? mod;
}

async function dateFormatTest(): Promise<(fmt: string | undefined) => boolean> {
  const XLSX = await import("xlsx");
  return (fmt) => {
    if (!fmt || fmt === "General") return false;
    try {
      return XLSX.SSF.is_date(fmt);
    } catch {
      return false;
    }
  };
}

/**
 * Write the draft `final` (whose origins index into `base`) as a file at `outPath`.
 * xlsx/xlsm bases are patched in place: untouched cells keep their raw value and style, moved
 * cells carry their style along, merges/row heights/column widths follow their rows and columns.
 * Returns warnings for things that could not be carried over.
 */
export async function writeDraft(opts: {
  basePath: string;
  baseExt: string;
  base: DraftState;
  final: DraftState;
  outPath: string;
  outExt: string;
}): Promise<string[]> {
  const { base, final, outPath } = opts;
  if (opts.outExt === "csv") {
    const s = final.sheets[0]!;
    const rows = s.rows.map((row, r) => row.map((v, c) => (v === null && s.formulas[r]?.[c] ? `=${s.formulas[r]![c]}` : v)));
    const { writeFile } = await import("node:fs/promises");
    await writeFile(outPath, gridToCsv(rows), "utf8");
    return [];
  }
  const ExcelJS = await loadExcelJS();
  const isDateFmt = await dateFormatTest();
  const warnings: string[] = [];
  const wb = new ExcelJS.Workbook();
  const patching = opts.baseExt === "xlsx" || opts.baseExt === "xlsm";
  if (patching) await wb.xlsx.readFile(opts.basePath);
  else wb.creator = "Doc Studio";
  let wroteFormula = false;

  const writeValue = (cell: ExcelCell, v: Cell, f: string | undefined, numFmt: string | undefined) => {
    if (f) {
      wroteFormula = true;
      cell.value = { formula: withFuturePrefixes(f), result: isExcelError(v) ? { error: v } : (v ?? undefined) } as never;
      return;
    }
    if (typeof v === "string" && DATE_RE.test(v)) {
      const d = toDate(v);
      if (d) {
        cell.value = d;
        if (!isDateFmt(numFmt)) cell.numFmt = v.length > 10 ? "yyyy-mm-dd hh:mm:ss" : "yyyy-mm-dd";
        return;
      }
    }
    cell.value = v;
  };

  // Sheets are matched by identity (sheetOrigin), so renamed sheets keep their worksheet, and
  // copies start from a cell-by-cell copy of their source worksheet.
  const source = new Map((patching ? wb.worksheets : []).map((ws) => [ws.name, ws]));
  const used = new Set<Worksheet>();
  const placed: { ws: Worksheet; name: string }[] = [];
  const fates: SheetFate[] = [];
  let tmp = 0;
  for (const fs of final.sheets) {
    const origin = fs.sheetOrigin ? source.get(fs.sheetOrigin) : undefined;
    const from = !origin && fs.copiedFrom ? source.get(fs.copiedFrom) : undefined;
    const bs = base.sheets.find((s) => s.name === (origin ? fs.sheetOrigin : fs.copiedFrom));
    let ws: Worksheet;
    if (origin && bs) ws = origin;
    else if (from && bs) {
      ws = wb.addWorksheet(`__ds_tmp_${tmp++}`);
      copyWorksheet(from, ws);
    } else {
      ws = wb.addWorksheet(`__ds_tmp_${tmp++}`);
      placed.push({ ws, name: fs.name });
      used.add(ws);
      fs.rows.forEach((row, r) => row.forEach((v, c) => {
        if (v !== null || fs.formulas[r]?.[c]) writeValue(ws.getCell(r + 1, c + 1), v, fs.formulas[r]?.[c], undefined);
      }));
      applyStyles(ws, fs);
      continue;
    }
    used.add(ws);
    placed.push({ ws, name: fs.name });
    const identity =
      fs.rowOrigin.length === bs.rows.length &&
      fs.colCount === bs.colCount &&
      fs.rowOrigin.every((o, i) => o === i) &&
      fs.colOrigin.every((o, i) => o === i);
    if (ws === origin) fates.push({ from: fs.sheetOrigin!, to: safeSheetName(fs.name), restructured: !identity });
    if (identity) patchCells(ws, bs, fs, writeValue);
    else warnings.push(...rebuildSheet(ws, bs, fs, writeValue));
    applyStyles(ws, fs);
  }
  for (const ws of [...source.values()]) if (!used.has(ws)) wb.removeWorksheet(ws.id);
  if (patching) retargetDefinedNames(wb, final, new Set(source.keys()));
  // Two passes so swapping names (A <-> B) never collides; orderNo sets the tab order.
  placed.forEach(({ ws }, i) => (ws.name = `__ds_name_${i}`));
  placed.forEach(({ ws, name }, i) => {
    ws.name = safeSheetName(name);
    (ws as unknown as { orderNo: number }).orderNo = i;
  });
  if (wroteFormula) wb.calcProperties = { ...wb.calcProperties, fullCalcOnLoad: true };
  await wb.xlsx.writeFile(outPath);
  if (patching) {
    // ExcelJS drops charts: carry them over from the base file.
    const { readFile, writeFile } = await import("node:fs/promises");
    const written = await readFile(outPath);
    const carried = await carryOverCharts({ base: await readFile(opts.basePath), out: written, sheets: fates });
    if (carried.out !== written) await writeFile(outPath, carried.out);
    warnings.push(...carried.warnings);
  }
  return warnings;
}

const CF_OPS = { gt: "greaterThan", gte: "greaterThanOrEqual", lt: "lessThan", lte: "lessThanOrEqual", eq: "equal", ne: "notEqual" } as const;

/** Conditional formats added in the draft, as real Excel rules. */
function applyConditional(ws: Worksheet, fs: SheetState) {
  for (const f of fs.conditional ?? []) {
    const ref = `${colLetterOf(f.c0)}${f.r0 + 1}:${colLetterOf(f.c1)}${f.r1 + 1}`;
    const style: Style = {};
    if (f.style.fill) style.fill = { type: "pattern", pattern: "solid", bgColor: { argb: `FF${f.style.fill.toUpperCase()}` } };
    if (f.style.color || f.style.bold) style.font = { ...(f.style.color ? { color: { argb: `FF${f.style.color.toUpperCase()}` } } : {}), ...(f.style.bold ? { bold: true } : {}) };
    const lit = (v: number | string) => (typeof v === "number" ? String(v) : `"${v.replace(/"/g, '""')}"`);
    const w = f.when;
    const rule =
      w.type === "compare"
        ? { type: "cellIs", operator: CF_OPS[w.op], formulae: [lit(w.value)], style }
        : w.type === "between"
          ? { type: "cellIs", operator: "between", formulae: [lit(w.min), lit(w.max)], style }
          : // ExcelJS builds containsText's SEARCH("text") without escaping quotes: write the expression ourselves.
            {
              type: "expression",
              formulae: [`NOT(ISERROR(SEARCH("${w.text.replace(/"/g, '""')}",${colLetterOf(f.c0)}${f.r0 + 1})))`],
              style,
            };
    ws.addConditionalFormatting({ ref, rules: [{ priority: 1, ...rule } as never] });
  }
}

/** Data validations added in the draft (dropdown lists / number ranges), with an error message. */
function applyValidations(ws: Worksheet, fs: SheetState) {
  // Present at runtime, missing from ExcelJS's typings.
  const dv = (ws as unknown as { dataValidations: { add(ref: string, v: Record<string, unknown>): void } }).dataValidations;
  for (const v of fs.validations ?? []) {
    const ref = `${colLetterOf(v.c0)}${v.r0 + 1}:${colLetterOf(v.c1)}${v.r1 + 1}`;
    const base = { allowBlank: true, showErrorMessage: true, errorStyle: "stop", errorTitle: "输入无效" };
    if (v.rule.type === "list") {
      const list = v.rule.values.map((x) => x.replace(/"/g, '""')).join(",");
      dv.add(ref, { ...base, type: "list", formulae: [`"${list}"`], error: `请从列表中选择：${v.rule.values.join("、").slice(0, 200)}` });
    } else {
      const { min, max, integer } = v.rule;
      const type = integer ? "whole" : "decimal";
      // No bounds ("integers only" / "numbers only"): accept the whole range of the type.
      const lo = min ?? (max === undefined ? (integer ? -2147483648 : -1e307) : undefined);
      const hi = max ?? (min === undefined ? (integer ? 2147483647 : 1e307) : undefined);
      const operator = lo !== undefined && hi !== undefined ? "between" : lo !== undefined ? "greaterThanOrEqual" : "lessThanOrEqual";
      const formulae = lo !== undefined && hi !== undefined ? [lo, hi] : [lo ?? hi!];
      const range =
        min !== undefined && max !== undefined ? `（${min} 到 ${max}）` : min !== undefined ? `（≥ ${min}）` : max !== undefined ? `（≤ ${max}）` : "";
      dv.add(ref, { ...base, type, operator, formulae, error: `请输入${integer ? "整数" : "数字"}${range}` });
    }
  }
}

function applyStyles(ws: Worksheet, fs: SheetState) {
  applyConditional(ws, fs);
  applyValidations(ws, fs);
  if (fs.freeze) {
    const { rows, cols } = fs.freeze;
    ws.views = rows || cols ? [{ state: "frozen", xSplit: cols, ySplit: rows, topLeftCell: `${colLetterOf(cols)}${rows + 1}` }] : [{ state: "normal" }];
  }
  fs.styles.forEach((rec, r) => {
    if (!rec) return;
    for (const [k, st] of Object.entries(rec)) {
      const cell = ws.getCell(r + 1, Number(k) + 1);
      // ExcelJS may share one style object between cells: detach before changing it.
      cell.style = st.clear ? {} : { ...cell.style };
      if (st.bold !== undefined || st.italic !== undefined || st.color !== undefined) {
        const font = { ...(st.clear ? {} : cell.font) } as NonNullable<Style["font"]>;
        if (st.bold !== undefined && st.bold !== null) font.bold = st.bold;
        if (st.italic !== undefined && st.italic !== null) font.italic = st.italic;
        if (st.color) font.color = { argb: `FF${st.color.toUpperCase()}` };
        cell.font = font;
      }
      if (st.fill) cell.fill = { type: "pattern", pattern: "solid", fgColor: { argb: `FF${st.fill.toUpperCase()}` } };
      if (st.align) cell.alignment = { ...(st.clear ? {} : cell.alignment), horizontal: st.align };
      if (st.numFmt) cell.numFmt = st.numFmt;
    }
  });
}

/**
 * Workbook-level names (e.g. 税率 = Sheet1!$B$1) follow renamed sheets; names pointing only at
 * deleted sheets are dropped instead of being left dangling.
 */
function retargetDefinedNames(wb: import("exceljs").Workbook, final: DraftState, baseNames: Set<string>) {
  const renamed = new Map<string, string>();
  for (const s of final.sheets) if (s.sheetOrigin && s.sheetOrigin !== s.name) renamed.set(s.sheetOrigin.toLowerCase(), s.name);
  const kept = new Set(final.sheets.map((s) => s.sheetOrigin?.toLowerCase()).filter(Boolean));
  const deleted = new Set([...baseNames].map((n) => n.toLowerCase()).filter((n) => !kept.has(n)));
  if (!renamed.size && !deleted.size) return;
  const names = wb.definedNames as unknown as { model: { name: string; ranges: string[] }[] };
  const quote = (n: string) => (/^[A-Za-z_\u00C0-\uFFFF][\w.\u00C0-\uFFFF]*$/.test(n) ? n : `'${n.replace(/'/g, "''")}'`);
  names.model = names.model.map((d) => ({
    ...d,
    ranges: d.ranges.flatMap((range) => {
      const m = /^(?:'((?:[^']|'')+)'|([^!]+))!(.+)$/.exec(range);
      if (!m) return [range];
      const sheet = (m[1] !== undefined ? m[1].replace(/''/g, "'") : m[2]!).toLowerCase();
      if (deleted.has(sheet)) return [];
      const to = renamed.get(sheet);
      return [to ? `${quote(to)}!${m[3]}` : range];
    }),
  }));
}

/** Cell values, styles, sizes, merges and frozen panes of `src` into the empty `dst`. */
function copyWorksheet(src: Worksheet, dst: Worksheet) {
  let maxCol = 0;
  src.eachRow({ includeEmpty: true }, (row, rn) => {
    const out = dst.getRow(rn);
    if (row.height) out.height = row.height;
    row.eachCell({ includeEmpty: true }, (cell, cn) => {
      maxCol = Math.max(maxCol, cn);
      const target = out.getCell(cn);
      target.value = cell.value;
      target.style = JSON.parse(JSON.stringify(cell.style ?? {}));
    });
  });
  for (let c = 1; c <= maxCol; c++) {
    const w = src.getColumn(c).width;
    if (w) dst.getColumn(c).width = w;
  }
  const merges = Object.values((src as unknown as { _merges: Record<string, { range: string }> })._merges ?? {});
  for (const m of merges) dst.mergeCells(m.range);
  dst.views = JSON.parse(JSON.stringify(src.views ?? []));
  // The source's own conditional formats and data validations come along too.
  const from = src as unknown as { conditionalFormattings?: unknown[]; dataValidations?: { model: Record<string, unknown> } };
  const to = dst as unknown as typeof from;
  if (from.conditionalFormattings?.length) to.conditionalFormattings = JSON.parse(JSON.stringify(from.conditionalFormattings));
  if (from.dataValidations && to.dataValidations) to.dataValidations.model = JSON.parse(JSON.stringify(from.dataValidations.model ?? {}));
}

type WriteValue = (cell: ExcelCell, v: Cell, f: string | undefined, numFmt: string | undefined) => void;

/** A shared-formula master (`shareType: "shared"`) or clone (`sharedFormula: "B2"`). */
function isSharedFormula(value: ExcelCell["value"]): boolean {
  if (!value || typeof value !== "object") return false;
  return "sharedFormula" in value || (value as { shareType?: string }).shareType === "shared";
}

function sameCell(bs: SheetState, ro: number, co: number, fs: SheetState, r: number, c: number) {
  const bf = bs.formulas[ro]?.[co];
  const ff = fs.formulas[r]?.[c];
  return (bs.rows[ro]?.[co] ?? null) === (fs.rows[r]?.[c] ?? null) && Boolean(bf) === Boolean(ff) && (!ff || ff === bf);
}

/** Same layout: only rewrite cells whose value or formula changed. */
function patchCells(ws: Worksheet, bs: SheetState, fs: SheetState, writeValue: WriteValue) {
  fs.rows.forEach((row, r) => {
    for (let c = 0; c < row.length; c++) {
      if (sameCell(bs, r, c, fs, r, c)) continue;
      const cell = ws.getCell(r + 1, c + 1);
      writeValue(cell, row[c] ?? null, fs.formulas[r]?.[c], cell.numFmt);
    }
  });
}

/** Rows/columns moved, were inserted or deleted: re-lay the sheet, carrying styles by origin. */
function rebuildSheet(ws: Worksheet, bs: SheetState, fs: SheetState, writeValue: WriteValue): string[] {
  const warnings: string[] = [];
  const internal = ws as unknown as { _merges: Record<string, { range: string }> };
  const merges = Object.values(internal._merges ?? {}).map((m) => m.range);
  for (const m of merges) ws.unMergeCells(m);

  type Snap = { value: ExcelCell["value"]; style: Style };
  const snap = new Map<number, Map<number, Snap>>();
  const heights = new Map<number, number | undefined>();
  let maxRow = 0;
  let maxCol = 0;
  ws.eachRow({ includeEmpty: true }, (row, rn) => {
    maxRow = Math.max(maxRow, rn);
    heights.set(rn, row.height);
    const cells = new Map<number, Snap>();
    row.eachCell({ includeEmpty: true }, (cell, cn) => {
      maxCol = Math.max(maxCol, cn);
      cells.set(cn, { value: cell.value, style: cell.style });
    });
    snap.set(rn, cells);
  });
  const widths: (number | undefined)[] = [];
  for (let c = 1; c <= Math.max(maxCol, bs.colCount); c++) widths[c] = ws.getColumn(c).width;

  // Clear everything, then write the new layout.
  for (const [rn, cells] of snap) {
    const row = ws.getRow(rn);
    for (const cn of cells.keys()) {
      const cell = row.getCell(cn);
      cell.value = null;
      cell.style = {};
    }
    row.height = undefined as unknown as number;
  }

  let prevRowStyles: (Style | undefined)[] = [];
  fs.rows.forEach((row, r) => {
    const ro = fs.rowOrigin[r];
    const rowStyles: (Style | undefined)[] = [];
    for (let c = 0; c < fs.colCount; c++) {
      const co = fs.colOrigin[c];
      const src = ro !== null && co !== null ? snap.get(ro + 1)?.get(co + 1) : undefined;
      // New rows take the style of the row above; new columns the column to the left.
      const style = src?.style ?? (ro === null ? prevRowStyles[c] : co === null ? rowStyles[c - 1] : undefined);
      rowStyles.push(style);
      const v = row[c] ?? null;
      const f = fs.formulas[r]?.[c];
      if (!style && v === null && !f && !src) continue;
      const cell = ws.getCell(r + 1, c + 1);
      if (style) cell.style = style;
      // Shared formulas point at a master cell by address, which may have moved or gone: write
      // those from the expanded formula text instead of copying the ExcelJS value.
      if (src && ro !== null && co !== null && sameCell(bs, ro, co, fs, r, c) && !isSharedFormula(src.value)) cell.value = src.value;
      else if (v !== null || f) writeValue(cell, v, f, style?.numFmt);
    }
    prevRowStyles = rowStyles;
    if (ro !== null && heights.get(ro + 1)) ws.getRow(r + 1).height = heights.get(ro + 1)!;
  });

  for (let c = 0; c < fs.colCount; c++) {
    const co = fs.colOrigin[c];
    // Existing columns keep their width; new ones copy the column to their left.
    const w = co !== null ? widths[co + 1] : c > 0 ? ws.getColumn(c).width : undefined;
    ws.getColumn(c + 1).width = w as number;
  }

  // Merges follow their cells when the whole block survived intact.
  const rowAt = new Map<number, number>();
  fs.rowOrigin.forEach((o, r) => o !== null && rowAt.set(o, r));
  const colAt = new Map<number, number>();
  fs.colOrigin.forEach((o, c) => o !== null && colAt.set(o, c));
  const dropped: string[] = [];
  for (const m of merges) {
    const [tl, br] = m.split(":").map(parseAddr) as [{ r: number; c: number }, { r: number; c: number }];
    const r1 = rowAt.get(tl.r);
    const r2 = rowAt.get(br.r);
    const c1 = colAt.get(tl.c);
    const c2 = colAt.get(br.c);
    if (r1 !== undefined && r2 !== undefined && c1 !== undefined && c2 !== undefined && r2 - r1 === br.r - tl.r && c2 - c1 === br.c - tl.c) {
      try {
        ws.mergeCells(r1 + 1, c1 + 1, r2 + 1, c2 + 1);
        continue;
      } catch {
        /* overlaps a new merge */
      }
    }
    dropped.push(m);
  }
  if (dropped.length) warnings.push(`工作表「${fs.name}」的合并单元格 ${dropped.slice(0, 5).join("、")} 因行列变化已取消合并`);
  const cf = (ws as unknown as { conditionalFormattings?: unknown[] }).conditionalFormattings;
  if (cf?.length) warnings.push(`工作表「${fs.name}」的条件格式按原区域保留，行列变化后请在 Excel 中核对范围`);
  return warnings;
}

function colLetterOf(i: number) {
  let n = i + 1;
  let out = "";
  while (n > 0) {
    const m = (n - 1) % 26;
    out = String.fromCharCode(65 + m) + out;
    n = Math.floor((n - 1) / 26);
  }
  return out;
}

function parseAddr(a: string): { r: number; c: number } {
  const m = /^\$?([A-Z]+)\$?(\d+)$/.exec(a)!;
  let c = 0;
  for (const ch of m[1]!) c = c * 26 + (ch.charCodeAt(0) - 64);
  return { r: Number(m[2]) - 1, c: c - 1 };
}
