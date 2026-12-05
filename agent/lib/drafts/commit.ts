import { carryOverCharts, type SheetFate } from "../formats/excel/carry-charts";
import { parseArrayFormula } from "../formats/excel/array-formula";
import { isExcelError } from "../formats/excel/expr";
import { withFuturePrefixes } from "../formats/excel/formula-compat";
import type { Cell } from "../formats/excel/read";
import { csvFormatOf, gridToCsv, safeSheetName, toDate } from "../formats/excel/write";
import { cfRule, dvRule, sqrefRects, type RawCfRule } from "../formats/excel/rules";
import { remapFormula, type AxisMove, type DraftState, type SheetState } from "./engine";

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
    const rows = s.rows.map((row, r) =>
      row.map((v, c) => {
        const f = s.formulas[r]?.[c];
        return v === null && f ? `=${parseArrayFormula(f)?.f ?? f}` : v;
      }),
    );
    const { readFile, writeFile } = await import("node:fs/promises");
    // A CSV keeps its separator, line breaks and BOM.
    const fmt = opts.baseExt === "csv" ? csvFormatOf(await readFile(opts.basePath).catch(() => new Uint8Array())) : undefined;
    await writeFile(outPath, gridToCsv(rows, fmt), "utf8");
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

  let wroteCell = false;
  const writeValue = (cell: ExcelCell, v: Cell, f: string | undefined, numFmt: string | undefined) => {
    wroteCell = true;
    if (f) {
      wroteFormula = true;
      const result = isExcelError(v) ? { error: v } : (v ?? undefined);
      const array = parseArrayFormula(f);
      if (array) {
        // Its range starts at this cell (the other cells of it hold values).
        const end = `${colLetterOf(Number(cell.col) - 1 + array.cols - 1)}${Number(cell.row) + array.rows - 1}`;
        const ref = end === cell.address ? end : `${cell.address}:${end}`;
        cell.value = { formula: withFuturePrefixes(array.f), result, shareType: "array", ref } as never;
      } else cell.value = { formula: withFuturePrefixes(f), result } as never;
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
  const baseOf = (fs: DraftState["sheets"][number], kept: boolean) => base.sheets.find((s) => s.name === (kept ? fs.sheetOrigin : fs.copiedFrom));
  // Copies first, while their source worksheets are still as in the file: the loop below changes
  // those in place, and a copy is the source as it was (then patched with the copy's own changes).
  const copies = new Map<DraftState["sheets"][number], Worksheet>();
  for (const fs of final.sheets) {
    if (fs.sheetOrigin && source.has(fs.sheetOrigin) && baseOf(fs, true)) continue;
    const from = fs.copiedFrom && !(fs.sheetOrigin && source.get(fs.sheetOrigin)) ? source.get(fs.copiedFrom) : undefined;
    if (!from || !baseOf(fs, false)) continue;
    const ws = wb.addWorksheet(`__ds_tmp_${tmp++}`);
    copyWorksheet(from, ws);
    copies.set(fs, ws);
  }
  const refs = patching ? ruleRefMoves(base, final, baseOf) : undefined;
  for (const fs of final.sheets) {
    const origin = fs.sheetOrigin ? source.get(fs.sheetOrigin) : undefined;
    const copy = copies.get(fs);
    const bs = baseOf(fs, !!origin);
    let ws: Worksheet;
    if (origin && bs) ws = origin;
    else if (copy && bs) ws = copy;
    else {
      ws = wb.addWorksheet(`__ds_tmp_${tmp++}`);
      placed.push({ ws, name: fs.name });
      used.add(ws);
      fs.rows.forEach((row, r) => row.forEach((v, c) => {
        if (v !== null || fs.formulas[r]?.[c]) writeValue(ws.getCell(r + 1, c + 1), v, fs.formulas[r]?.[c], undefined);
      }));
      if (fs.hidden) ws.state = "hidden";
      applyStyles(ws, fs, undefined);
      continue;
    }
    used.add(ws);
    placed.push({ ws, name: fs.name });
    const identity =
      fs.rowOrigin.length === bs.rows.length &&
      fs.colCount === bs.colCount &&
      fs.rowOrigin.every((o, i) => o === i) &&
      fs.colOrigin.every((o, i) => o === i);
    // Rules the draft changed: the file's rules of our kinds are taken out here and written back
    // from the draft (which has them, moved with their rows and columns) by applyStyles. Validations
    // of our kinds also when rows or columns moved: the draft keeps them in place on a sort, as the
    // preview shows, where the file's per-cell copies would follow their rows.
    const rewrite = { conditional: !sameRules(bs.conditional, fs.conditional), validations: !identity || !sameRules(bs.validations, fs.validations) };
    if (rewrite.conditional) dropOurConditional(ws, bs);
    if (rewrite.validations) dropOurValidations(ws, bs);
    if (ws === origin) fates.push({ from: fs.sheetOrigin!, to: safeSheetName(fs.name), restructured: !identity });
    if (identity) patchCells(ws, bs, fs, writeValue);
    else warnings.push(...rebuildSheet(ws, bs, fs, writeValue));
    // The file's own rules (before ours are added): their formulas follow rows, columns and sheets.
    if (refs && ws === origin) remapRuleFormulas(ws, fs.sheetOrigin!, refs);
    applyStyles(ws, fs, bs, rewrite);
  }
  for (const ws of [...source.values()]) if (!used.has(ws)) wb.removeWorksheet(ws.id);
  if (patching) retargetDefinedNames(wb, base, final, new Set(source.keys()));
  else writeDefinedNames(wb, final);
  // Two passes so swapping names (A <-> B) never collides; orderNo sets the tab order.
  placed.forEach(({ ws }, i) => (ws.name = `__ds_name_${i}`));
  placed.forEach(({ ws, name }, i) => {
    ws.name = safeSheetName(name);
    (ws as unknown as { orderNo: number }).orderNo = i;
  });
  // Also when only values changed in a workbook with formulas: those the draft can't compute (TEXT,
  // SUBTOTAL, XLOOKUP…) keep the value they had, which the changed cells may have made stale.
  if (wroteFormula || (wroteCell && final.sheets.some((s) => s.formulaCount > 0))) wb.calcProperties = { ...wb.calcProperties, fullCalcOnLoad: true };
  await wb.xlsx.writeFile(outPath);
  // ExcelJS writes a filter's range only: its value criteria are added to the file.
  const filters = final.sheets.flatMap((fs) => (fs.filter && (Object.keys(fs.filter.criteria).length || fs.filter.kept) ? [{ name: safeSheetName(fs.name), filter: fs.filter }] : []));
  if (filters.length) {
    const { readFile, writeFile } = await import("node:fs/promises");
    const { writeFilterCriteria } = await import("../formats/excel/filter-xml");
    const written = await readFile(outPath);
    const out = await writeFilterCriteria(written, filters);
    if (out !== written) await writeFile(outPath, out);
  }
  if (patching) {
    // ExcelJS drops charts: carry them over from the base file.
    const { readFile, writeFile } = await import("node:fs/promises");
    const written = await readFile(outPath);
    const baseBuf = await readFile(opts.basePath);
    const carried = await carryOverCharts({ base: baseBuf, out: written, sheets: fates });
    // And the sheets' newer data validations and sparklines.
    const { carryOverExtensions } = await import("../formats/excel/carry-ext");
    const ext = await carryOverExtensions({ base: baseBuf, out: carried.out, sheets: fates });
    if (ext.out !== written) await writeFile(outPath, ext.out);
    warnings.push(...carried.warnings, ...ext.warnings);
  }
  return warnings;
}

const CF_OPS = { gt: "greaterThan", gte: "greaterThanOrEqual", lt: "lessThan", lte: "lessThanOrEqual", eq: "equal", ne: "notEqual" } as const;

/** Conditional formats added in the draft, as real Excel rules. */
function applyConditional(ws: Worksheet, fs: SheetState) {
  // Each rule its own priority, in the draft's order (the preview applies the first that matches),
  // after the rules already in the file (lower number = applied first).
  const existing = (ws as unknown as { conditionalFormattings?: { rules: { priority?: number }[] }[] }).conditionalFormattings ?? [];
  let priority = existing.reduce((p, cf) => Math.max(p, ...cf.rules.map((r) => r.priority ?? 0)), 0);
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
    ws.addConditionalFormatting({ ref, rules: [{ priority: ++priority, ...rule } as never] });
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

const sameRules = (a: unknown, b: unknown) => JSON.stringify(a ?? []) === JSON.stringify(b ?? []);

type ExcelCfRule = { type?: string; operator?: string; formulae?: unknown[]; style?: Record<string, any> };

/** An ExcelJS conditional-format rule in the shared raw form (see formats/excel/rules). */
function rawCf(rule: ExcelCfRule): RawCfRule {
  const st = rule.style ?? {};
  const out: RawCfRule = { type: rule.type ?? "", operator: rule.operator, formulae: (rule.formulae ?? []).map(String) };
  if (st.border || st.numFmt || st.alignment || st.protection) out.extra = true;
  const font = st.font as Record<string, any> | undefined;
  if (font) {
    for (const [k, v] of Object.entries(font)) if (v && k !== "bold" && k !== "color") out.extra = true;
    if (font.bold) out.bold = true;
    if (font.color) {
      const argb = typeof font.color.argb === "string" ? font.color.argb : undefined;
      if (argb && /^([0-9A-Fa-f]{2})?[0-9A-Fa-f]{6}$/.test(argb)) out.color = argb.slice(-6).toUpperCase();
      else out.extra = true;
    }
  }
  const fill = st.fill as Record<string, any> | undefined;
  if (fill) {
    const argb = typeof fill.bgColor?.argb === "string" ? fill.bgColor.argb : undefined;
    if (fill.type === "pattern" && argb && /^([0-9A-Fa-f]{2})?[0-9A-Fa-f]{6}$/.test(argb)) out.fill = argb.slice(-6).toUpperCase();
    else out.extra = true;
  }
  return out;
}

const ruleKey = (rect: { r0: number; r1: number; c0: number; c1: number }, rule: unknown) => `${rect.r0},${rect.r1},${rect.c0},${rect.c1}|${JSON.stringify(rule)}`;

/** Take out the file's conditional formats that the starting state has (our kinds). */
function dropOurConditional(ws: Worksheet, bs: SheetState) {
  const internal = ws as unknown as { conditionalFormattings?: { ref: string; rules: ExcelCfRule[] }[] };
  if (!internal.conditionalFormattings?.length || !bs.conditional?.length) return;
  const known = new Set(bs.conditional.map(({ r0, r1, c0, c1, ...rule }) => ruleKey({ r0, r1, c0, c1 }, rule)));
  internal.conditionalFormattings = internal.conditionalFormattings
    .map((cf) => {
      const rects = sqrefRects(cf.ref);
      const rules = cf.rules.filter((r) => {
        const rule = cfRule(rawCf(r));
        return !(rule && rects?.every((rect) => known.has(ruleKey(rect, rule))));
      });
      return { ...cf, rules };
    })
    .filter((cf) => cf.rules.length);
}

/** Take out the file's data validations that the starting state has (our kinds). */
function dropOurValidations(ws: Worksheet, bs: SheetState) {
  const dv = (ws as unknown as { dataValidations?: { model: Record<string, { type?: string; operator?: string; formulae?: (string | number)[] } | undefined> } }).dataValidations;
  if (!dv?.model || !bs.validations?.length) return;
  for (const [addr, v] of Object.entries(dv.model)) {
    const rects = v ? sqrefRects(addr.replace(/^.*!/, "")) : undefined;
    const rule = v ? dvRule({ type: v.type, operator: v.operator, formulae: v.formulae ?? [] }) : undefined;
    if (!rects || !rule) continue;
    const key = JSON.stringify(rule);
    const inside = (x: { r0: number; r1: number; c0: number; c1: number }) =>
      bs.validations!.some((b) => b.r0 <= x.r0 && b.r1 >= x.r1 && b.c0 <= x.c0 && b.c1 >= x.c1 && JSON.stringify(b.rule) === key);
    if (rects.every(inside)) delete dv.model[addr];
  }
}

/**
 * The draft's sheet-level formatting: conditional formats and data validations where `rewrite`
 * says so (all of them for a new sheet), frozen panes when they differ from the starting state
 * `bs`; then cell styles.
 */
function applyStyles(ws: Worksheet, fs: SheetState, bs: SheetState | undefined, rewrite = { conditional: true, validations: true }) {
  if (!bs || rewrite.conditional) applyConditional(ws, fs);
  if (!bs || rewrite.validations) applyValidations(ws, fs);
  if (JSON.stringify(fs.freeze ?? null) !== JSON.stringify(bs?.freeze ?? null)) {
    const { rows, cols } = fs.freeze ?? { rows: 0, cols: 0 };
    // Keep the view's other settings (zoom, gridlines, selection).
    const { xSplit: _x, ySplit: _y, topLeftCell: _t, ...view } = (ws.views?.[0] ?? {}) as Record<string, unknown>;
    ws.views = [
      (rows || cols ? { ...view, state: "frozen", xSplit: cols, ySplit: rows, topLeftCell: `${colLetterOf(cols)}${rows + 1}` } : { ...view, state: "normal" }) as never,
    ];
  }
  // Merges changed in the draft: the file gets exactly the draft's (moved with their rows and columns).
  if (fs.mergesEdited) {
    const internal = ws as unknown as { _merges: Record<string, { range: string }> };
    const want = new Set(fs.merges.map((m) => m.toUpperCase()));
    const have = Object.values(internal._merges ?? {}).map((m) => m.range.toUpperCase());
    for (const m of have) if (!want.has(m)) ws.unMergeCells(m);
    for (const m of want) {
      if (have.includes(m)) continue;
      try {
        ws.mergeCells(m);
      } catch {
        /* overlaps a merge of the file kept above: left as it is */
      }
    }
  }
  // The AutoFilter's range, where the draft has it (moved with rows and columns, or turned off).
  if (fs.filter) {
    const f = fs.filter;
    ws.autoFilter = `${colLetterOf(f.c0)}${f.r0 + 1}:${colLetterOf(f.c1)}${f.r1 + 1}`;
  } else if (fs.filterEdited) (ws as unknown as { autoFilter?: unknown }).autoFilter = undefined;
  // Hidden rows and columns: the layout moved the file's along with their rows; set the draft's.
  {
    const rowsNow = new Set<number>();
    ws.eachRow({ includeEmpty: true }, (row, rn) => row.hidden && rowsNow.add(rn - 1));
    const rh = fs.rowHidden ?? [];
    const lastHidden = Math.max(-1, ...rowsNow);
    for (let r = 0; r < Math.max(rh.length, lastHidden + 1); r++) {
      const want = Boolean(rh[r]);
      if (want !== rowsNow.has(r)) ws.getRow(r + 1).hidden = want;
    }
    const ch = fs.colHidden ?? [];
    // Columns with settings but no cells (a hidden empty column) count too.
    const colTotal = Math.max(ch.length, ws.columnCount, (ws as unknown as { _columns?: unknown[] })._columns?.length ?? 0);
    for (let c = 0; c < colTotal; c++) {
      const col = ws.getColumn(c + 1);
      if (Boolean(ch[c]) !== Boolean(col.hidden)) col.hidden = Boolean(ch[c]);
    }
  }
  // Column widths set in the draft (the rest are where the layout put them, already as the draft has them).
  fs.colWidths?.forEach((w, c) => {
    const col = ws.getColumn(c + 1);
    if (w !== null && Math.abs((col.width ?? 0) - w) >= 0.01) col.width = w;
  });
  fs.styles.forEach((rec, r) => {
    if (!rec) return;
    for (const [k, st] of Object.entries(rec)) {
      const cell = ws.getCell(r + 1, Number(k) + 1);
      // ExcelJS may share one style object between cells: detach before changing it.
      cell.style = st.clear ? {} : { ...cell.style };
      if (
        st.bold !== undefined ||
        st.italic !== undefined ||
        st.color !== undefined ||
        st.fontSize !== undefined ||
        st.fontName !== undefined ||
        st.underline !== undefined
      ) {
        const font = { ...(st.clear ? {} : cell.font) } as NonNullable<Style["font"]>;
        if (st.bold !== undefined && st.bold !== null) font.bold = st.bold;
        if (st.italic !== undefined && st.italic !== null) font.italic = st.italic;
        if (st.underline === false) delete font.underline;
        else if (st.underline) font.underline = true;
        if (st.fontSize) font.size = st.fontSize;
        if (st.fontName) font.name = st.fontName;
        if (st.color === "auto") delete font.color;
        else if (st.color) font.color = { argb: `FF${st.color.toUpperCase()}` };
        cell.font = font;
      }
      if (st.fill === "none") cell.fill = { type: "pattern", pattern: "none" };
      else if (st.fill) cell.fill = { type: "pattern", pattern: "solid", fgColor: { argb: `FF${st.fill.toUpperCase()}` } };
      if (st.align === "general") {
        const { horizontal: _, ...rest } = (st.clear ? {} : cell.alignment) ?? {};
        cell.alignment = rest;
      } else if (st.align) cell.alignment = { ...(st.clear ? {} : cell.alignment), horizontal: st.align };
      if (st.wrap === false) {
        const { wrapText: _, ...rest } = cell.alignment ?? {};
        cell.alignment = rest;
      } else if (st.wrap) cell.alignment = { ...cell.alignment, wrapText: true };
      if (st.valign) cell.alignment = { ...cell.alignment, vertical: st.valign };
      if (st.border) {
        const border = { ...(st.clear ? {} : cell.border) } as Record<string, unknown>;
        for (const side of ["top", "right", "bottom", "left"] as const) {
          const b = st.border[side];
          if (b === "none") delete border[side];
          else if (b) border[side] = { style: b.style, ...(b.color ? { color: { argb: `FF${b.color.toUpperCase()}` } } : {}) };
        }
        cell.border = border as NonNullable<Style["border"]>;
      }
      if (st.numFmt) cell.numFmt = st.numFmt;
    }
  });
}

/** Canonical form of a name's reference, to match ExcelJS's ranges with the parsed workbook's. */
function canonRef(ref: string): string {
  return splitRanges(ref)
    .map((r) => r.replace(/[$']/g, "").toLowerCase())
    .sort()
    .join(",");
}

/** "a!$A$1,'b c'!$B$2" -> ["a!$A$1", "'b c'!$B$2"] (commas inside quoted sheet names are kept). */
function splitRanges(ref: string): string[] {
  const out: string[] = [];
  let cur = "";
  let quoted = false;
  for (const ch of ref.replace(/^=/, "")) {
    if (ch === "'") quoted = !quoted;
    if (ch === "," && !quoted) {
      out.push(cur);
      cur = "";
    } else cur += ch;
  }
  if (cur) out.push(cur);
  return out.map((r) => r.trim()).filter(Boolean);
}

/**
 * Workbook-level names (e.g. 税率 = Sheet1!$B$1) follow what the draft did to them: renamed
 * sheets, inserted/deleted rows and columns (names whose range was deleted, or that point only at
 * deleted sheets, are dropped instead of being left dangling).
 */
function retargetDefinedNames(wb: import("exceljs").Workbook, base: DraftState, final: DraftState, baseNames: Set<string>) {
  const key = (name: string, ref: string) => `${name.toLowerCase()}\u0000${canonRef(ref)}`;
  const known = new Set(base.definedNames.map((n) => key(n.name, n.ref)));
  const after = new Map(final.definedNames.map((n) => [key(n.name, n.from ?? n.ref), n]));
  const renamed = new Map<string, string>();
  for (const s of final.sheets) if (s.sheetOrigin && s.sheetOrigin !== s.name) renamed.set(s.sheetOrigin.toLowerCase(), s.name);
  const kept = new Set(final.sheets.map((s) => s.sheetOrigin?.toLowerCase()).filter(Boolean));
  const deleted = new Set([...baseNames].map((n) => n.toLowerCase()).filter((n) => !kept.has(n)));
  const names = wb.definedNames as unknown as { model: { name: string; ranges: string[] }[] };
  const quote = (n: string) => (/^[A-Za-z_\u00C0-\uFFFF][\w.\u00C0-\uFFFF]*$/.test(n) ? n : `'${n.replace(/'/g, "''")}'`);
  let changed = false;
  const model = names.model.flatMap((d) => {
    const k = key(d.name, d.ranges.join(","));
    if (known.has(k)) {
      // A name the draft knows: write what the draft made of it.
      const f = after.get(k);
      if (!f || f.ref.includes("#REF!")) return (changed = true), [];
      if (f.from === undefined) return [d];
      changed = true;
      return [{ ...d, ranges: splitRanges(f.ref) }];
    }
    // Not in the parsed workbook: only follow sheet renames and deletes.
    const ranges = d.ranges.flatMap((range) => {
      const m = /^(?:'((?:[^']|'')+)'|([^!]+))!(.+)$/.exec(range);
      if (!m) return [range];
      const sheet = (m[1] !== undefined ? m[1].replace(/''/g, "'") : m[2]!).toLowerCase();
      if (deleted.has(sheet)) return [];
      const to = renamed.get(sheet);
      return [to ? `${quote(to)}!${m[3]}` : range];
    });
    if (ranges.join(",") !== d.ranges.join(",")) changed = true;
    return ranges.length ? [{ ...d, ranges }] : [];
  });
  if (changed) names.model = model;
}

/** A workbook written from scratch (e.g. .xls saved as .xlsx) gets the draft's names. */
function writeDefinedNames(wb: import("exceljs").Workbook, final: DraftState) {
  const model = final.definedNames
    // Built-in names (print areas, filters) are sheet-scoped, which this list doesn't record.
    .filter((n) => !/^_xlnm\./i.test(n.name) && !n.ref.includes("#REF!"))
    .map((n) => ({ name: n.name, ranges: splitRanges(n.ref) }))
    .filter((n) => n.ranges.length);
  if (model.length) (wb.definedNames as unknown as { model: { name: string; ranges: string[] }[] }).model = model;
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
/** A formula tied to addresses (shared formulas' master cell, array formulas' range): rewritten from the draft when moved. */
function isSharedFormula(value: ExcelCell["value"]): boolean {
  if (!value || typeof value !== "object") return false;
  const type = (value as { shareType?: string }).shareType;
  return "sharedFormula" in value || type === "shared" || type === "array";
}

function sameCell(bs: SheetState, ro: number, co: number, fs: SheetState, r: number, c: number) {
  const bf = bs.formulas[ro]?.[co];
  const ff = fs.formulas[r]?.[c];
  return (bs.rows[ro]?.[co] ?? null) === (fs.rows[r]?.[c] ?? null) && Boolean(bf) === Boolean(ff) && (!ff || ff === bf);
}

/** Same layout: only rewrite cells whose value or formula changed. */
function patchCells(ws: Worksheet, bs: SheetState, fs: SheetState, writeValue: WriteValue) {
  // Clones of a shared formula point at their master by address: when a master is rewritten, its
  // clones are written from their own (expanded) formula text instead.
  const masters = new Set<string>();
  fs.rows.forEach((row, r) => {
    for (let c = 0; c < row.length; c++) {
      if (sameCell(bs, r, c, fs, r, c)) continue;
      const cell = ws.getCell(r + 1, c + 1);
      if ((cell.value as { shareType?: string } | null)?.shareType === "shared") masters.add(cell.address);
      writeValue(cell, row[c] ?? null, fs.formulas[r]?.[c], cell.numFmt);
    }
  });
  if (!masters.size) return;
  ws.eachRow((wsRow, rn) =>
    wsRow.eachCell((cell, cn) => {
      const master = (cell.value as { sharedFormula?: string } | null)?.sharedFormula;
      if (!master || !masters.has(master)) return;
      const r = rn - 1;
      const c = cn - 1;
      writeValue(cell, fs.rows[r]?.[c] ?? null, fs.formulas[r]?.[c], cell.numFmt);
    }),
  );
}

/**
 * Where the file's rows (or columns) go in the draft. Inside the draft's grid they follow their
 * origin. Past it (formatting, merges and rules below or right of the data) they shift like the
 * last row of the data did, as Excel shifts everything below an inserted or deleted row.
 */
function axisMap(origins: (number | null)[], baseLen: number) {
  const at = new Map<number, number>();
  let last = -1;
  origins.forEach((o, i) => {
    if (o !== null) {
      at.set(o, i);
      last = i;
    }
  });
  const delta = last - (baseLen - 1);
  return {
    /** Draft position of file row/column `o` (undefined: deleted). */
    to: (o: number): number | undefined => (o < baseLen ? at.get(o) : o + delta),
    /** File row/column whose content and formatting draft position `i` carries (undefined: inserted). */
    source: (i: number): number | undefined => {
      const o = origins[i];
      if (o !== null && o !== undefined) return o;
      return i > last && i - delta >= baseLen ? i - delta : undefined;
    },
  };
}
type AxisMap = ReturnType<typeof axisMap>;

/**
 * Where the block of file rows/columns [a, b] ends up: from its first to its last surviving one,
 * grown by rows inserted inside it and shrunk by deleted ones (as Excel does for a merge).
 * Undefined when it was deleted or its rows were split up (e.g. by a sort).
 */
function spanOf(map: AxisMap, a: number, b: number): [number, number] | undefined {
  const targets: number[] = [];
  for (let o = a; o <= b; o++) {
    const t = map.to(o);
    if (t !== undefined) targets.push(t);
  }
  if (!targets.length || targets.some((t, i) => i > 0 && t <= targets[i - 1]!)) return undefined;
  const lo = targets[0]!;
  const hi = targets.at(-1)!;
  for (let i = lo; i <= hi; i++) {
    const s = map.source(i);
    if (s !== undefined && (s < a || s > b)) return undefined;
  }
  return [lo, hi];
}

/** Rows/columns moved, were inserted or deleted: re-lay the sheet, carrying styles by origin. */
function rebuildSheet(ws: Worksheet, bs: SheetState, fs: SheetState, writeValue: WriteValue): string[] {
  const warnings: string[] = [];
  const internal = ws as unknown as { _merges: Record<string, { range: string }>; _columns?: unknown[] };
  const merges = Object.values(internal._merges ?? {}).map((m) => m.range);
  for (const m of merges) ws.unMergeCells(m);

  type Snap = { value: ExcelCell["value"]; style: Style; comment: unknown };
  type CellComment = { _comment?: unknown };
  const snap = new Map<number, Map<number, Snap>>();
  // Height, hidden and outline level (row groups) follow their rows; a row's own style too.
  type RowProps = { height?: number; hidden: boolean; outlineLevel?: number; style?: Style };
  const rowProps = new Map<number, RowProps>();
  let maxCol = 0;
  ws.eachRow({ includeEmpty: true }, (row, rn) => {
    const style = (row as unknown as { style?: Style }).style;
    rowProps.set(rn, { height: row.height, hidden: row.hidden, outlineLevel: row.outlineLevel || undefined, style: style && Object.keys(style).length ? style : undefined });
    const cells = new Map<number, Snap>();
    row.eachCell({ includeEmpty: true }, (cell, cn) => {
      maxCol = Math.max(maxCol, cn);
      cells.set(cn, { value: cell.value, style: cell.style, comment: (cell as unknown as CellComment)._comment });
    });
    snap.set(rn, cells);
  });
  const colCount = Math.max(maxCol, bs.colCount, internal._columns?.length ?? 0);
  // Likewise for columns: width, hidden, outline level (column groups) and the whole column's style (number format…).
  type ColProps = { width?: number; hidden: boolean; outlineLevel?: number; style?: Style };
  const colProps: ColProps[] = [];
  for (let c = 1; c <= colCount; c++) {
    const col = ws.getColumn(c);
    const style = (col as unknown as { style?: Style }).style;
    colProps[c] = { width: col.width, hidden: col.hidden, outlineLevel: col.outlineLevel || undefined, style: style && Object.keys(style).length ? style : undefined };
  }

  // Clear everything, then write the new layout.
  for (const [rn, cells] of snap) {
    const row = ws.getRow(rn);
    for (const cn of cells.keys()) {
      const cell = row.getCell(cn);
      cell.value = null;
      cell.style = {};
      (cell as unknown as CellComment)._comment = undefined;
    }
    row.height = undefined as unknown as number;
    row.hidden = false;
    row.outlineLevel = 0;
    (row as unknown as { style: Style }).style = {};
  }

  const rows = axisMap(fs.rowOrigin, bs.rows.length);
  const cols = axisMap(fs.colOrigin, bs.colCount);
  const setRow = (r: number, p: RowProps | undefined) => {
    if (p?.height) ws.getRow(r + 1).height = p.height;
    if (p?.hidden) ws.getRow(r + 1).hidden = true;
    if (p?.outlineLevel) ws.getRow(r + 1).outlineLevel = p.outlineLevel;
    if (p?.style) (ws.getRow(r + 1) as unknown as { style: Style }).style = p.style;
  };
  const place = (cell: ExcelCell, src: Snap) => {
    cell.style = src.style;
    if (src.comment) (cell as unknown as CellComment)._comment = src.comment;
  };

  let prevRowStyles: (Style | undefined)[] = [];
  fs.rows.forEach((row, r) => {
    const ro = fs.rowOrigin[r];
    const rs = rows.source(r);
    const rowStyles: (Style | undefined)[] = [];
    for (let c = 0; c < fs.colCount; c++) {
      const co = fs.colOrigin[c];
      const cs = cols.source(c);
      const src = rs !== undefined && cs !== undefined ? snap.get(rs + 1)?.get(cs + 1) : undefined;
      // New rows take the style of the row above; new columns the column to the left.
      const style = src?.style ?? (ro === null ? prevRowStyles[c] : co === null ? rowStyles[c - 1] : undefined);
      rowStyles.push(style);
      const v = row[c] ?? null;
      const f = fs.formulas[r]?.[c];
      if (!style && v === null && !f && !src) continue;
      const cell = ws.getCell(r + 1, c + 1);
      if (src) place(cell, src);
      else if (style) cell.style = style;
      // Shared formulas point at a master cell by address, which may have moved or gone: write
      // those from the expanded formula text instead of copying the ExcelJS value.
      if (src && ro !== null && co !== null && sameCell(bs, ro, co, fs, r, c) && !isSharedFormula(src.value)) cell.value = src.value;
      else if (v !== null || f) writeValue(cell, v, f, style?.numFmt);
    }
    prevRowStyles = rowStyles;
    if (rs !== undefined) setRow(r, rowProps.get(rs + 1));
  });

  // Cells past the draft's grid (formatting, notes below or right of the data) move with it too.
  let endRow = fs.rows.length;
  let endCol = fs.colCount;
  for (const [rn, cells] of snap) {
    const tr = rows.to(rn - 1);
    if (tr === undefined) continue;
    if (tr >= fs.rows.length) {
      setRow(tr, rowProps.get(rn));
      const p = rowProps.get(rn);
      if (p?.height || p?.hidden || p?.outlineLevel) endRow = Math.max(endRow, tr + 1);
    }
    for (const [cn, src] of cells) {
      const tc = cols.to(cn - 1);
      if (tc === undefined || (tr < fs.rows.length && tc < fs.colCount)) continue;
      if (src.value === null && !src.comment && !Object.keys(src.style ?? {}).length) continue;
      const cell = ws.getCell(tr + 1, tc + 1);
      place(cell, src);
      if (src.value !== null && !isSharedFormula(src.value)) cell.value = src.value;
      endRow = Math.max(endRow, tr + 1);
      endCol = Math.max(endCol, tc + 1);
    }
  }
  // Rows past the new end (left by deleted rows) were cleared above; drop them, or the file keeps
  // empty <row> elements and its old dimension, and reads back with the old row count. ExcelJS's
  // spliceRows leaves trailing rows in place, so cut its row list (index = row number - 1).
  const rowList = (ws as unknown as { _rows: ({ _cells: unknown[] } | undefined)[] })._rows;
  if (rowList.length > endRow) rowList.length = endRow;
  // Likewise cells past the new last column (left by deleted columns; index = column number - 1).
  for (const row of rowList) if (row && row._cells.length > endCol) row._cells.length = endCol;

  // Column widths and hidden columns: existing columns keep theirs, new ones copy the column to their left.
  // An inserted column copies the width and style of the one to its left (as Excel does), not its group.
  const nextCols: (ColProps | undefined)[] = [];
  for (let c = 0; c < fs.colCount; c++) {
    const cs = cols.source(c);
    nextCols[c] = cs !== undefined ? colProps[cs + 1] : c > 0 ? { width: nextCols[c - 1]?.width, hidden: false, style: nextCols[c - 1]?.style } : undefined;
  }
  for (let o = bs.colCount; o < colCount; o++) {
    const tc = cols.to(o);
    if (tc !== undefined && tc >= fs.colCount) nextCols[tc] = colProps[o + 1];
  }
  for (let c = 0; c < Math.max(nextCols.length, colCount); c++) {
    const col = ws.getColumn(c + 1);
    col.width = nextCols[c]?.width as number;
    col.hidden = nextCols[c]?.hidden ?? false;
    col.outlineLevel = nextCols[c]?.outlineLevel ?? 0;
    (col as unknown as { style: Style }).style = nextCols[c]?.style ?? {};
  }

  // Merges follow their cells, growing with rows/columns inserted inside and shrinking with deleted ones.
  const dropped: string[] = [];
  for (const m of merges) {
    const [tl, br] = m.split(":").map(parseAddr) as [{ r: number; c: number }, { r: number; c: number }];
    const rs = spanOf(rows, tl.r, br.r);
    const cs = spanOf(cols, tl.c, br.c);
    if (rs && cs) {
      if (rs[0] === rs[1] && cs[0] === cs[1]) continue; // down to one cell: nothing to merge
      try {
        ws.mergeCells(rs[0] + 1, cs[0] + 1, rs[1] + 1, cs[1] + 1);
        continue;
      } catch {
        /* overlaps a new merge */
      }
    }
    // Wholly deleted: gone, as in Excel; otherwise (split up by a sort) worth a warning.
    if ([...Array(br.r - tl.r + 1).keys()].some((i) => rows.to(tl.r + i) !== undefined) && [...Array(br.c - tl.c + 1).keys()].some((i) => cols.to(tl.c + i) !== undefined))
      dropped.push(m);
  }
  shiftDataValidations(ws, rows, cols, { rows: fs.rows.length, cols: fs.colCount });
  warnings.push(...shiftTables(ws, rows, cols, fs));
  if (dropped.length) warnings.push(`工作表「${fs.name}」的合并单元格 ${dropped.slice(0, 5).join("、")} 因行列变化已取消合并`);
  // The file's other conditional formats follow inserted and deleted rows / columns (their formulas
  // too, see remapRuleFormulas). A sort leaves them where they are, as in Excel.
  const internal2 = ws as unknown as { conditionalFormattings?: { ref: string; rules: ExcelCfRule[] }[] };
  const rowsMoved = monotonic(fs.rowOrigin) ? rows : undefined;
  const colsMoved = monotonic(fs.colOrigin) ? cols : undefined;
  if (internal2.conditionalFormattings?.length && (rowsMoved || colsMoved)) {
    internal2.conditionalFormattings = internal2.conditionalFormattings.flatMap((cf) => {
      const parts = cf.ref.split(/\s+/).filter(Boolean).flatMap((part) => {
        const rect = sqrefRects(part.includes(":") ? part : `${part}:${part}`)?.[0];
        if (!rect) return [part];
        const rs = rowsMoved ? spanOf(rowsMoved, rect.r0, rect.r1) : ([rect.r0, rect.r1] as [number, number]);
        const cs = colsMoved ? spanOf(colsMoved, rect.c0, rect.c1) : ([rect.c0, rect.c1] as [number, number]);
        if (!rs || !cs) return [];
        return [`${colLetterOf(cs[0])}${rs[0] + 1}:${colLetterOf(cs[1])}${rs[1] + 1}`];
      });
      return parts.length ? [{ ...cf, ref: parts.join(" ") }] : [];
    });
  } else if (internal2.conditionalFormattings?.some((x) => x.rules.some((r) => !cfRule(rawCf(r)))))
    warnings.push(`工作表「${fs.name}」的条件格式按原区域保留，行列变化后请在 Excel 中核对范围`);
  return warnings;
}

type TableModel = {
  name: string;
  tableRef: string;
  autoFilterRef?: string;
  headerRow?: boolean;
  totalsRow?: boolean;
  columns: { name: string; [k: string]: unknown }[];
};

/**
 * The sheet's Excel tables (套用表格格式) follow their rows and columns: grown by rows / columns
 * inserted inside, shrunk by deleted ones, columns named after their header cell. A table whose
 * header row or every column was deleted goes away, as in Excel.
 */
function shiftTables(ws: Worksheet, rows: AxisMap, cols: AxisMap, fs: SheetState): string[] {
  const internal = ws as unknown as { tables?: Record<string, { table: TableModel }>; removeTable(name: string): void };
  const warnings: string[] = [];
  /** Where [a, b] went: its first to last surviving row (a sort inside it leaves it as it was). */
  const span = (map: AxisMap, a: number, b: number): [number, number] | undefined => {
    const t: number[] = [];
    for (let o = a; o <= b; o++) {
      const x = map.to(o);
      if (x !== undefined) t.push(x);
    }
    return t.length ? [Math.min(...t), Math.max(...t)] : undefined;
  };
  for (const [key, { table }] of Object.entries(internal.tables ?? {})) {
    const rect = sqrefRects(table.tableRef)?.[0];
    if (!rect) continue;
    const rs = span(rows, rect.r0, rect.r1);
    const cs = span(cols, rect.c0, rect.c1);
    const headerGone = table.headerRow !== false && rows.to(rect.r0) === undefined;
    if (!rs || !cs || headerGone) {
      internal.removeTable(key);
      warnings.push(`工作表「${fs.name}」的表格「${table.name}」${headerGone ? "的标题行" : ""}已被删除，表格格式随之取消`);
      continue;
    }
    // Columns: kept ones keep their definition (name, totals); inserted ones are named after their header.
    const used = new Set<string>();
    const columns = [];
    for (let c = cs[0]; c <= cs[1]; c++) {
      const src = cols.source(c);
      const old = src !== undefined && src >= rect.c0 && src <= rect.c1 ? table.columns[src - rect.c0] : undefined;
      const header = table.headerRow !== false ? fs.rows[rs[0]]?.[c] : null;
      let name = old?.name ?? (header !== null && header !== undefined && String(header).trim() ? String(header).trim() : `列${c - cs[0] + 1}`);
      for (let k = 2; used.has(name.toLowerCase()); k++) name = `${old?.name ?? name}${k}`;
      used.add(name.toLowerCase());
      columns.push(old ? { ...old, name } : { name, totalsRowFunction: "none" });
      // Excel wants the header cell to say the column's name (it fills one in for a column inserted there too).
      if (!old && table.headerRow !== false && String(header ?? "").trim() !== name) ws.getCell(rs[0] + 1, c + 1).value = name;
    }
    table.columns = columns;
    table.tableRef = `${colLetterOf(cs[0])}${rs[0] + 1}:${colLetterOf(cs[1])}${rs[1] + 1}`;
    if (table.autoFilterRef) {
      const last = rs[1] - (table.totalsRow ? 1 : 0);
      table.autoFilterRef = `${colLetterOf(cs[0])}${rs[0] + 1}:${colLetterOf(cs[1])}${Math.max(rs[0], last) + 1}`;
    }
  }
  return warnings;
}

/** Rows / columns only inserted or deleted, in their order (no sort): references into them follow. */
function monotonic(origins: (number | null)[]): boolean {
  let last = -1;
  for (const o of origins) {
    if (o === null) continue;
    if (o <= last) return false;
    last = o;
  }
  return true;
}

type RuleRefs = { moves: Map<string, { rows?: AxisMove; cols?: AxisMove }>; renamed: Map<string, string>; deleted: Set<string> };

/** How the file's sheets changed, for the formulas of the rules the file keeps (by lower-case file name). */
function ruleRefMoves(base: DraftState, final: DraftState, baseOf: (fs: SheetState, kept: boolean) => SheetState | undefined): RuleRefs {
  const moves: RuleRefs["moves"] = new Map();
  const renamed = new Map<string, string>();
  const kept = new Set<string>();
  for (const fs of final.sheets) {
    const bs = fs.sheetOrigin ? baseOf(fs, true) : undefined;
    if (!bs) continue;
    const key = bs.name.toLowerCase();
    kept.add(key);
    if (safeSheetName(fs.name) !== bs.name) renamed.set(key, safeSheetName(fs.name));
    const rowsSame = fs.rowOrigin.length === bs.rows.length && fs.rowOrigin.every((o, i) => o === i);
    const colsSame = fs.colCount === bs.colCount && fs.colOrigin.every((o, i) => o === i);
    const rows = !rowsSame && monotonic(fs.rowOrigin) ? axisMap(fs.rowOrigin, bs.rows.length).to : undefined;
    const cols = !colsSame && monotonic(fs.colOrigin) ? axisMap(fs.colOrigin, bs.colCount).to : undefined;
    if (rows || cols) moves.set(key, { rows, cols });
  }
  const deleted = new Set(base.sheets.map((s) => s.name.toLowerCase()).filter((n) => !kept.has(n)));
  return { moves, renamed, deleted };
}

/** The formulas of the sheet's data validations and conditional formats, after `refs`. */
function remapRuleFormulas(ws: Worksheet, home: string, refs: RuleRefs) {
  if (!refs.moves.size && !refs.renamed.size && !refs.deleted.size) return;
  const map = (f: unknown) => (typeof f === "string" ? remapFormula(f, home, refs.moves, refs.renamed, refs.deleted) : f);
  const dv = (ws as unknown as { dataValidations?: { model: Record<string, { formulae?: unknown[] } | undefined> } }).dataValidations;
  // One rule object is shared by the cells of its range: keep it shared.
  const done = new Map<object, object>();
  if (dv?.model)
    for (const [addr, rule] of Object.entries(dv.model)) {
      if (!rule?.formulae?.length) continue;
      if (!done.has(rule)) done.set(rule, { ...rule, formulae: rule.formulae.map(map) });
      dv.model[addr] = done.get(rule) as typeof rule;
    }
  const cf = (ws as unknown as { conditionalFormattings?: { rules: ExcelCfRule[] }[] }).conditionalFormattings;
  for (const x of cf ?? []) for (const r of x.rules) if (r.formulae?.length) r.formulae = r.formulae.map(map);
}

/**
 * The file's own data validations (ExcelJS keeps one entry per cell, keyed by address) follow
 * their rows and columns, including those past the data; rules on deleted cells go away.
 */
function shiftDataValidations(ws: Worksheet, rows: AxisMap, cols: AxisMap, size: { rows: number; cols: number }) {
  const dv = (ws as unknown as { dataValidations?: { model: Record<string, unknown> } }).dataValidations;
  if (!dv?.model || !Object.keys(dv.model).length) return;
  const move = (a: string) => {
    const p = parseAddr(a.replace(/^.*!/, ""));
    const r = rows.to(p.r);
    const c = cols.to(p.c);
    return r === undefined || c === undefined ? null : `${colLetterOf(c)}${r + 1}`;
  };
  const next: Record<string, unknown> = {};
  for (const [addr, rule] of Object.entries(dv.model)) {
    if (!rule) continue;
    if (!/^(?:[A-Z]+\d+)(?::[A-Z]+\d+)?$/.test(addr.replace(/\$/g, ""))) {
      next[addr] = rule; // not an address we understand: leave it
      continue;
    }
    const [a, b] = addr.replace(/\$/g, "").split(":") as [string, string | undefined];
    const na = move(a);
    const nb = b ? move(b) : na;
    if (na && nb) next[b ? `${na}:${nb}` : na] = rule;
  }
  // Rows / columns inserted inside a rule's range get the rule too (Excel grows the range).
  const at = (r: number, c: number) => next[`${colLetterOf(c)}${r + 1}`];
  const fill = (map: AxisMap, size: number, cellAt: (i: number, j: number) => [number, number], other: number) => {
    for (let i = 0; i < size; i++) {
      if (map.source(i) !== undefined) continue;
      let above = i - 1;
      while (above >= 0 && map.source(above) === undefined) above--;
      let below = i + 1;
      while (below < size && map.source(below) === undefined) below++;
      if (above < 0 || below >= size) continue;
      for (let j = 0; j < other; j++) {
        const rule = at(...cellAt(above, j));
        if (rule && rule === at(...cellAt(below, j))) {
          const [r, c] = cellAt(i, j);
          next[`${colLetterOf(c)}${r + 1}`] = rule;
        }
      }
    }
  };
  // Only inserted rows / columns are looked at, across the columns / rows that have rules.
  let width = 0;
  let height = 0;
  for (const a of Object.keys(next)) {
    if (!/^[A-Z]+\d+$/.test(a)) continue;
    const p = parseAddr(a);
    if (p.c >= width) width = p.c + 1;
    if (p.r >= height) height = p.r + 1;
  }
  fill(rows, size.rows, (i, j) => [i, j], width);
  fill(cols, size.cols, (i, j) => [j, i], height);
  dv.model = next;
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
