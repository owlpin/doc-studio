/**
 * Conditional formats and data validations of the kinds the draft can add, read from a file.
 * Shared by the reader (rules found in the sheet XML, shown in the preview) and the writer (the
 * same rules found again in ExcelJS's model, replaced when the draft changed them), so both
 * agree on which rules are "ours". A rule outside these kinds is left alone in the file.
 */
import type { Border, ConditionalFormat, ConditionalRule, DataValidation, SheetFilter, ValidationRule } from "../../drafts/ops";

/** A conditional-format rule, from either source. `extra`: its style has parts we can't show (kept as is). */
export type RawCfRule = { type: string; operator?: string; formulae: string[]; fill?: string; color?: string; bold?: boolean; extra?: boolean };
/** A data validation, from either source. */
export type RawDvRule = { type?: string; operator?: string; formulae: (string | number)[] };

const CF_OPS: Record<string, "gt" | "gte" | "lt" | "lte" | "eq" | "ne"> = {
  greaterThan: "gt",
  greaterThanOrEqual: "gte",
  lessThan: "lt",
  lessThanOrEqual: "lte",
  equal: "eq",
  notEqual: "ne",
};
const SEARCH_RE = /^NOT\(ISERROR\(SEARCH\("((?:[^"]|"")+)",\$?[A-Z]{1,3}\$?\d+\)\)\)$/;

/** A literal formula: a number, or a quoted string. */
function literal(f: string): number | string | undefined {
  const t = f.trim();
  if (/^-?(\d+\.?\d*|\.\d+)(E[+-]?\d+)?$/i.test(t)) return Number(t);
  const m = /^"((?:[^"]|"")*)"$/.exec(t);
  return m ? m[1]!.replace(/""/g, '"') : undefined;
}

export function cfRule(raw: RawCfRule): ConditionalRule | undefined {
  if (raw.extra) return undefined;
  const style = { ...(raw.fill ? { fill: raw.fill } : {}), ...(raw.color ? { color: raw.color } : {}), ...(raw.bold ? { bold: true } : {}) };
  if (raw.type === "cellIs") {
    if (raw.operator === "between") {
      const [min, max] = raw.formulae.map(literal);
      return typeof min === "number" && typeof max === "number" && raw.formulae.length === 2 ? { when: { type: "between", min, max }, style } : undefined;
    }
    const op = raw.operator ? CF_OPS[raw.operator] : undefined;
    const value = raw.formulae.length === 1 ? literal(raw.formulae[0]!) : undefined;
    return op && value !== undefined ? { when: { type: "compare", op, value }, style } : undefined;
  }
  if (raw.type === "expression" || raw.type === "containsText") {
    const m = raw.formulae.length === 1 ? SEARCH_RE.exec(raw.formulae[0]!.trim()) : null;
    return m ? { when: { type: "contains", text: m[1]!.replace(/""/g, '"') }, style } : undefined;
  }
  return undefined;
}

// The bounds the writer uses for "integers only" / "numbers only" (no min or max).
const NO_BOUND = new Set([-2147483648, 2147483647, -1e307, 1e307]);

export function dvRule(raw: RawDvRule): ValidationRule | undefined {
  if (raw.type === "list") {
    const m = raw.formulae.length === 1 ? /^"((?:[^"]|"")*)"$/.exec(String(raw.formulae[0]).trim()) : null;
    if (!m) return undefined;
    const values = m[1]!.replace(/""/g, '"').split(",").map((v) => v.trim()).filter(Boolean);
    return values.length ? { type: "list", values } : undefined;
  }
  if (raw.type !== "whole" && raw.type !== "decimal") return undefined;
  const nums = raw.formulae.map((f) => (typeof f === "number" ? f : literal(String(f))));
  if (nums.some((n) => typeof n !== "number")) return undefined;
  const [a, b] = nums as number[];
  const bound = (n: number | undefined) => (n === undefined || NO_BOUND.has(n) ? undefined : n);
  const integer = raw.type === "whole";
  const op = raw.operator ?? "between";
  let min: number | undefined;
  let max: number | undefined;
  if (op === "between" && nums.length === 2) [min, max] = [bound(a), bound(b)];
  else if (op === "greaterThanOrEqual" && nums.length === 1) min = bound(a);
  else if (op === "lessThanOrEqual" && nums.length === 1) max = bound(a);
  else return undefined;
  return { type: "number", ...(min !== undefined ? { min } : {}), ...(max !== undefined ? { max } : {}), integer };
}

/** "A1:B3 D4" -> rectangles (0-based, inclusive). Undefined when a part isn't a plain range. */
export function sqrefRects(sqref: string): { r0: number; r1: number; c0: number; c1: number }[] | undefined {
  const out = [];
  for (const part of sqref.trim().split(/\s+/)) {
    const m = /^\$?([A-Z]{1,3})\$?(\d+)(?::\$?([A-Z]{1,3})\$?(\d+))?$/.exec(part);
    if (!m) return undefined;
    const c0 = colIndex(m[1]!);
    const r0 = Number(m[2]) - 1;
    const c1 = m[3] ? colIndex(m[3]) : c0;
    const r1 = m[4] ? Number(m[4]) - 1 : r0;
    out.push({ r0: Math.min(r0, r1), r1: Math.max(r0, r1), c0: Math.min(c0, c1), c1: Math.max(c0, c1) });
  }
  return out;
}

function colIndex(letters: string): number {
  let c = 0;
  for (const ch of letters) c = c * 26 + (ch.charCodeAt(0) - 64);
  return c - 1;
}

const decode = (s: string) =>
  s.replace(/&(quot|amp|lt|gt|apos|#\d+|#x[0-9a-f]+);/gi, (_, e: string) =>
    e === "quot" ? '"' : e === "amp" ? "&" : e === "lt" ? "<" : e === "gt" ? ">" : e === "apos" ? "'" : String.fromCodePoint(e[1] === "x" || e[1] === "X" ? parseInt(e.slice(2), 16) : Number(e.slice(1))),
  );
const attr = (tag: string, name: string) => {
  const m = new RegExp(`\\s${name}="([^"]*)"`).exec(tag);
  return m ? decode(m[1]!) : undefined;
};
const rgbOf = (tag: string | undefined) => {
  const rgb = tag ? attr(tag, "rgb") : undefined;
  return rgb && /^([0-9A-Fa-f]{2})?[0-9A-Fa-f]{6}$/.test(rgb) ? rgb.slice(-6).toUpperCase() : undefined;
};

/**
 * The cell borders of styles.xml (<borders>, indexed by an xf's borderId): the sides with a line.
 * A color given as RGB is kept; theme / indexed colors show as the default.
 */
export function parseBorders(stylesXml: string): (Border | undefined)[] {
  const block = /<borders\b[^>]*>([\s\S]*?)<\/borders>/.exec(stylesXml)?.[1];
  if (!block) return [];
  const styles = new Set(["thin", "medium", "thick", "dashed", "dotted", "double"]);
  const aliases: Record<string, BorderLine> = { hair: "dotted", mediumDashed: "dashed", dashDot: "dashed", mediumDashDot: "dashed", dashDotDot: "dotted", mediumDashDotDot: "dotted", slantDashDot: "dashed" };
  return [...block.matchAll(/<border\b[^>]*\/>|<border\b[^>]*>([\s\S]*?)<\/border>/g)].map((m) => {
    const body = m[1] ?? "";
    const out: Border = {};
    for (const side of ["top", "right", "bottom", "left"] as const) {
      const tag = new RegExp(`<${side}\\b[^>]*?(?:/>|>([\\s\\S]*?)</${side}>)`).exec(body);
      const style = tag ? attr(tag[0], "style") : undefined;
      if (!style || style === "none") continue;
      const line = styles.has(style) ? (style as BorderLine) : aliases[style];
      if (!line) continue;
      const color = rgbOf(/<color\b[^>]*\/>/.exec(tag![1] ?? "")?.[0]);
      out[side] = color ? { style: line, color } : { style: line };
    }
    return Object.keys(out).length ? out : undefined;
  });
}
type BorderLine = Exclude<Border["top"], "none" | undefined>["style"];

/** A differential style (styles.xml <dxf>) as the parts a conditional format can show. */
type Dxf = Pick<RawCfRule, "fill" | "color" | "bold" | "extra">;

/** The <dxf> entries of styles.xml, in order. */
export function parseDxfs(stylesXml: string): Dxf[] {
  const block = /<dxfs\b[^>]*>([\s\S]*?)<\/dxfs>/.exec(stylesXml)?.[1];
  if (!block) return [];
  return [...block.matchAll(/<dxf>([\s\S]*?)<\/dxf>|<dxf\/>/g)].map((m) => {
    const body = m[1] ?? "";
    const out: Dxf = {};
    const font = /<font>([\s\S]*?)<\/font>/.exec(body)?.[1];
    if (font) {
      const b = /<b(\s[^>]*)?\/>/.exec(font);
      if (b && attr(b[0], "val") !== "0" && attr(b[0], "val") !== "false") out.bold = true;
      const color = /<color\b[^>]*\/>/.exec(font)?.[0];
      if (color) {
        out.color = rgbOf(color);
        if (!out.color) out.extra = true; // theme / indexed color
      }
      // Anything else showing (italic, underline, strike-through, size, name): not ours.
      for (const t of font.matchAll(/<(\w+)(\s[^>]*)?\/>/g)) {
        if (t[1] === "b" || t[1] === "color") continue;
        if (attr(t[0], "val") !== "0" && attr(t[0], "val") !== "false") out.extra = true;
      }
    }
    const fill = /<fill>([\s\S]*?)<\/fill>/.exec(body)?.[1];
    if (fill) {
      const bg = /<bgColor\b[^>]*\/>/.exec(fill)?.[0];
      out.fill = rgbOf(bg);
      if (!out.fill || /<gradientFill/.test(fill)) out.extra = true;
    }
    if (/<(border|numFmt|alignment|protection)\b/.test(body)) out.extra = true;
    return out;
  });
}

/** Frozen panes in a sheet's XML (the part before <sheetData>). */
export function parseFreeze(headXml: string): { rows: number; cols: number } | undefined {
  const pane = /<pane\b[^>]*>/.exec(headXml)?.[0];
  if (!pane) return undefined;
  const state = attr(pane, "state");
  if (state !== "frozen" && state !== "frozenSplit") return undefined;
  const rows = Math.round(Number(attr(pane, "ySplit") ?? 0)) || 0;
  const cols = Math.round(Number(attr(pane, "xSplit") ?? 0)) || 0;
  return rows || cols ? { rows, cols } : undefined;
}

/**
 * The sheet's AutoFilter (the part after </sheetData>): its range, and per column the values a row
 * may have (<filters>; "" for blank). Criteria of other kinds (custom, date groups, top 10, colors)
 * go to `kept` as they are.
 */
export function parseFilter(tailXml: string): SheetFilter | undefined {
  const tag = /<autoFilter\b[^>]*?(\/>|>([\s\S]*?)<\/autoFilter>)/.exec(tailXml);
  const ref = tag ? attr(tag[0], "ref") : undefined;
  const rect = ref ? sqrefRects(ref.includes(":") ? ref : `${ref}:${ref}`)?.[0] : undefined;
  if (!tag || !rect) return undefined;
  const criteria: Record<number, string[]> = {};
  const kept: Record<number, string> = {};
  for (const fc of (tag[2] ?? "").matchAll(/<filterColumn\b[^>]*>([\s\S]*?)<\/filterColumn>/g)) {
    const col = Number(attr(fc[0], "colId"));
    if (!Number.isInteger(col)) continue;
    const filters = /<filters\b[^>]*?(\/>|>([\s\S]*?)<\/filters>)/.exec(fc[1]!);
    // Plain value lists only; anything else (date groups, custom, top 10, colors) is kept as it is.
    if (!filters || /<dateGroupItem\b/.test(filters[2] ?? "") || fc[1]!.replace(filters[0], "").trim()) {
      kept[rect.c0 + col] = fc[1]!;
      continue;
    }
    const values = [...(filters[2] ?? "").matchAll(/<filter\b[^>]*\/>/g)].map((f) => attr(f[0], "val") ?? "");
    if (attr(filters[0], "blank") === "1" || attr(filters[0], "blank") === "true") values.push("");
    criteria[rect.c0 + col] = values;
  }
  return Object.keys(kept).length ? { ...rect, criteria, kept } : { ...rect, criteria };
}

/** Our kinds of conditional formats in a sheet's XML (the part after </sheetData>). */
export function parseConditional(tailXml: string, dxfs: Dxf[]): ConditionalFormat[] {
  const out: ConditionalFormat[] = [];
  for (const m of tailXml.matchAll(/<conditionalFormatting\b([^>]*)>([\s\S]*?)<\/conditionalFormatting>/g)) {
    const rects = sqrefRects(attr(m[1]!, "sqref") ?? "");
    if (!rects) continue;
    for (const r of m[2]!.matchAll(/<cfRule\b([^>]*?)(?:\/>|>([\s\S]*?)<\/cfRule>)/g)) {
      const tag = r[1]!;
      const dxfId = attr(tag, "dxfId");
      const dxf = dxfId !== undefined ? dxfs[Number(dxfId)] : undefined;
      if (dxfId !== undefined && !dxf) continue;
      const formulae = [...(r[2] ?? "").matchAll(/<formula>([\s\S]*?)<\/formula>/g)].map((f) => decode(f[1]!));
      const rule = cfRule({ type: attr(tag, "type") ?? "", operator: attr(tag, "operator"), formulae, ...dxf });
      if (rule) for (const rect of rects) out.push({ ...rect, ...rule });
    }
  }
  return out;
}

/** Our kinds of data validations in a sheet's XML (the part after </sheetData>). */
export function parseValidations(tailXml: string): DataValidation[] {
  const out: DataValidation[] = [];
  const block = /<dataValidations\b[^>]*>([\s\S]*?)<\/dataValidations>/.exec(tailXml)?.[1];
  if (!block) return out;
  for (const m of block.matchAll(/<dataValidation\b([^>]*?)(?:\/>|>([\s\S]*?)<\/dataValidation>)/g)) {
    const rects = sqrefRects(attr(m[1]!, "sqref") ?? "");
    if (!rects) continue;
    const formulae = [...(m[2] ?? "").matchAll(/<formula[12]>([\s\S]*?)<\/formula[12]>/g)].map((f) => decode(f[1]!));
    const rule = dvRule({ type: attr(m[1]!, "type"), operator: attr(m[1]!, "operator"), formulae });
    if (rule) for (const rect of rects) out.push({ ...rect, rule });
  }
  return out;
}
