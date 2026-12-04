/**
 * Find and replace in a sheet's values, as Excel's 查找和替换 does with 查找范围「值」: text is
 * matched case-insensitively unless `matchCase`, anywhere in the cell unless `whole` (单元格匹配).
 * Formula cells are found by their result but never replaced (their result isn't typed text).
 */
import type { Cell } from "../formats/excel/read";

export type FindOptions = { matchCase?: boolean; whole?: boolean };

/** The text a value is found by (what the cell shows, without number formatting). */
export function cellText(v: Cell): string {
  if (v === null) return "";
  if (typeof v === "boolean") return v ? "TRUE" : "FALSE";
  return String(v);
}

function pattern(query: string, opts: FindOptions, global: boolean): RegExp {
  const body = query.replace(/[.*+?^${}()|[\]\\]/g, "\\$&");
  return new RegExp(opts.whole ? `^${body}$` : body, `${opts.matchCase ? "" : "i"}${global ? "g" : ""}`);
}

export function matches(v: Cell, query: string, opts: FindOptions = {}): boolean {
  return query !== "" && v !== null && pattern(query, opts, false).test(cellText(v));
}

/**
 * The value after replacing `query` with `by` in it (undefined: no match). A number stays a number
 * when the result still reads as one (1200 with 2→3 is 1300).
 */
export function replaced(v: Cell, query: string, by: string, opts: FindOptions = {}): Cell | undefined {
  if (!matches(v, query, opts)) return undefined;
  const text = cellText(v).replace(pattern(query, opts, true), () => by);
  if (typeof v === "number" && /^[-+]?\d+(\.\d+)?([eE][-+]?\d+)?$/.test(text.trim())) return Number(text);
  if (typeof v === "boolean" && /^(true|false)$/i.test(text)) return text.toLowerCase() === "true";
  return text === "" ? null : text;
}
