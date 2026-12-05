/**
 * Tiny arithmetic expression language for computed columns:
 *   number literals, [列名] references, + - * /, parentheses, unary minus.
 * Evaluates per row with Excel's semantics, so the cached value matches what Excel
 * recalculates from the written formula: blank cells count as 0, numeric text
 * ("1,200", "45%") is coerced, other text gives #VALUE!, division by zero #DIV/0!,
 * and errors in referenced cells propagate. Converts to an Excel formula template by
 * mapping [列名] -> column letter + {row}.
 */

export type ExcelError = "#VALUE!" | "#DIV/0!" | "#N/A" | "#REF!" | "#NAME?" | "#NUM!" | "#NULL!";
const EXCEL_ERRORS = new Set<string>(["#VALUE!", "#DIV/0!", "#N/A", "#REF!", "#NAME?", "#NUM!", "#NULL!"]);
export const isExcelError = (v: unknown): v is ExcelError => typeof v === "string" && EXCEL_ERRORS.has(v);

type Node =
  | { k: "num"; v: number }
  | { k: "col"; name: string }
  | { k: "neg"; a: Node }
  | { k: "bin"; op: "+" | "-" | "*" | "/"; a: Node; b: Node };

export type CompiledExpr = {
  columns: string[];
  evaluate: (get: (column: string) => unknown) => number | ExcelError;
  toFormula: (letterOf: (column: string) => string) => string;
};

export function compileExpr(src: string): CompiledExpr {
  const tokens = tokenize(src);
  let i = 0;
  const peek = () => tokens[i];
  const next = () => tokens[i++];

  function primary(): Node {
    const t = next();
    if (!t) throw new Error(`表达式不完整：${src}`);
    if (t.t === "num") return { k: "num", v: t.v };
    if (t.t === "col") return { k: "col", name: t.v };
    if (t.t === "op" && t.v === "-") return { k: "neg", a: primary() };
    if (t.t === "op" && t.v === "(") {
      const e = additive();
      const close = next();
      if (!close || close.t !== "op" || close.v !== ")") throw new Error(`缺少右括号：${src}`);
      return e;
    }
    throw new Error(`表达式中出现意外的符号「${t.v}」：${src}`);
  }
  function multiplicative(): Node {
    let a = primary();
    for (let t = peek(); t?.t === "op" && (t.v === "*" || t.v === "/"); t = peek()) {
      next();
      a = { k: "bin", op: t.v, a, b: primary() };
    }
    return a;
  }
  function additive(): Node {
    let a = multiplicative();
    for (let t = peek(); t?.t === "op" && (t.v === "+" || t.v === "-"); t = peek()) {
      next();
      a = { k: "bin", op: t.v, a, b: multiplicative() };
    }
    return a;
  }

  const ast = additive();
  if (i < tokens.length) throw new Error(`表达式末尾有多余内容：${src}`);

  const columns = new Set<string>();
  (function walk(n: Node) {
    if (n.k === "col") columns.add(n.name);
    else if (n.k === "neg") walk(n.a);
    else if (n.k === "bin") (walk(n.a), walk(n.b));
  })(ast);

  function evalNode(n: Node, get: (c: string) => unknown): number | ExcelError {
    switch (n.k) {
      case "num":
        return n.v;
      case "col": {
        const v = get(n.name);
        if (v === null || v === undefined || v === "") return 0; // Excel: blank cell = 0
        if (isExcelError(v)) return v;
        // Dates (ISO text) and times are numbers in Excel: "[到期日]-[开始日]" gives the days between.
        return toNumber(v) ?? (typeof v === "string" ? (dateSerial(v) ?? timeSerial(v)) : undefined) ?? "#VALUE!";
      }
      case "neg": {
        const a = evalNode(n.a, get);
        return typeof a === "string" ? a : -a;
      }
      case "bin": {
        const a = evalNode(n.a, get);
        if (typeof a === "string") return a;
        const b = evalNode(n.b, get);
        if (typeof b === "string") return b;
        if (n.op === "+") return a + b;
        if (n.op === "-") return a - b;
        if (n.op === "*") return a * b;
        return b === 0 ? "#DIV/0!" : a / b;
      }
    }
  }
  function formulaNode(n: Node, letterOf: (c: string) => string): string {
    switch (n.k) {
      case "num":
        return String(n.v);
      case "col":
        return `${letterOf(n.name)}{row}`;
      case "neg":
        return `-(${formulaNode(n.a, letterOf)})`;
      case "bin":
        return `(${formulaNode(n.a, letterOf)}${n.op}${formulaNode(n.b, letterOf)})`;
    }
  }

  return {
    columns: [...columns],
    evaluate: (get) => {
      const v = evalNode(ast, get);
      if (typeof v === "string") return v;
      return Number.isFinite(v) ? Math.round(v * 1e10) / 1e10 : "#NUM!";
    },
    toFormula: (letterOf) => formulaNode(ast, letterOf).replace(/^\((.*)\)$/, "$1"),
  };
}

type Token = { t: "num"; v: number } | { t: "col"; v: string } | { t: "op"; v: "+" | "-" | "*" | "/" | "(" | ")" };

function tokenize(src: string): Token[] {
  const out: Token[] = [];
  let i = 0;
  while (i < src.length) {
    const ch = src[i]!;
    if (/\s/.test(ch)) {
      i++;
    } else if (ch === "[") {
      const end = src.indexOf("]", i);
      if (end < 0) throw new Error(`列引用缺少 ]：${src}`);
      out.push({ t: "col", v: src.slice(i + 1, end) });
      i = end + 1;
    } else if (/[0-9.]/.test(ch)) {
      const m = /^[0-9]*\.?[0-9]+(e[+-]?[0-9]+)?/i.exec(src.slice(i));
      if (!m) throw new Error(`无法解析数字：${src.slice(i)}`);
      out.push({ t: "num", v: Number(m[0]) });
      i += m[0].length;
    } else if ("+-*/()".includes(ch)) {
      out.push({ t: "op", v: ch as "+" });
      i++;
    } else {
      throw new Error(`表达式中不支持的字符「${ch}」。列名请用方括号，如 [销量]：${src}`);
    }
  }
  return out;
}

const DATE_RE = /^(\d{4})-(\d{2})-(\d{2})(?:[ T](\d{2}):(\d{2})(?::(\d{2}))?)?$/;

/** Excel serial number of an ISO date string ("2025-01-03" → 45660), or undefined. */
export function dateSerial(s: string): number | undefined {
  const m = DATE_RE.exec(s);
  if (!m) return undefined;
  const ms = Date.UTC(+m[1]!, +m[2]! - 1, +m[3]!, +(m[4] ?? 0), +(m[5] ?? 0), +(m[6] ?? 0));
  if (Number.isNaN(ms)) return undefined;
  return ms / 86_400_000 + 25_569;
}

const TIME_RE = /^(\d{1,4}):([0-5]\d)(?::([0-5]\d(?:\.\d+)?))?$/;

/**
 * Excel serial number (a fraction of a day) of a time the reader shows as "08:30" / "8:30:15" / "25:30" (an
 * elapsed [h]:mm format), or undefined. Excel itself reads such text as a time in arithmetic.
 */
export function timeSerial(s: string): number | undefined {
  const m = TIME_RE.exec(s.trim());
  if (!m) return undefined;
  return (+m[1]! * 3600 + +m[2]! * 60 + +(m[3] ?? 0)) / 86_400;
}


/** Lenient numeric coercion: "1,234.5", "¥12", "45%", " 3 " -> numbers; else null. */
export function toNumber(v: unknown): number | null {
  if (typeof v === "number") return Number.isFinite(v) ? v : null;
  if (typeof v === "boolean") return v ? 1 : 0;
  if (typeof v !== "string") return null;
  let s = v.trim().replace(/[,，\s]/g, "").replace(/^[¥￥$€£]/, "");
  let scale = 1;
  if (s.endsWith("%")) {
    s = s.slice(0, -1);
    scale = 0.01;
  }
  if (s === "" || !/^[-+]?(\d+\.?\d*|\.\d+)(e[-+]?\d+)?$/i.test(s)) return null;
  return Number(s) * scale;
}
