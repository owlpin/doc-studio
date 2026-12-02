/**
 * A small formula evaluator, so formulas the agent writes show a value in the preview (and in
 * Quick Look / WeChat previews of the saved file) instead of an empty cell. It covers the
 * everyday functions a spreadsheet beginner meets; anything else — an unknown function, a
 * defined name, a circular reference — makes the formula "unsupported" and its cell keeps
 * whatever value it had. Excel still recalculates everything on open (fullCalcOnLoad).
 */
import { colIndex } from "./a1";
import { isExcelError, type ExcelError } from "./expr";
import type { Cell } from "./read";

export type Scalar = number | string | boolean | null | ExcelError;
type Ref = { k: "ref"; sheet: string | null; r0: number; c0: number; r1: number; c1: number };
type Val = Scalar | Ref;

type Node =
  | { k: "lit"; v: Scalar }
  | Ref
  | { k: "un"; op: "-" | "+" | "%"; a: Node }
  | { k: "bin"; op: string; a: Node; b: Node }
  | { k: "fn"; name: string; args: Node[] };

/** Thrown when a formula uses something this evaluator doesn't model; the cell keeps its value. */
export class Unsupported extends Error {}
/** Thrown when the work budget runs out. */
export class OutOfBudget extends Error {}

const ERR = (e: ExcelError) => e;
const OPEN_END = 1_048_575;

// ---------- parsing ----------

type Tok = { t: "num"; v: number } | { t: "str"; v: string } | { t: "ref"; v: Ref } | { t: "fn"; v: string } | { t: "op"; v: string } | { t: "bool"; v: boolean } | { t: "err"; v: ExcelError };

const SHEET_RE = /(?:'((?:[^']|'')+)'|([^\s!'(),:+\-*/^&=<>"{};%]+))!/y;
const CELL_RANGE_RE = /\$?([A-Za-z]{1,3})\$?(\d+)(?::\$?([A-Za-z]{1,3})\$?(\d+))?(?![\w(])/y;
const COL_RANGE_RE = /\$?([A-Za-z]{1,3}):\$?([A-Za-z]{1,3})(?![\w(])/y;
const NUM_RE = /(?:\d+\.?\d*|\.\d+)(?:[eE][+-]?\d+)?/y;
const FN_RE = /(?:_xlfn\.|_xlws\.)?([A-Za-z][A-Za-z0-9.]*)\s*\(/y;
const BOOL_RE = /(TRUE|FALSE)(?![\w(.])/iy;
const ERR_RE = /#(?:DIV\/0!|N\/A|VALUE!|REF!|NAME\?|NUM!|NULL!)/y;
const OPS = ["<>", "<=", ">=", "=", "<", ">", "+", "-", "*", "/", "^", "&", "%", "(", ")", ","];

function at(re: RegExp, src: string, i: number): RegExpExecArray | null {
  re.lastIndex = i;
  return re.exec(src);
}

function refFrom(sheet: string | null, m: RegExpExecArray, cols: boolean): Ref {
  if (cols) {
    const a = colIndex(m[1]!);
    const b = colIndex(m[2]!);
    return { k: "ref", sheet, r0: 0, r1: OPEN_END, c0: Math.min(a, b), c1: Math.max(a, b) };
  }
  const ra = Number(m[2]) - 1;
  const ca = colIndex(m[1]!);
  const rb = m[4] ? Number(m[4]) - 1 : ra;
  const cb = m[3] ? colIndex(m[3]) : ca;
  return { k: "ref", sheet, r0: Math.min(ra, rb), r1: Math.max(ra, rb), c0: Math.min(ca, cb), c1: Math.max(ca, cb) };
}

function tokenize(src: string): Tok[] {
  const out: Tok[] = [];
  let i = 0;
  while (i < src.length) {
    const ch = src[i]!;
    if (/\s/.test(ch)) {
      i++;
      continue;
    }
    if (ch === '"') {
      let s = "";
      i++;
      for (;;) {
        if (i >= src.length) throw new Unsupported("unterminated string");
        if (src[i] === '"') {
          if (src[i + 1] === '"') {
            s += '"';
            i += 2;
            continue;
          }
          i++;
          break;
        }
        s += src[i++];
      }
      out.push({ t: "str", v: s });
      continue;
    }
    let m: RegExpExecArray | null;
    if ((m = at(ERR_RE, src, i))) {
      out.push({ t: "err", v: m[0] as ExcelError });
      i += m[0].length;
      continue;
    }
    // Sheet-qualified reference: 明细!B2, '一季度 明细'!A:A
    if ((m = at(SHEET_RE, src, i)) && !/^\d/.test(m[0])) {
      const sheet = m[1] !== undefined ? m[1].replace(/''/g, "'") : m[2]!;
      const j = i + m[0].length;
      const col = at(COL_RANGE_RE, src, j);
      const cell = col ? null : at(CELL_RANGE_RE, src, j);
      const hit = col ?? cell;
      if (!hit) throw new Unsupported("reference");
      out.push({ t: "ref", v: refFrom(sheet, hit, !!col) });
      i = j + hit[0].length;
      continue;
    }
    if ((m = at(BOOL_RE, src, i))) {
      out.push({ t: "bool", v: m[1]!.toUpperCase() === "TRUE" });
      i += m[0].length;
      continue;
    }
    if ((m = at(FN_RE, src, i))) {
      out.push({ t: "fn", v: m[1]!.toUpperCase() });
      i += m[0].length;
      continue;
    }
    if ((m = at(COL_RANGE_RE, src, i))) {
      out.push({ t: "ref", v: refFrom(null, m, true) });
      i += m[0].length;
      continue;
    }
    if ((m = at(CELL_RANGE_RE, src, i))) {
      out.push({ t: "ref", v: refFrom(null, m, false) });
      i += m[0].length;
      continue;
    }
    if ((m = at(NUM_RE, src, i))) {
      out.push({ t: "num", v: Number(m[0]) });
      i += m[0].length;
      continue;
    }
    const op = OPS.find((o) => src.startsWith(o, i));
    if (!op) throw new Unsupported(`token at ${i}`); // defined names, array constants, …
    out.push({ t: "op", v: op });
    i += op.length;
  }
  return out;
}

export function parseFormula(src: string): Node {
  const toks = tokenize(src.replace(/^=/, ""));
  let i = 0;
  const peek = () => toks[i];
  const isOp = (v: string) => peek()?.t === "op" && peek()!.v === v;
  const expect = (v: string) => {
    if (!isOp(v)) throw new Unsupported(`expected ${v}`);
    i++;
  };

  const binary = (ops: string[], next: () => Node) => (): Node => {
    let a = next();
    while (peek()?.t === "op" && ops.includes(peek()!.v as string)) {
      const op = toks[i++]!.v as string;
      a = { k: "bin", op, a, b: next() };
    }
    return a;
  };
  const primary = (): Node => {
    const t = toks[i++];
    if (!t) throw new Unsupported("incomplete");
    switch (t.t) {
      case "num":
        return { k: "lit", v: t.v };
      case "str":
        return { k: "lit", v: t.v };
      case "bool":
        return { k: "lit", v: t.v };
      case "err":
        return { k: "lit", v: t.v };
      case "ref":
        return t.v;
      case "fn": {
        const args: Node[] = [];
        if (!isOp(")")) {
          for (;;) {
            // An omitted argument (=IF(A1,,1)) is an empty value.
            args.push(isOp(",") || isOp(")") ? { k: "lit", v: null } : compare());
            if (isOp(",")) {
              i++;
              continue;
            }
            break;
          }
        }
        expect(")");
        return { k: "fn", name: t.v, args };
      }
      case "op":
        if (t.v === "(") {
          const e = compare();
          expect(")");
          return e;
        }
        if (t.v === "-" || t.v === "+") return { k: "un", op: t.v, a: unary() };
    }
    throw new Unsupported(`unexpected ${String(t.v)}`);
  };
  const postfix = (): Node => {
    let a = primary();
    while (isOp("%")) {
      i++;
      a = { k: "un", op: "%", a };
    }
    return a;
  };
  const unary = (): Node => {
    if (isOp("-") || isOp("+")) {
      const op = toks[i++]!.v as "-" | "+";
      return { k: "un", op, a: unary() };
    }
    return postfix();
  };
  const power = binary(["^"], unary);
  const mul = binary(["*", "/"], power);
  const add = binary(["+", "-"], mul);
  const concat = binary(["&"], add);
  const compare = binary(["=", "<>", "<", ">", "<=", ">="], concat);

  const node = compare();
  if (i < toks.length) throw new Unsupported("trailing tokens");
  return node;
}

// ---------- coercion ----------

const DATE_RE = /^(\d{4})-(\d{2})-(\d{2})(?:[ T](\d{2}):(\d{2})(?::(\d{2}))?)?$/;

/** Excel serial number of an ISO date string ("2025-01-03" → 45660), or undefined. */
export function dateSerial(s: string): number | undefined {
  const m = DATE_RE.exec(s);
  if (!m) return undefined;
  const ms = Date.UTC(+m[1]!, +m[2]! - 1, +m[3]!, +(m[4] ?? 0), +(m[5] ?? 0), +(m[6] ?? 0));
  if (Number.isNaN(ms)) return undefined;
  return ms / 86_400_000 + 25_569;
}

function serialParts(n: number) {
  const d = new Date(Math.round((n - 25_569) * 86_400_000));
  return { y: d.getUTCFullYear(), m: d.getUTCMonth() + 1, d: d.getUTCDate() };
}

/** Numeric text Excel would coerce: "1,200", " 3.5 ", "45%", "-2e3", dates. */
function textToNumber(s: string): number | undefined {
  const t = s.trim();
  if (!t) return undefined;
  const pct = t.endsWith("%");
  const body = (pct ? t.slice(0, -1) : t).replace(/,(?=\d{3}(?:\D|$))/g, "");
  if (/^[+-]?(?:\d+\.?\d*|\.\d+)(?:[eE][+-]?\d+)?$/.test(body)) return Number(body) / (pct ? 100 : 1);
  return dateSerial(t);
}

function toNumber(v: Scalar): number | ExcelError {
  if (v === null) return 0;
  if (typeof v === "number") return v;
  if (typeof v === "boolean") return v ? 1 : 0;
  if (isExcelError(v)) return v;
  return textToNumber(v) ?? ERR("#VALUE!");
}

function toText(v: Scalar): string | ExcelError {
  if (v === null) return "";
  if (typeof v === "boolean") return v ? "TRUE" : "FALSE";
  if (typeof v === "number") return formatNumber(v);
  return v;
}

function toBool(v: Scalar): boolean | ExcelError {
  if (v === null) return false;
  if (typeof v === "boolean") return v;
  if (typeof v === "number") return v !== 0;
  if (isExcelError(v)) return v;
  const u = v.toUpperCase();
  if (u === "TRUE") return true;
  if (u === "FALSE") return false;
  return ERR("#VALUE!");
}

/** Like Excel's 15 significant digits: 0.1+0.2 shows 0.3. */
export function tidy(n: number): number {
  return Number.isFinite(n) ? Number(n.toPrecision(15)) : n;
}

function formatNumber(n: number): string {
  return String(tidy(n));
}

const isErr = isExcelError;

// ---------- evaluation ----------

export type Workbook = {
  /** Sheet the formula sits in (for unqualified references) and the formula's own row (implicit intersection). */
  value(sheet: string, r: number, c: number): Scalar;
  /** Rows actually used by a sheet (to clamp whole-column references). */
  rowCount(sheet: string): number;
  hasSheet(sheet: string): boolean;
};

type Ctx = { wb: Workbook; sheet: string; row: number; budget: { left: number } };

function spend(ctx: Ctx, n: number) {
  ctx.budget.left -= n;
  if (ctx.budget.left < 0) throw new OutOfBudget();
}

function sheetOf(ctx: Ctx, ref: Ref): string {
  const name = ref.sheet ?? ctx.sheet;
  if (!ctx.wb.hasSheet(name)) throw new Unsupported("unknown sheet");
  return name;
}

/**
 * A cell's value as Excel sees it. Dates are held as ISO text ("2025-01-04") but are numbers in
 * Excel: compare, test (ISNUMBER) and look them up as serial numbers.
 */
function read(ctx: Ctx, sheet: string, r: number, c: number): Scalar {
  const v = ctx.wb.value(sheet, r, c);
  return typeof v === "string" ? (dateSerial(v) ?? v) : v;
}

type Grid = { rows: number; cols: number; get: (i: number, j: number) => Scalar };

/** Rows of `ref` that hold data (whole columns stop at the sheet's last used row). */
function usedRows(ctx: Ctx, ref: Ref): number {
  const declared = ref.r1 - ref.r0 + 1;
  return Math.max(1, Math.min(declared, ctx.wb.rowCount(sheetOf(ctx, ref)) - ref.r0));
}

/** The cells of a reference, row-major; `rows` defaults to the used area. */
function cells(ctx: Ctx, ref: Ref, rows = usedRows(ctx, ref)): Grid {
  const sheet = sheetOf(ctx, ref);
  const cols = ref.c1 - ref.c0 + 1;
  spend(ctx, rows * cols);
  return { rows, cols, get: (i, j) => (ref.r0 + i <= ref.r1 ? read(ctx, sheet, ref.r0 + i, ref.c0 + j) : null) };
}

/**
 * Ranges that must have the same shape (COUNTIFS, SUMPRODUCT): compared as written (A:A and 明细!B:B
 * match), then all read to the same used height. Null when the shapes differ.
 */
function aligned(ctx: Ctx, refs: Ref[]): Grid[] | null {
  const h = refs[0]!.r1 - refs[0]!.r0;
  const w = refs[0]!.c1 - refs[0]!.c0;
  if (refs.some((r) => r.r1 - r.r0 !== h || r.c1 - r.c0 !== w)) return null;
  const rows = Math.max(...refs.map((r) => usedRows(ctx, r)));
  return refs.map((r) => cells(ctx, r, rows));
}

/** `ref`'s top-left cell stretched to `rows` × `cols` (SUMIF's sum range follows the criteria range). */
function resized(ref: Ref, rows: number, cols: number): Ref {
  return { ...ref, r1: ref.r0 + rows - 1, c1: ref.c0 + cols - 1 };
}

function flat(ctx: Ctx, v: Val): Scalar[] {
  if (v === null || typeof v !== "object") return [v];
  const g = cells(ctx, v);
  const out: Scalar[] = [];
  for (let i = 0; i < g.rows; i++) for (let j = 0; j < g.cols; j++) out.push(g.get(i, j));
  return out;
}

/** A reference used where one value is expected: a single cell, or implicit intersection with the formula's row. */
function scalar(ctx: Ctx, v: Val): Scalar {
  if (v === null || typeof v !== "object") return v;
  const sheet = sheetOf(ctx, v);
  if (v.r0 === v.r1 && v.c0 === v.c1) return read(ctx, sheet, v.r0, v.c0);
  if (v.c0 === v.c1 && ctx.row >= v.r0 && ctx.row <= v.r1 && (v.sheet === null || v.sheet === ctx.sheet)) return read(ctx, sheet, ctx.row, v.c0);
  return ERR("#VALUE!");
}

function evalNode(ctx: Ctx, n: Node | undefined): Val {
  if (!n) throw new Unsupported("missing argument");
  switch (n.k) {
    case "lit":
      return n.v;
    case "ref":
      return n;
    case "un": {
      const v = scalar(ctx, evalNode(ctx, n.a));
      const x = toNumber(v);
      if (isErr(x)) return x;
      return n.op === "-" ? -x : n.op === "%" ? x / 100 : x;
    }
    case "bin":
      return binary(n.op, scalar(ctx, evalNode(ctx, n.a)), scalar(ctx, evalNode(ctx, n.b)));
    case "fn":
      return call(ctx, n.name, n.args);
  }
}

function binary(op: string, a: Scalar, b: Scalar): Scalar {
  if (op === "&") {
    const x = toText(a);
    if (isErr(x)) return x;
    const y = toText(b);
    if (isErr(y)) return y;
    return x + y;
  }
  if (["=", "<>", "<", ">", "<=", ">="].includes(op)) {
    if (isErr(a)) return a;
    if (isErr(b)) return b;
    const c = compareValues(a, b);
    switch (op) {
      case "=":
        return c === 0;
      case "<>":
        return c !== 0;
      case "<":
        return c < 0;
      case ">":
        return c > 0;
      case "<=":
        return c <= 0;
      default:
        return c >= 0;
    }
  }
  const x = toNumber(a);
  if (isErr(x)) return x;
  const y = toNumber(b);
  if (isErr(y)) return y;
  switch (op) {
    case "+":
      return x + y;
    case "-":
      return x - y;
    case "*":
      return x * y;
    case "/":
      return y === 0 ? ERR("#DIV/0!") : x / y;
    case "^": {
      const r = x ** y;
      return Number.isFinite(r) ? r : ERR("#NUM!");
    }
  }
  throw new Unsupported(op);
}

/** Excel ordering: numbers < text < booleans; text compares case-insensitively; blank acts as 0 / "". */
function compareValues(a: Scalar, b: Scalar): number {
  const rank = (v: Scalar) => (typeof v === "number" ? 0 : typeof v === "string" ? 1 : typeof v === "boolean" ? 2 : -1);
  if (a === null) a = typeof b === "string" ? "" : typeof b === "boolean" ? false : 0;
  if (b === null) b = typeof a === "string" ? "" : typeof a === "boolean" ? false : 0;
  const ra = rank(a);
  const rb = rank(b);
  if (ra !== rb) return ra - rb;
  if (typeof a === "number") return tidy(a) - tidy(b as number);
  if (typeof a === "string") {
    const x = a.toLowerCase();
    const y = (b as string).toLowerCase();
    return x < y ? -1 : x > y ? 1 : 0;
  }
  return Number(a) - Number(b);
}

// ---------- criteria (SUMIF / COUNTIFS …) ----------

function wildcard(p: string): RegExp {
  let re = "";
  for (let i = 0; i < p.length; i++) {
    const ch = p[i]!;
    if (ch === "~" && i + 1 < p.length) re += p[++i]!.replace(/[.*+?^${}()|[\]\\]/g, "\\$&");
    else if (ch === "*") re += "[\\s\\S]*";
    else if (ch === "?") re += "[\\s\\S]";
    else re += ch.replace(/[.*+?^${}()|[\]\\]/g, "\\$&");
  }
  return new RegExp(`^${re}$`, "i");
}

function criterion(c: Scalar): (v: Scalar) => boolean {
  if (typeof c === "number") return (v) => equalsNumber(v, c);
  if (typeof c === "boolean") return (v) => v === c;
  if (c === null) return (v) => v === null || v === "";
  const m = /^(<>|<=|>=|=|<|>)?([\s\S]*)$/.exec(c)!;
  const op = m[1] ?? "=";
  const rest = m[2]!;
  const num = textToNumber(rest);
  if (rest === "") return op === "<>" ? (v) => v !== null && v !== "" : (v) => v === null || v === "";
  if (num !== undefined) {
    if (op === "=" || op === "<>") return (v) => equalsNumber(v, num) === (op === "=");
    return (v) => {
      const x = cellNumber(v);
      if (x === undefined) return false;
      const d = tidy(x) - tidy(num);
      return op === "=" ? d === 0 : op === "<>" ? d !== 0 : op === "<" ? d < 0 : op === ">" ? d > 0 : op === "<=" ? d <= 0 : d >= 0;
    };
  }
  if (op === "=" || op === "<>") {
    const re = wildcard(rest);
    return (v) => {
      const hit = typeof v === "string" && !isErr(v) && re.test(v);
      return op === "=" ? hit : !hit;
    };
  }
  return (v) => {
    if (typeof v !== "string" || isErr(v)) return false;
    const d = compareValues(v, rest);
    return op === "<" ? d < 0 : op === ">" ? d > 0 : op === "<=" ? d <= 0 : d >= 0;
  };
}

/** A cell's number for criteria and numeric aggregation (dates already read as numbers). */
function cellNumber(v: Scalar): number | undefined {
  return typeof v === "number" ? v : undefined;
}

/** An equality criterion on a number also matches the number stored as text, as in Excel. */
function equalsNumber(v: Scalar, n: number): boolean {
  const x = typeof v === "number" ? v : typeof v === "string" && !isErr(v) ? textToNumber(v) : undefined;
  return x !== undefined && tidy(x) === tidy(n);
}

function maxOf(ns: number[]): number {
  let m = -Infinity;
  for (const x of ns) if (x > m) m = x;
  return m;
}
function minOf(ns: number[]): number {
  let m = Infinity;
  for (const x of ns) if (x < m) m = x;
  return m;
}

// ---------- functions ----------

/** Numbers among the arguments, Excel-style: references contribute numbers only; direct values are coerced. */
function numbers(ctx: Ctx, args: Node[]): number[] | ExcelError {
  const out: number[] = [];
  for (const a of args) {
    const v = evalNode(ctx, a);
    if (v !== null && typeof v === "object") {
      for (const x of flat(ctx, v)) {
        if (isErr(x)) return x;
        const n = cellNumber(x);
        if (n !== undefined) out.push(n);
      }
    } else {
      const n = toNumber(v);
      if (isErr(n)) return n;
      out.push(n);
    }
  }
  return out;
}

function arg(ctx: Ctx, args: Node[], i: number): Scalar {
  const a = args[i];
  return a ? scalar(ctx, evalNode(ctx, a)) : null;
}
function num(ctx: Ctx, args: Node[], i: number, fallback?: number): number | ExcelError {
  if (args[i] === undefined && fallback !== undefined) return fallback;
  return toNumber(arg(ctx, args, i));
}
function text(ctx: Ctx, args: Node[], i: number): string | ExcelError {
  return toText(arg(ctx, args, i));
}
function refArg(ctx: Ctx, args: Node[], i: number): Ref {
  const v = args[i] ? evalNode(ctx, args[i]!) : null;
  if (v === null || typeof v !== "object") throw new Unsupported("range expected");
  return v;
}

function roundTo(x: number, digits: number, mode: "half" | "up" | "down"): number {
  const f = 10 ** Math.trunc(digits);
  const y = tidy(Math.abs(x) * f);
  const r = mode === "half" ? Math.round(y) : mode === "up" ? Math.ceil(y) : Math.floor(y);
  return tidy((Math.sign(x) * r) / f);
}

function conditional(ctx: Ctx, args: Node[], sumIndex: number | null, pairsFrom: number): { values: Scalar[]; rows: number } | ExcelError {
  if (args.length < pairsFrom + 2 || (args.length - pairsFrom) % 2) throw new Unsupported("criteria");
  const refs: Ref[] = [];
  const tests: ((v: Scalar) => boolean)[] = [];
  for (let i = pairsFrom; i + 1 < args.length; i += 2) {
    refs.push(refArg(ctx, args, i));
    const c = arg(ctx, args, i + 1);
    if (isErr(c)) return c;
    tests.push(criterion(c));
  }
  if (sumIndex !== null) refs.push(refArg(ctx, args, sumIndex));
  const grids = aligned(ctx, refs);
  if (!grids) return ERR("#VALUE!");
  const target = sumIndex === null ? null : grids.pop()!;
  const pairs = grids.map((g, k) => ({ g, test: tests[k]! }));
  const { rows, cols } = pairs[0]!.g;
  const values: Scalar[] = [];
  for (let i = 0; i < rows; i++)
    for (let j = 0; j < cols; j++) if (pairs.every((p) => p.test(p.g.get(i, j)))) values.push(target ? target.get(i, j) : true);
  return { values, rows };
}

function numericOf(values: Scalar[]): number[] {
  const out: number[] = [];
  for (const v of values) {
    const n = cellNumber(v);
    if (n !== undefined) out.push(n);
  }
  return out;
}

function lookupMatch(ctx: Ctx, key: Scalar, list: Scalar[], mode: number): number {
  if (mode === 0) {
    if (typeof key === "string" && /[*?~]/.test(key)) {
      const re = wildcard(key);
      return list.findIndex((v) => typeof v === "string" && re.test(v));
    }
    return list.findIndex((v) => v !== null && compareValues(v, key) === 0 && typeof v === typeof key);
  }
  // Approximate (sorted ascending, mode 1): last value <= key. Descending (-1): last value >= key.
  let hit = -1;
  for (let i = 0; i < list.length; i++) {
    const v = list[i]!;
    if (v === null || typeof v !== typeof key) continue;
    const c = compareValues(v, key);
    if (mode > 0 ? c <= 0 : c >= 0) hit = i;
    else if (mode > 0) break;
  }
  spend(ctx, list.length);
  return hit;
}

function call(ctx: Ctx, name: string, args: Node[]): Val {
  const agg = (fn: (ns: number[]) => Scalar) => {
    const ns = numbers(ctx, args);
    return isErr(ns) ? ns : fn(ns);
  };
  switch (name) {
    case "SUM":
      return agg((ns) => ns.reduce((s, x) => s + x, 0));
    case "AVERAGE":
      return agg((ns) => (ns.length ? ns.reduce((s, x) => s + x, 0) / ns.length : ERR("#DIV/0!")));
    case "MIN":
      return agg((ns) => (ns.length ? minOf(ns) : 0));
    case "MAX":
      return agg((ns) => (ns.length ? maxOf(ns) : 0));
    case "PRODUCT":
      return agg((ns) => ns.reduce((s, x) => s * x, 1));
    case "MEDIAN":
      return agg((ns) => {
        if (!ns.length) return ERR("#NUM!");
        const s = [...ns].sort((a, b) => a - b);
        const m = s.length >> 1;
        return s.length % 2 ? s[m]! : (s[m - 1]! + s[m]!) / 2;
      });
    case "COUNT": {
      let n = 0;
      for (const a of args) {
        const v = evalNode(ctx, a);
        if (v !== null && typeof v === "object") {
          for (const x of flat(ctx, v)) if (cellNumber(x) !== undefined) n++;
        } else if (typeof v === "number" || typeof v === "boolean" || (typeof v === "string" && !isErr(v) && textToNumber(v) !== undefined)) n++;
      }
      return n;
    }
    case "COUNTA": {
      let n = 0;
      for (const a of args) for (const x of flat(ctx, evalNode(ctx, a))) if (x !== null) n++;
      return n;
    }
    case "COUNTBLANK": {
      let n = 0;
      for (const x of flat(ctx, refArg(ctx, args, 0))) if (x === null || x === "") n++;
      return n;
    }
    case "LARGE":
    case "SMALL": {
      if (args.length < 2) throw new Unsupported(name);
      const ns = numbers(ctx, [args[0]!]);
      if (isErr(ns)) return ns;
      const k = num(ctx, args, 1);
      if (isErr(k)) return k;
      const s = [...ns].sort((a, b) => (name === "LARGE" ? b - a : a - b));
      return k >= 1 && k <= s.length ? s[Math.ceil(k) - 1]! : ERR("#NUM!");
    }
    case "RANK":
    case "RANK.EQ": {
      if (args.length < 2) throw new Unsupported(name);
      const x = num(ctx, args, 0);
      if (isErr(x)) return x;
      const ns = numbers(ctx, [args[1]!]);
      if (isErr(ns)) return ns;
      const asc = args[2] ? toBool(arg(ctx, args, 2)) === true : false;
      if (!ns.some((n) => tidy(n) === tidy(x))) return ERR("#N/A");
      return 1 + ns.filter((n) => (asc ? n < x : n > x)).length;
    }
    case "ROUND":
    case "ROUNDUP":
    case "ROUNDDOWN": {
      const x = num(ctx, args, 0);
      if (isErr(x)) return x;
      const d = num(ctx, args, 1, 0);
      if (isErr(d)) return d;
      return roundTo(x, d, name === "ROUND" ? "half" : name === "ROUNDUP" ? "up" : "down");
    }
    case "TRUNC": {
      const x = num(ctx, args, 0);
      if (isErr(x)) return x;
      const d = num(ctx, args, 1, 0);
      return isErr(d) ? d : roundTo(x, d, "down");
    }
    case "INT": {
      const x = num(ctx, args, 0);
      return isErr(x) ? x : Math.floor(tidy(x));
    }
    case "ABS": {
      const x = num(ctx, args, 0);
      return isErr(x) ? x : Math.abs(x);
    }
    case "SQRT": {
      const x = num(ctx, args, 0);
      return isErr(x) ? x : x < 0 ? ERR("#NUM!") : Math.sqrt(x);
    }
    case "POWER": {
      const x = num(ctx, args, 0);
      if (isErr(x)) return x;
      const y = num(ctx, args, 1);
      return isErr(y) ? y : binary("^", x, y);
    }
    case "MOD": {
      const x = num(ctx, args, 0);
      if (isErr(x)) return x;
      const y = num(ctx, args, 1);
      if (isErr(y)) return y;
      return y === 0 ? ERR("#DIV/0!") : tidy(x - y * Math.floor(x / y));
    }
    case "SUMPRODUCT": {
      if (!args.length) throw new Unsupported("SUMPRODUCT");
      const grids = aligned(ctx, args.map((_, i) => refArg(ctx, args, i)));
      if (!grids) return ERR("#VALUE!");
      const { rows, cols } = grids[0]!;
      let total = 0;
      for (let i = 0; i < rows; i++)
        for (let j = 0; j < cols; j++) {
          let p = 1;
          for (const g of grids) {
            const v = g.get(i, j);
            if (isErr(v)) return v;
            p *= typeof v === "number" ? v : 0;
          }
          total += p;
        }
      return total;
    }

    case "IF": {
      const c = toBool(arg(ctx, args, 0));
      if (isErr(c)) return c;
      const branch = c ? args[1] : args[2];
      if (!branch) return c ? 0 : false;
      return evalNode(ctx, branch);
    }
    case "IFERROR":
    case "IFNA": {
      const v = arg(ctx, args, 0);
      const bad = name === "IFERROR" ? isErr(v) : v === "#N/A";
      return bad ? (args[1] ? evalNode(ctx, args[1]) : "") : v;
    }
    case "AND":
    case "OR": {
      const bs: boolean[] = [];
      for (const a of args) {
        const v = evalNode(ctx, a);
        for (const x of flat(ctx, v)) {
          if (x === null || (typeof x === "string" && v !== null && typeof v === "object")) continue;
          const b = toBool(x);
          if (isErr(b)) return b;
          bs.push(b);
        }
      }
      if (!bs.length) return ERR("#VALUE!");
      return name === "AND" ? bs.every(Boolean) : bs.some(Boolean);
    }
    case "NOT": {
      const b = toBool(arg(ctx, args, 0));
      return isErr(b) ? b : !b;
    }
    case "TRUE":
      return true;
    case "FALSE":
      return false;
    case "ISBLANK":
      return arg(ctx, args, 0) === null;
    case "ISNUMBER":
      return typeof arg(ctx, args, 0) === "number";
    case "ISTEXT": {
      const v = arg(ctx, args, 0);
      return typeof v === "string" && !isErr(v);
    }
    case "ISERROR":
      return isErr(arg(ctx, args, 0));
    case "ISNA":
      return arg(ctx, args, 0) === "#N/A";

    case "SUMIF":
    case "AVERAGEIF": {
      // SUMIF(range, criterion, [sum_range])
      if (args.length < 2) throw new Unsupported(name);
      const range = refArg(ctx, args, 0);
      const src = cells(ctx, range);
      const target = args[2] ? cells(ctx, resized(refArg(ctx, args, 2), range.r1 - range.r0 + 1, range.c1 - range.c0 + 1), src.rows) : src;
      const c = arg(ctx, args, 1);
      if (isErr(c)) return c;
      const test = criterion(c);
      const picked: Scalar[] = [];
      for (let i = 0; i < src.rows; i++) for (let j = 0; j < src.cols; j++) if (test(src.get(i, j))) picked.push(target.get(i, j));
      const ns = numericOf(picked);
      if (name === "SUMIF") return ns.reduce((s, x) => s + x, 0);
      return ns.length ? ns.reduce((s, x) => s + x, 0) / ns.length : ERR("#DIV/0!");
    }
    case "COUNTIF":
    case "COUNTIFS": {
      const r = conditional(ctx, args, null, 0);
      return isErr(r) ? r : r.values.length;
    }
    case "SUMIFS":
    case "AVERAGEIFS":
    case "MAXIFS":
    case "MINIFS": {
      const r = conditional(ctx, args, 0, 1);
      if (isErr(r)) return r;
      const ns = numericOf(r.values);
      if (name === "SUMIFS") return ns.reduce((s, x) => s + x, 0);
      if (name === "AVERAGEIFS") return ns.length ? ns.reduce((s, x) => s + x, 0) / ns.length : ERR("#DIV/0!");
      return ns.length ? (name === "MAXIFS" ? maxOf(ns) : minOf(ns)) : 0;
    }

    case "VLOOKUP":
    case "HLOOKUP": {
      const key = arg(ctx, args, 0);
      if (isErr(key)) return key;
      const g = cells(ctx, refArg(ctx, args, 1));
      const idx = num(ctx, args, 2);
      if (isErr(idx)) return idx;
      const approx = args[3] ? toBool(arg(ctx, args, 3)) : true;
      if (isErr(approx)) return approx;
      const v = name === "VLOOKUP";
      const n = Math.trunc(idx);
      if (n < 1 || n > (v ? g.cols : g.rows)) return ERR("#REF!");
      const list = Array.from({ length: v ? g.rows : g.cols }, (_, i) => (v ? g.get(i, 0) : g.get(0, i)));
      const hit = lookupMatch(ctx, key, list, approx ? 1 : 0);
      if (hit < 0) return ERR("#N/A");
      return v ? g.get(hit, n - 1) : g.get(n - 1, hit);
    }
    case "MATCH": {
      const key = arg(ctx, args, 0);
      if (isErr(key)) return key;
      const g = cells(ctx, refArg(ctx, args, 1));
      if (g.rows > 1 && g.cols > 1) return ERR("#N/A");
      const mode = num(ctx, args, 2, 1);
      if (isErr(mode)) return mode;
      const list = g.rows > 1 ? Array.from({ length: g.rows }, (_, i) => g.get(i, 0)) : Array.from({ length: g.cols }, (_, j) => g.get(0, j));
      const hit = lookupMatch(ctx, key, list, Math.sign(Math.trunc(mode)));
      return hit < 0 ? ERR("#N/A") : hit + 1;
    }
    case "INDEX": {
      const ref = refArg(ctx, args, 0);
      sheetOf(ctx, ref);
      // The shape as written, not the used area: INDEX(A2:A100, 3) is a column even when only A2 holds data.
      const height = ref.r1 - ref.r0 + 1;
      const width = ref.c1 - ref.c0 + 1;
      let r = num(ctx, args, 1, 0);
      if (isErr(r)) return r;
      let c = num(ctx, args, 2, 0);
      if (isErr(c)) return c;
      r = Math.trunc(r);
      c = Math.trunc(c);
      // One-row range: INDEX(B1:F1, 3) means the 3rd column.
      if (height === 1 && args[2] === undefined) [r, c] = [1, r];
      if (r === 0 && height === 1) r = 1;
      if (c === 0 && width === 1) c = 1;
      if (r < 1 || c < 1 || r > height || c > width) return ERR("#REF!");
      return { k: "ref", sheet: ref.sheet, r0: ref.r0 + r - 1, r1: ref.r0 + r - 1, c0: ref.c0 + c - 1, c1: ref.c0 + c - 1 };
    }

    case "LEN": {
      const s = text(ctx, args, 0);
      return isErr(s) ? s : [...s].length;
    }
    case "LEFT":
    case "RIGHT": {
      const s = text(ctx, args, 0);
      if (isErr(s)) return s;
      const n = num(ctx, args, 1, 1);
      if (isErr(n)) return n;
      if (n < 0) return ERR("#VALUE!");
      const chars = [...s];
      return name === "LEFT" ? chars.slice(0, Math.trunc(n)).join("") : chars.slice(Math.max(0, chars.length - Math.trunc(n))).join("");
    }
    case "MID": {
      const s = text(ctx, args, 0);
      if (isErr(s)) return s;
      const start = num(ctx, args, 1);
      if (isErr(start)) return start;
      const n = num(ctx, args, 2);
      if (isErr(n)) return n;
      if (start < 1 || n < 0) return ERR("#VALUE!");
      return [...s].slice(Math.trunc(start) - 1, Math.trunc(start) - 1 + Math.trunc(n)).join("");
    }
    case "TRIM": {
      const s = text(ctx, args, 0);
      return isErr(s) ? s : s.replace(/ +/g, " ").trim();
    }
    case "UPPER":
    case "LOWER": {
      const s = text(ctx, args, 0);
      return isErr(s) ? s : name === "UPPER" ? s.toUpperCase() : s.toLowerCase();
    }
    case "CONCATENATE":
    case "CONCAT": {
      let out = "";
      for (const a of args) {
        const v = evalNode(ctx, a);
        const parts = name === "CONCAT" ? flat(ctx, v) : [scalar(ctx, v)];
        for (const x of parts) {
          const s = toText(x);
          if (isErr(s)) return s;
          out += s;
        }
      }
      return out;
    }
    case "SUBSTITUTE": {
      const s = text(ctx, args, 0);
      if (isErr(s)) return s;
      const from = text(ctx, args, 1);
      if (isErr(from)) return from;
      const to = text(ctx, args, 2);
      if (isErr(to)) return to;
      if (!from) return s;
      if (args[3] === undefined) return s.split(from).join(to);
      const k = num(ctx, args, 3);
      if (isErr(k)) return k;
      if (k < 1) return ERR("#VALUE!");
      let idx = -1;
      for (let i = 0; i < Math.trunc(k); i++) {
        idx = s.indexOf(from, idx + 1);
        if (idx < 0) return s;
      }
      return s.slice(0, idx) + to + s.slice(idx + from.length);
    }
    case "FIND":
    case "SEARCH": {
      const needle = text(ctx, args, 0);
      if (isErr(needle)) return needle;
      const hay = text(ctx, args, 1);
      if (isErr(hay)) return hay;
      const start = num(ctx, args, 2, 1);
      if (isErr(start)) return start;
      if (start < 1 || start > hay.length + 1) return ERR("#VALUE!");
      // SEARCH's wildcards (* ? ~) aren't modelled.
      if (name === "SEARCH" && /[*?~]/.test(needle)) throw new Unsupported("SEARCH wildcards");
      const from = Math.trunc(start) - 1;
      const i = name === "FIND" ? hay.indexOf(needle, from) : hay.toLowerCase().indexOf(needle.toLowerCase(), from);
      return i < 0 ? ERR("#VALUE!") : i + 1;
    }
    case "VALUE": {
      const v = arg(ctx, args, 0);
      return typeof v === "string" && !isErr(v) ? (textToNumber(v) ?? ERR("#VALUE!")) : toNumber(v);
    }
    case "REPT": {
      const s = text(ctx, args, 0);
      if (isErr(s)) return s;
      const n = num(ctx, args, 1);
      // Excel's cell text limit is 32,767 characters.
      return isErr(n) ? n : n < 0 || s.length * Math.trunc(n) > 32_767 ? ERR("#VALUE!") : s.repeat(Math.trunc(n));
    }
    case "YEAR":
    case "MONTH":
    case "DAY": {
      const v = arg(ctx, args, 0);
      const n = typeof v === "string" && !isErr(v) ? dateSerial(v) : toNumber(v);
      if (n === undefined) return ERR("#VALUE!");
      if (isErr(n)) return n;
      const p = serialParts(n);
      return name === "YEAR" ? p.y : name === "MONTH" ? p.m : p.d;
    }
  }
  // TEXT, TODAY, DATE, XLOOKUP, … : not modelled (formats, volatility, dates as display values).
  throw new Unsupported(name);
}

/** Evaluate one formula (without "=") sitting at `sheet` row `row`. Throws Unsupported / OutOfBudget. */
export function evaluateFormula(formula: string, wb: Workbook, sheet: string, row: number, budget: { left: number }): Cell {
  const node = parseFormula(formula);
  const ctx: Ctx = { wb, sheet, row, budget };
  const v = scalar(ctx, evalNode(ctx, node));
  if (typeof v === "number") return Number.isFinite(v) ? tidy(v) : "#NUM!";
  // A formula pointing at an empty cell shows 0.
  return v === null ? 0 : v;
}

const refsCache = new Map<string, Ref[] | null>();

/**
 * The ranges a formula reads (sheet null: its own sheet), for finding the formulas an edit affects.
 * Null when the formula can't be parsed (it is never recalculated, so it has no dependencies to track).
 */
export function formulaRefs(formula: string): readonly Ref[] | null {
  let refs = refsCache.get(formula);
  if (refs !== undefined) return refs;
  try {
    const out: Ref[] = [];
    const walk = (n: Node) => {
      if (n.k === "ref") out.push(n);
      else if (n.k === "un") walk(n.a);
      else if (n.k === "bin") (walk(n.a), walk(n.b));
      else if (n.k === "fn") n.args.forEach(walk);
    };
    walk(parseFormula(formula));
    refs = out;
  } catch {
    refs = null;
  }
  if (refsCache.size > 50_000) refsCache.clear();
  refsCache.set(formula, refs);
  return refs;
}
