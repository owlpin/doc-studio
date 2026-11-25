/**
 * Tiny arithmetic expression language for computed columns:
 *   number literals, [列名] references, + - * /, parentheses, unary minus.
 * Evaluates per row (null if any operand isn't numeric) and converts to an
 * Excel formula template by mapping [列名] -> column letter + {row}.
 */

type Node =
  | { k: "num"; v: number }
  | { k: "col"; name: string }
  | { k: "neg"; a: Node }
  | { k: "bin"; op: "+" | "-" | "*" | "/"; a: Node; b: Node };

export type CompiledExpr = {
  columns: string[];
  evaluate: (get: (column: string) => unknown) => number | null;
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

  function evalNode(n: Node, get: (c: string) => unknown): number | null {
    switch (n.k) {
      case "num":
        return n.v;
      case "col": {
        const v = toNumber(get(n.name));
        return v;
      }
      case "neg": {
        const a = evalNode(n.a, get);
        return a === null ? null : -a;
      }
      case "bin": {
        const a = evalNode(n.a, get);
        const b = evalNode(n.b, get);
        if (a === null || b === null) return null;
        if (n.op === "+") return a + b;
        if (n.op === "-") return a - b;
        if (n.op === "*") return a * b;
        return b === 0 ? null : a / b;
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
      return v === null || !Number.isFinite(v) ? null : Math.round(v * 1e10) / 1e10;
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
