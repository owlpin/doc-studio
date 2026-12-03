/**
 * Regular expressions the model writes run in the agent process, so a catastrophic-backtracking pattern
 * ((a+)+, (a|a)*, (.*a){20}…) would freeze it. Before compiling one, reject the classic super-linear
 * shapes (a repeated group that itself contains a quantifier of variable length or alternatives that can
 * match the same text, wildcards repeated side by side, backreferences), cap the pattern's length, and
 * cap the length of each text it is run against.
 *
 * As a second guard, V8 is asked to finish a match that backtracks too much with its linear-time engine
 * (boundBacktracking). It doesn't apply to every pattern (not with the i, u or v flags, some
 * lookarounds, large counted repetitions), so the check by shape stays the rule for all of them.
 */

export const MAX_REGEX_LENGTH = 500;
/** Longest single text (a paragraph, a cell) a model-written regex is run against. */
export const MAX_REGEX_INPUT = 50_000;

const TOO_COMPLEX =
  "正则过于复杂，可能导致卡死：请改用更简单的写法（避免嵌套重复如 (a+)+、(.*x){n}，避免可重叠的分支重复如 (a|a)+、(\\w|\\d)+，避免连续通配如 .*.*.*，不要用反向引用 \\1）";

type Group = {
  /** Holds a quantifier of variable length (?, *, +, {2,5}): repeating the group can split a text many ways. */
  variable: boolean;
  /** Holds an unbounded quantifier (*, +, {2,}). */
  unbounded: boolean;
  /** Largest bounded count inside ({2,5} -> 5). */
  maxCount: number;
  alternatives: string[];
  current: string;
};

const newGroup = (): Group => ({ variable: false, unbounded: false, maxCount: 0, alternatives: [], current: "" });

/** A bounded group repeated at most this many times may hold bounded quantifiers ((\d{1,3}\.){3}): few ways to split. */
const SMALL_REPEAT = 3;
const SMALL_COUNT = 100;
/** Wildcards repeated side by side (.*.*.*): each one multiplies the work by the text's length. */
const MAX_WILD_RUN = 2;

/** Why `pattern` is unsafe to run, or undefined when it looks fine. */
export function regexProblem(pattern: string): string | undefined {
  if (pattern.length > MAX_REGEX_LENGTH) return `正则过长（超过 ${MAX_REGEX_LENGTH} 个字符），请改用更短更简单的写法`;
  const stack: Group[] = [newGroup()];
  const top = () => stack[stack.length - 1]!;
  // What the next quantifier applies to: a closed group (its inner info) or a single atom
  // (`wide`: one that matches many characters: ., a class, \w).
  let last: { group?: Group; wide?: boolean } | undefined;
  // Unbounded quantifiers on wide atoms in a row, nothing between them.
  let wildRun = 0;
  let unquantified = false;
  const atom = (text: string, wide: boolean) => {
    if (unquantified) wildRun = 0;
    unquantified = true;
    top().current += text;
    last = { wide };
  };
  let i = 0;
  while (i < pattern.length) {
    const ch = pattern[i]!;
    if (ch === "\\") {
      const next = pattern[i + 1] ?? "";
      if (/[1-9]/.test(next) || (next === "k" && pattern[i + 2] === "<")) return TOO_COMPLEX;
      atom(pattern.slice(i, i + 2), /[dDwWsS]/.test(next));
      i += 2;
      continue;
    }
    if (ch === "[") {
      // Skip a character class (escapes inside are skipped). In JavaScript `]` right after `[` or `[^`
      // closes it: `[^]` is any character, not the start of a class holding `]`.
      let j = i + 1;
      while (j < pattern.length && pattern[j] !== "]") j += pattern[j] === "\\" ? 2 : 1;
      atom(pattern.slice(i, j + 1), true);
      i = j + 1;
      continue;
    }
    if (ch === "(") {
      stack.push(newGroup());
      i++;
      // (?: (?= (?! (?<= (?<! (?<name>: the "?" is not a quantifier.
      if (pattern[i] === "?") {
        i++;
        if (pattern[i] === "<" && pattern[i + 1] !== "=" && pattern[i + 1] !== "!") {
          const end = pattern.indexOf(">", i);
          i = end < 0 ? pattern.length : end + 1;
        } else i++;
      }
      last = undefined;
      wildRun = 0;
      unquantified = false;
      continue;
    }
    if (ch === ")") {
      if (stack.length === 1) {
        atom(ch, false);
        i++;
        continue;
      }
      const g = stack.pop()!;
      g.alternatives.push(g.current);
      const parent = top();
      parent.variable ||= g.variable;
      parent.unbounded ||= g.unbounded;
      parent.maxCount = Math.max(parent.maxCount, g.maxCount);
      parent.current += `(${g.alternatives.join("|")})`;
      last = { group: g };
      wildRun = 0;
      unquantified = true;
      i++;
      continue;
    }
    if (ch === "|") {
      top().alternatives.push(top().current);
      top().current = "";
      last = undefined;
      wildRun = 0;
      unquantified = false;
      i++;
      continue;
    }
    const q = readQuantifier(pattern, i);
    if (q) {
      const unbounded = q.max === Infinity;
      const g = last?.group;
      if (g && q.max > 1) {
        if (ambiguous(g.alternatives)) return TOO_COMPLEX;
        // A few repeats of a group with small bounded counts can't split a text many ways.
        const small = !unbounded && q.max <= SMALL_REPEAT && !g.unbounded && g.maxCount <= SMALL_COUNT;
        if (g.variable && !small) return TOO_COMPLEX;
      }
      wildRun = unbounded && last?.wide ? wildRun + 1 : 0;
      if (wildRun > MAX_WILD_RUN) return TOO_COMPLEX;
      unquantified = false;
      const t = top();
      t.variable ||= q.min !== q.max;
      t.unbounded ||= unbounded;
      if (!unbounded) t.maxCount = Math.max(t.maxCount, q.max);
      t.current += pattern.slice(i, q.end);
      last = undefined;
      i = q.end;
      // A lazy / possessive marker right after a quantifier is not a new quantifier.
      if (pattern[i] === "?" || pattern[i] === "+") i++;
      continue;
    }
    atom(ch, ch === ".");
    i++;
  }
  return undefined;
}

/** A quantifier at `i`: where it ends and how many times it repeats its atom. */
function readQuantifier(p: string, i: number): { end: number; min: number; max: number } | undefined {
  const ch = p[i];
  if (ch === "*") return { end: i + 1, min: 0, max: Infinity };
  if (ch === "+") return { end: i + 1, min: 1, max: Infinity };
  if (ch === "?") return { end: i + 1, min: 0, max: 1 };
  if (ch === "{") {
    const m = /^\{(\d+)(,(\d*))?\}/.exec(p.slice(i));
    if (!m) return undefined;
    const min = Number(m[1]);
    const max = m[2] === undefined ? min : m[3] === "" ? Infinity : Number(m[3]);
    return { end: i + m[0].length, min, max };
  }
  return undefined;
}

/** Characters alternatives are tried on to see whether two of them can start the same way. */
const SAMPLE = [...Array.from({ length: 0x250 }, (_, n) => String.fromCharCode(n)), ..."中文、，。；：？！（）《》“”　\u2028\uff11\uff21"];
const LITERAL = /^[^\\[\](){}.*+?^$|]+$/;

/** The characters of SAMPLE the first atom of `alt` matches (case ignored, as most searches are); null when it isn't one plain atom. */
function firstChars(alt: string): Set<string> | null {
  const m = /^(?:\\[\s\S]|\[(?:\\[\s\S]|[^\]\\])*\]|[^\\[\](){}.*+?^$|])/.exec(alt);
  if (!m) return null;
  try {
    const re = new RegExp(`^(?:${m[0]})$`, "i");
    return new Set(SAMPLE.filter((c) => re.test(c)));
  } catch {
    return null;
  }
}

/** Alternatives that can match the same text, so a repeated group can split it many ways. */
function ambiguous(alts: string[]): boolean {
  if (alts.length < 2) return false;
  const firsts = alts.map((x) => (LITERAL.test(x) ? undefined : firstChars(x)));
  for (let a = 0; a < alts.length; a++) {
    const x = alts[a]!;
    if (x === "" || x.startsWith(".")) return true;
    for (let b = a + 1; b < alts.length; b++) {
      const y = alts[b]!;
      const xl = x.toLowerCase();
      const yl = y.toLowerCase();
      if (xl === yl || xl.startsWith(yl) || yl.startsWith(xl)) return true;
      // Two plain words differ somewhere (neither starts the other); anything else by its first atom:
      // (\w|\d), ([a-z]|[a-m]), (\s| ) overlap, (\d|,) doesn't.
      const fa = firsts[a];
      const fb = firsts[b];
      if (fa === undefined && fb === undefined) continue;
      const ca = fa === undefined ? new Set([x[0]!.toLowerCase(), x[0]!.toUpperCase()]) : fa;
      const cb = fb === undefined ? new Set([y[0]!.toLowerCase(), y[0]!.toUpperCase()]) : fb;
      if (!ca || !cb) return true;
      for (const c of ca) if (cb.has(c)) return true;
    }
  }
  return false;
}

/**
 * Ask V8 to finish a match that backtracks too much with its linear-time engine (Node / Electron). An
 * extra guard where it applies; harmless where the flag doesn't exist.
 */
let bounded = false;
function boundBacktracking() {
  if (bounded) return;
  bounded = true;
  try {
    const proc = (globalThis as { process?: { getBuiltinModule?: (id: string) => { setFlagsFromString(flags: string): void } | undefined } }).process;
    proc?.getBuiltinModule?.("node:v8")?.setFlagsFromString("--enable-experimental-regexp-engine-on-excessive-backtracks");
  } catch {
    // Another runtime: the check by shape is the guard.
  }
}

/** Compile a model-written pattern, throwing a message the model can act on when it is unsafe or invalid. */
export function compileSafeRegex(pattern: string, flags = ""): RegExp {
  const problem = regexProblem(pattern);
  if (problem) throw new Error(problem);
  boundBacktracking();
  try {
    return new RegExp(pattern, flags);
  } catch (e) {
    throw new Error(`正则表达式无效：${(e as Error).message}`);
  }
}

/** Refuse to run a model-written regex over a text too long to bound its run time. */
export function assertRegexInput(text: string): void {
  if (text.length > MAX_REGEX_INPUT)
    throw new Error(`有一段文字超过 ${MAX_REGEX_INPUT} 个字符，无法用正则查找：请关闭正则（regex=false）改用普通文本查找`);
}
