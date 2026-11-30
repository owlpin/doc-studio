/**
 * Regular expressions the model writes run in the agent process, so a catastrophic-backtracking pattern
 * ((a+)+, (a|a)*, (.*a){20}…) would freeze it. Before compiling one, reject the classic super-linear
 * shapes (a quantified group that itself contains a quantifier or ambiguous alternation, backreferences),
 * cap the pattern's length, and cap the length of each text it is run against.
 */

export const MAX_REGEX_LENGTH = 500;
/** Longest single text (a paragraph, a cell) a model-written regex is run against. */
export const MAX_REGEX_INPUT = 50_000;

const TOO_COMPLEX = "正则过于复杂，可能导致卡死：请改用更简单的写法（避免嵌套重复如 (a+)+、(.*x){n}，避免可重叠的分支重复如 (a|a)+，不要用反向引用 \\1）";

type Group = { hasQuantifier: boolean; alternatives: string[]; current: string };

/** Why `pattern` is unsafe to run, or undefined when it looks fine. */
export function regexProblem(pattern: string): string | undefined {
  if (pattern.length > MAX_REGEX_LENGTH) return `正则过长（超过 ${MAX_REGEX_LENGTH} 个字符），请改用更短更简单的写法`;
  const stack: Group[] = [{ hasQuantifier: false, alternatives: [], current: "" }];
  const top = () => stack[stack.length - 1]!;
  // What the next quantifier applies to: a closed group (its inner info) or a single atom.
  let last: { group?: Group } | undefined;
  let i = 0;
  while (i < pattern.length) {
    const ch = pattern[i]!;
    if (ch === "\\") {
      const next = pattern[i + 1] ?? "";
      if (/[1-9]/.test(next) || (next === "k" && pattern[i + 2] === "<")) return TOO_COMPLEX;
      top().current += pattern.slice(i, i + 2);
      last = {};
      i += 2;
      continue;
    }
    if (ch === "[") {
      // Skip a character class: ] right after [ or [^ is literal; escapes inside are skipped.
      let j = i + 1;
      if (pattern[j] === "^") j++;
      if (pattern[j] === "]") j++;
      while (j < pattern.length && pattern[j] !== "]") j += pattern[j] === "\\" ? 2 : 1;
      top().current += pattern.slice(i, j + 1);
      last = {};
      i = j + 1;
      continue;
    }
    if (ch === "(") {
      stack.push({ hasQuantifier: false, alternatives: [], current: "" });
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
      continue;
    }
    if (ch === ")") {
      if (stack.length === 1) {
        top().current += ch;
        last = {};
        i++;
        continue;
      }
      const g = stack.pop()!;
      g.alternatives.push(g.current);
      const parent = top();
      if (g.hasQuantifier) parent.hasQuantifier = true;
      parent.current += `(${g.alternatives.join("|")})`;
      last = { group: g };
      i++;
      continue;
    }
    if (ch === "|") {
      top().alternatives.push(top().current);
      top().current = "";
      last = undefined;
      i++;
      continue;
    }
    const q = readQuantifier(pattern, i);
    if (q) {
      top().hasQuantifier = true;
      top().current += pattern.slice(i, q.end);
      if (last?.group && q.repeats && (last.group.hasQuantifier || ambiguous(last.group.alternatives))) return TOO_COMPLEX;
      last = undefined;
      i = q.end;
      // A lazy / possessive marker right after a quantifier is not a new quantifier.
      if (pattern[i] === "?" || pattern[i] === "+") i++;
      continue;
    }
    top().current += ch;
    last = {};
    i++;
  }
  return undefined;
}

/** A quantifier at `i`: where it ends and whether it can repeat its atom more than once. */
function readQuantifier(p: string, i: number): { end: number; repeats: boolean } | undefined {
  const ch = p[i];
  if (ch === "*" || ch === "+") return { end: i + 1, repeats: true };
  if (ch === "?") return { end: i + 1, repeats: false };
  if (ch === "{") {
    const m = /^\{(\d+)(,(\d*))?\}/.exec(p.slice(i));
    if (!m) return undefined;
    const min = Number(m[1]);
    const max = m[2] === undefined ? min : m[3] === "" ? Infinity : Number(m[3]);
    return { end: i + m[0].length, repeats: max > 1 };
  }
  return undefined;
}

/** Alternatives that can match the same text, so a repeated group can split it many ways. */
function ambiguous(alts: string[]): boolean {
  if (alts.length < 2) return false;
  for (let a = 0; a < alts.length; a++) {
    const x = alts[a]!;
    if (x === "" || x.startsWith(".")) return true;
    for (let b = a + 1; b < alts.length; b++) {
      const y = alts[b]!;
      if (x === y || x.startsWith(y) || y.startsWith(x)) return true;
    }
  }
  return false;
}

/** Compile a model-written pattern, throwing a message the model can act on when it is unsafe or invalid. */
export function compileSafeRegex(pattern: string, flags = ""): RegExp {
  const problem = regexProblem(pattern);
  if (problem) throw new Error(problem);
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
