/**
 * Formula text is written into the file verbatim, but Excel stores functions added after 2007
 * with an `_xlfn.` prefix (its UI hides it). Written bare, they show #NAME? when the file opens.
 * Dynamic-array functions additionally need spill metadata we don't write, so we refuse them.
 */

const FUTURE_FUNCTIONS = [
  "AGGREGATE", "CEILING.MATH", "CONCAT", "DAYS", "FLOOR.MATH", "IFNA", "IFS", "ISOWEEKNUM",
  "MAXIFS", "MINIFS", "MODE.SNGL", "NETWORKDAYS.INTL", "NORM.DIST", "NORM.INV", "NORM.S.DIST",
  "PERCENTILE.EXC", "PERCENTILE.INC", "QUARTILE.EXC", "QUARTILE.INC", "RANK.AVG", "RANK.EQ",
  "STDEV.P", "STDEV.S", "SWITCH", "TEXTJOIN", "VAR.P", "VAR.S", "WORKDAY.INTL", "XLOOKUP", "XMATCH",
];

const DYNAMIC_ARRAY_FUNCTIONS = ["FILTER", "SORT", "SORTBY", "UNIQUE", "SEQUENCE", "RANDARRAY", "LET", "LAMBDA"];

const fnPattern = (names: string[]) =>
  new RegExp(`(?<![\\w.])(${names.map((n) => n.replace(".", "\\.")).join("|")})(?=\\s*\\()`, "gi");
const FUTURE_RE = fnPattern(FUTURE_FUNCTIONS);
const DYNAMIC_RE = fnPattern(DYNAMIC_ARRAY_FUNCTIONS);

/** Apply `fn` to the parts of a formula outside "string literals" and 'quoted sheet names'. */
function outsideQuotes(formula: string, fn: (code: string) => string): string {
  return formula
    .split(/("(?:[^"]|"")*"|'(?:[^']|'')*')/)
    .map((part, i) => (i % 2 ? part : fn(part)))
    .join("");
}

/** Adds the `_xlfn.` prefix to post-2007 functions (idempotent). `formula` has no leading "=". */
export function withFuturePrefixes(formula: string): string {
  return outsideQuotes(formula, (code) => code.replace(FUTURE_RE, (name) => `_xlfn.${name.toUpperCase()}`));
}

/** Dynamic-array functions used in the formula, e.g. ["FILTER"]. */
export function dynamicArrayFunctions(formula: string): string[] {
  const found = new Set<string>();
  outsideQuotes(formula, (code) => {
    for (const m of code.matchAll(DYNAMIC_RE)) found.add(m[1]!.toUpperCase());
    return code;
  });
  return [...found];
}
