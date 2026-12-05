/**
 * Array formulas (Ctrl+Shift+Enter ones, and the spilled formulas of Excel 365, which files store the
 * same way) are kept in the draft's formula text as Excel shows them, `{=SUM(A2:A4*B2:B4)}`, with the
 * size of a range of several cells: `{3x1=A2:A4*2}` (anchored at the formula's cell). So they move with
 * their rows like other formulas; the draft can't compute them (they keep the value the file had), and
 * they are written back as array formulas, not as plain ones Excel would evaluate differently.
 */
const ARRAY_RE = /^\{(?:(\d+)x(\d+))?=([\s\S]*)\}$/;

export type ArrayFormula = { f: string; rows: number; cols: number };

export function arrayFormula(f: string, rows = 1, cols = 1): string {
  return rows === 1 && cols === 1 ? `{=${f}}` : `{${rows}x${cols}=${f}}`;
}

export function parseArrayFormula(text: string): ArrayFormula | null {
  const m = ARRAY_RE.exec(text);
  if (!m) return null;
  return { f: m[3]!, rows: m[1] ? Math.max(1, Number(m[1])) : 1, cols: m[2] ? Math.max(1, Number(m[2])) : 1 };
}

/** A stored formula as the user sees it: `=A1+1`, or `{=…}` for an array formula. */
export function displayFormula(text: string): string {
  const a = parseArrayFormula(text);
  return a ? `{=${a.f}}` : `=${text}`;
}
