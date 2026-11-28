/** A1 helpers. Indices are 0-based. */

export function colLetter(index: number): string {
  let n = index + 1;
  let s = "";
  while (n > 0) {
    const m = (n - 1) % 26;
    s = String.fromCharCode(65 + m) + s;
    n = Math.floor((n - 1) / 26);
  }
  return s;
}

export function colIndex(letters: string): number {
  let n = 0;
  for (const ch of letters.toUpperCase()) n = n * 26 + (ch.charCodeAt(0) - 64);
  return n - 1;
}

export type CellRange = { r0: number; c0: number; r1: number; c1: number };

/** Parse "A1:D20", "B3", "A:D" (whole columns) or "2:10" (whole rows). */
export function parseRange(ref: string, maxRow: number, maxCol: number): CellRange {
  const parts = ref.trim().toUpperCase().split(":");
  if (parts.length > 2 || parts[0] === "") throw new Error(`无法解析范围：${ref}`);
  const ends = parts.map((p) => {
    const m = /^([A-Z]{0,3})(\d*)$/.exec(p);
    if (!m || (!m[1] && !m[2])) throw new Error(`无法解析范围：${ref}`);
    return { c: m[1] ? colIndex(m[1]) : undefined, r: m[2] ? Number(m[2]) - 1 : undefined };
  });
  for (const e of ends) {
    if (e.r !== undefined && (e.r < 0 || e.r >= MAX_ROWS)) throw new Error(`范围 ${ref} 的行号超出 1–${MAX_ROWS}`);
    if (e.c !== undefined && e.c >= MAX_COLS) throw new Error(`范围 ${ref} 的列超出 A–XFD`);
  }
  const a = ends[0]!;
  const b = ends[1] ?? a;
  const ra = a.r ?? 0;
  const rb = b.r ?? Math.max(maxRow, 1) - 1;
  const ca = a.c ?? 0;
  const cb = b.c ?? Math.max(maxCol, 1) - 1;
  // Like Excel, D20:A1 means A1:D20.
  return { r0: Math.min(ra, rb), c0: Math.min(ca, cb), r1: Math.max(ra, rb), c1: Math.max(ca, cb) };
}

/** Excel's sheet limits. */
export const MAX_ROWS = 1_048_576;
export const MAX_COLS = 16_384;

/** A1 text of a range ("B2" for one cell). */
export function rangeText(r: CellRange): string {
  const tl = `${colLetter(r.c0)}${r.r0 + 1}`;
  return r.r0 === r.r1 && r.c0 === r.c1 ? tl : `${tl}:${colLetter(r.c1)}${r.r1 + 1}`;
}

export function rangeRef(r: CellRange): string {
  return `${colLetter(r.c0)}${r.r0 + 1}:${colLetter(r.c1)}${r.r1 + 1}`;
}
