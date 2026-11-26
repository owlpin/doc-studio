import type { SheetSelection } from "./SheetPreview";

export function colLetter(i: number) {
  let n = i + 1;
  let s = "";
  while (n > 0) {
    const m = (n - 1) % 26;
    s = String.fromCharCode(65 + m) + s;
    n = Math.floor((n - 1) / 26);
  }
  return s;
}

/** "B5" or "B2:D20" (kept outside SheetPreview so the lazy grid chunk isn't pulled into the main bundle). */
export function rangeLabel(s: SheetSelection) {
  const a = `${colLetter(s.c0)}${s.r0 + 1}`;
  return s.r0 === s.r1 && s.c0 === s.c1 ? a : `${a}:${colLetter(s.c1)}${s.r1 + 1}`;
}
