/** How far ahead to look for a matching partner when pairing removed items with added ones. */
const LOOKAHEAD = 3;

export type Paired<T> = { left: T; right: T } | { left: T; right?: undefined } | { left?: undefined; right: T };

/**
 * Turn a run of removed (`dels`) and added (`ins`) items into rows, pairing similar ones as
 * modifications. Both sides keep their order; unpaired items become one-sided rows.
 */
export function pairUp<T>(dels: T[], ins: T[], similar: (a: T, b: T) => boolean): Paired<T>[] {
  const out: Paired<T>[] = [];
  let i = 0;
  let j = 0;
  while (i < dels.length && j < ins.length) {
    if (similar(dels[i]!, ins[j]!)) {
      out.push({ left: dels[i++]!, right: ins[j++]! });
      continue;
    }
    let k = 1;
    while (k <= LOOKAHEAD && j + k < ins.length && !similar(dels[i]!, ins[j + k]!)) k++;
    if (k <= LOOKAHEAD && j + k < ins.length) {
      while (k--) out.push({ right: ins[j++]! });
      continue;
    }
    out.push({ left: dels[i++]! });
  }
  while (i < dels.length) out.push({ left: dels[i++]! });
  while (j < ins.length) out.push({ right: ins[j++]! });
  return out;
}
