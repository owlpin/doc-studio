/** Sequence alignment that stays useful when the plain LCS (diffSeq) is too large to run. */
import { diffSeq, diffTooLarge, type DiffStep } from "../formats/word/diff";

/** Below this many items a segment without anchors is left to diffSeq's own fallback. */
const MIN_ANCHORED = 64;

/**
 * Align `a` and `b`: diffSeq when it can, otherwise patience-style: items that occur exactly once
 * on each side and keep their relative order become fixed points, and the gaps between them are
 * aligned the same way. `approximate` is set when that fallback was needed.
 */
export function anchoredDiff(a: readonly string[], b: readonly string[]): { steps: DiffStep[]; approximate: boolean } {
  if (!diffTooLarge(a, b)) return { steps: diffSeq(a, b), approximate: false };
  const steps: DiffStep[] = [];
  align(a, b, 0, a.length, 0, b.length, steps);
  return { steps, approximate: true };
}

function align(a: readonly string[], b: readonly string[], a0: number, a1: number, b0: number, b1: number, out: DiffStep[]) {
  // Common prefix and suffix first: they are matches whatever the rest does.
  while (a0 < a1 && b0 < b1 && a[a0] === b[b0]) out.push({ op: "eq", a: a0++, b: b0++ });
  const tail: DiffStep[] = []; // collected back to front, appended reversed
  while (a0 < a1 && b0 < b1 && a[a1 - 1] === b[b1 - 1]) tail.push({ op: "eq", a: --a1, b: --b1 });

  const sa = a.slice(a0, a1);
  const sb = b.slice(b0, b1);
  const anchors = sa.length >= MIN_ANCHORED && sb.length >= MIN_ANCHORED && diffTooLarge(sa, sb) ? uniqueAnchors(sa, sb) : [];
  if (!anchors.length) {
    for (const s of diffSeq(sa, sb))
      out.push(s.op === "eq" ? { op: "eq", a: a0 + s.a, b: b0 + s.b } : s.op === "del" ? { op: "del", a: a0 + s.a } : { op: "ins", b: b0 + s.b });
  } else {
    let pa = a0;
    let pb = b0;
    for (const [i, j] of anchors) {
      align(a, b, pa, a0 + i, pb, b0 + j, out);
      out.push({ op: "eq", a: a0 + i, b: b0 + j });
      pa = a0 + i + 1;
      pb = b0 + j + 1;
    }
    align(a, b, pa, a1, pb, b1, out);
  }
  for (let i = tail.length - 1; i >= 0; i--) out.push(tail[i]!);
}

/** [index in a, index in b] of items unique on both sides, longest run in the same order (LIS). */
function uniqueAnchors(a: readonly string[], b: readonly string[]): [number, number][] {
  const count = new Map<string, number>();
  for (const x of a) count.set(x, (count.get(x) ?? 0) + 1);
  const inB = new Map<string, number>();
  const dupB = new Set<string>();
  b.forEach((x, j) => (inB.has(x) ? dupB.add(x) : inB.set(x, j)));
  const pairs: [number, number][] = [];
  a.forEach((x, i) => {
    if (count.get(x) === 1 && !dupB.has(x) && inB.has(x)) pairs.push([i, inB.get(x)!]);
  });
  // Longest increasing subsequence of the b indexes (pairs are already in a order).
  const tails: number[] = [];
  const prev = new Array<number>(pairs.length).fill(-1);
  pairs.forEach(([, j], k) => {
    let lo = 0;
    let hi = tails.length;
    while (lo < hi) {
      const mid = (lo + hi) >> 1;
      if (pairs[tails[mid]!]![1] < j) lo = mid + 1;
      else hi = mid;
    }
    if (lo > 0) prev[k] = tails[lo - 1]!;
    tails[lo] = k;
  });
  const out: [number, number][] = [];
  for (let k = tails.at(-1) ?? -1; k >= 0; k = prev[k]!) out.push(pairs[k]!);
  return out.reverse();
}
