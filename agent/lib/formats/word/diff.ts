/** Sequence diff (LCS) shared by the draft engine (mapping rewritten text onto runs) and the preview (inline highlights). */

export type DiffStep = { op: "eq"; a: number; b: number } | { op: "del"; a: number } | { op: "ins"; b: number };

/** Above this many cells the middle part is treated as replaced instead of aligned. */
const MAX_CELLS = 4_000_000;

/** Whether diffSeq would give up aligning the middle (left after the common prefix and suffix) as too large. */
export function diffTooLarge(a: readonly string[], b: readonly string[]): boolean {
  let pre = 0;
  while (pre < a.length && pre < b.length && a[pre] === b[pre]) pre++;
  let suf = 0;
  while (suf < a.length - pre && suf < b.length - pre && a[a.length - 1 - suf] === b[b.length - 1 - suf]) suf++;
  return (a.length - pre - suf) * (b.length - pre - suf) > MAX_CELLS;
}

export function diffSeq(a: readonly string[], b: readonly string[]): DiffStep[] {
  let pre = 0;
  while (pre < a.length && pre < b.length && a[pre] === b[pre]) pre++;
  let suf = 0;
  while (suf < a.length - pre && suf < b.length - pre && a[a.length - 1 - suf] === b[b.length - 1 - suf]) suf++;
  const out: DiffStep[] = [];
  for (let i = 0; i < pre; i++) out.push({ op: "eq", a: i, b: i });
  const a0 = pre;
  const b0 = pre;
  const n = a.length - pre - suf;
  const m = b.length - pre - suf;
  if (n && m && n * m <= MAX_CELLS) {
    // dp[i][j] = LCS length of a[a0+i..] and b[b0+j..]
    const w = m + 1;
    const dp = new Uint32Array((n + 1) * w);
    for (let i = n - 1; i >= 0; i--)
      for (let j = m - 1; j >= 0; j--)
        dp[i * w + j] = a[a0 + i] === b[b0 + j] ? dp[(i + 1) * w + j + 1]! + 1 : Math.max(dp[(i + 1) * w + j]!, dp[i * w + j + 1]!);
    let i = 0;
    let j = 0;
    while (i < n && j < m) {
      if (a[a0 + i] === b[b0 + j]) out.push({ op: "eq", a: a0 + i++, b: b0 + j++ });
      else if (dp[(i + 1) * w + j]! >= dp[i * w + j + 1]!) out.push({ op: "del", a: a0 + i++ });
      else out.push({ op: "ins", b: b0 + j++ });
    }
    while (i < n) out.push({ op: "del", a: a0 + i++ });
    while (j < m) out.push({ op: "ins", b: b0 + j++ });
  } else {
    for (let i = 0; i < n; i++) out.push({ op: "del", a: a0 + i });
    for (let j = 0; j < m; j++) out.push({ op: "ins", b: b0 + j });
  }
  for (let k = 0; k < suf; k++) out.push({ op: "eq", a: a.length - suf + k, b: b.length - suf + k });
  return out;
}

/** Tokens for a readable text diff: each CJK character, each latin word, each run of spaces or punctuation. */
export function tokenize(text: string): string[] {
  return text.match(/⟦[^⟧]*⟧|[A-Za-z0-9_'’]+|\s+|./gsu) ?? [];
}

export type TextChange = { op: "eq" | "del" | "ins"; text: string };

/** Word/character-level changes from `before` to `after`, adjacent pieces of the same kind merged. */
export function diffText(before: string, after: string): TextChange[] {
  const a = tokenize(before);
  const b = tokenize(after);
  const out: TextChange[] = [];
  for (const s of diffSeq(a, b)) {
    const text = s.op === "ins" ? b[s.b]! : a[s.a]!;
    const last = out.at(-1);
    if (last && last.op === s.op) last.text += text;
    else out.push({ op: s.op, text });
  }
  return out;
}
