/** Side-by-side alignment of two sheets: display rows/columns, each mapped to a row/column on either side (or none). */
import type { Cell } from "../formats/excel/read";
import { diffSeq, diffTooLarge } from "../formats/word/diff";
import type { SheetState } from "../drafts/engine";
import { pairUp } from "./pair";

/** The parts of a sheet the alignment reads. */
export type AlignInput = Pick<SheetState, "rows" | "colCount" | "formulas"> & Partial<Pick<SheetState, "rowOrigin" | "colOrigin">>;

export type SheetAlign = {
  /** Per display row: the row on the left / right (-1 = none on that side). */
  leftRows: number[];
  rightRows: number[];
  /** Per display column: the column on the left / right (-1 = none on that side). */
  leftCols: number[];
  rightCols: number[];
  /** [display row, display col] of cells present on both sides with different content (capped). */
  changed: [number, number][];
  changedCount: number;
  /** [first, last] display rows of each run of consecutive changed rows. */
  hunks: [number, number][];
  stats: { changed: number; addedRows: number; removedRows: number; addedCols: number; removedCols: number };
  /** Too large to align by content: rows were matched by position. */
  approximate: boolean;
};

const MAX_CHANGED = 50_000;
const MIN_SIMILARITY = 0.5;

/** A one-sided sheet (added or removed): every row and column on one side only. */
export function alignOneSided(s: AlignInput, side: "left" | "right"): SheetAlign {
  const rows = s.rows.map((_, i) => i);
  const cols = Array.from({ length: s.colCount }, (_, i) => i);
  const none = (n: number) => new Array<number>(n).fill(-1);
  const left = side === "left";
  return finish(
    left ? rows : none(rows.length),
    left ? none(rows.length) : rows,
    left ? cols : none(cols.length),
    left ? none(cols.length) : cols,
    left ? s : undefined,
    left ? undefined : s,
    false,
  );
}

/**
 * Same base file (a draft against its starting point): `after`'s origins index into `before`.
 * Each row/column is shown next to the one it came from; removed ones sit where they used to be.
 */
export function alignByOrigin(before: AlignInput, after: AlignInput): SheetAlign {
  const [leftRows, rightRows] = mergeByOrigin(after.rowOrigin ?? after.rows.map((_, i) => i), before.rows.length);
  const [leftCols, rightCols] = mergeByOrigin(after.colOrigin ?? Array.from({ length: after.colCount }, (_, i) => i), before.colCount);
  return finish(leftRows, rightRows, leftCols, rightCols, before, after, false);
}

/** Different files (two saved versions): match columns by header, then rows by content. */
export function alignByContent(before: AlignInput, after: AlignInput): SheetAlign {
  const [leftCols, rightCols] = alignColumns(before, after);
  const shared: [number, number][] = [];
  leftCols.forEach((l, i) => l >= 0 && rightCols[i]! >= 0 && shared.push([l, rightCols[i]!]));
  const keyL = before.rows.map((row) => JSON.stringify(shared.map(([l]) => row[l] ?? null)));
  const keyR = after.rows.map((row) => JSON.stringify(shared.map(([, r]) => row[r] ?? null)));

  const leftRows: number[] = [];
  const rightRows: number[] = [];
  // Too large to align by content (diffSeq would replace the whole middle): match rows by number.
  const approximate = diffTooLarge(keyL, keyR);
  if (approximate) {
    for (let i = 0; i < Math.max(keyL.length, keyR.length); i++) {
      leftRows.push(i < keyL.length ? i : -1);
      rightRows.push(i < keyR.length ? i : -1);
    }
  } else {
    const similar = (l: number, r: number) => {
      if (!shared.length) return true;
      let same = 0;
      for (const [cl, cr] of shared) if ((before.rows[l]![cl] ?? null) === (after.rows[r]![cr] ?? null)) same++;
      return same / shared.length >= MIN_SIMILARITY;
    };
    let dels: number[] = [];
    let ins: number[] = [];
    const flush = () => {
      for (const p of pairUp(dels, ins, similar)) {
        leftRows.push(p.left ?? -1);
        rightRows.push(p.right ?? -1);
      }
      dels = [];
      ins = [];
    };
    for (const s of diffSeq(keyL, keyR)) {
      if (s.op === "eq") {
        flush();
        leftRows.push(s.a);
        rightRows.push(s.b);
      } else if (s.op === "del") dels.push(s.a);
      else ins.push(s.b);
    }
    flush();
  }
  return finish(leftRows, rightRows, leftCols, rightCols, before, after, approximate);
}

const isText = (v: Cell) => typeof v === "string" && v.trim() !== "";

/** Columns by header text when both first rows look like headers, otherwise by position. */
function alignColumns(before: AlignInput, after: AlignInput): [number[], number[]] {
  const hl = Array.from({ length: before.colCount }, (_, c) => before.rows[0]?.[c] ?? null);
  const hr = Array.from({ length: after.colCount }, (_, c) => after.rows[0]?.[c] ?? null);
  const headerish = (h: Cell[]) => h.length > 0 && h.filter(isText).length >= h.length / 2;
  const left: number[] = [];
  const right: number[] = [];
  if (headerish(hl) && headerish(hr)) {
    const key = (v: Cell) => String(v ?? "").trim();
    let dels: number[] = [];
    let ins: number[] = [];
    const flush = () => {
      // Columns removed and added at the same place are taken as renamed.
      for (let k = 0; k < Math.max(dels.length, ins.length); k++) {
        left.push(dels[k] ?? -1);
        right.push(ins[k] ?? -1);
      }
      dels = [];
      ins = [];
    };
    for (const s of diffSeq(hl.map(key), hr.map(key))) {
      if (s.op === "eq") {
        flush();
        left.push(s.a);
        right.push(s.b);
      } else if (s.op === "del") dels.push(s.a);
      else ins.push(s.b);
    }
    flush();
  } else {
    for (let c = 0; c < Math.max(before.colCount, after.colCount); c++) {
      left.push(c < before.colCount ? c : -1);
      right.push(c < after.colCount ? c : -1);
    }
  }
  return [left, right];
}

/**
 * Display order for items of `after` that each came from an item of `before` (origin, or null
 * when inserted): `after`'s order, with every unused `before` item placed just before the
 * `after` item holding the previous surviving origin.
 */
export function mergeByOrigin(origin: (number | null)[], beforeCount: number): [number[], number[]] {
  const valid = (o: number | null | undefined): o is number => o !== null && o !== undefined && o >= 0 && o < beforeCount;
  const used = new Uint8Array(beforeCount);
  const posOf = new Map<number, number>();
  origin.forEach((o, i) => {
    if (valid(o) && !used[o]) {
      used[o] = 1;
      posOf.set(o, i);
    }
  });
  const kept = [...posOf.keys()].sort((a, b) => a - b);
  const before = new Map<number, number[]>();
  for (let k = 0; k < beforeCount; k++) {
    if (used[k]) continue;
    let lo = 0;
    let hi = kept.length;
    while (lo < hi) {
      const mid = (lo + hi) >> 1;
      if (kept[mid]! < k) lo = mid + 1;
      else hi = mid;
    }
    // Right after the item holding the previous surviving origin (so a removal shows before an insertion there).
    const at = lo > 0 ? posOf.get(kept[lo - 1]!)! + 1 : 0;
    // Append in place: a block of removed rows shares one position (copying would be quadratic).
    let list = before.get(at);
    if (!list) before.set(at, (list = []));
    list.push(k);
  }
  const left: number[] = [];
  const right: number[] = [];
  for (let i = 0; i <= origin.length; i++) {
    for (const k of before.get(i) ?? []) {
      left.push(k);
      right.push(-1);
    }
    if (i === origin.length) break;
    const o = origin[i];
    left.push(valid(o) && posOf.get(o) === i ? o : -1);
    right.push(i);
  }
  return [left, right];
}

function finish(
  leftRows: number[],
  rightRows: number[],
  leftCols: number[],
  rightCols: number[],
  before: AlignInput | undefined,
  after: AlignInput | undefined,
  approximate: boolean,
): SheetAlign {
  const changed: [number, number][] = [];
  let changedCount = 0;
  const rowChanged = new Uint8Array(leftRows.length);
  const blank = (row: Cell[] | undefined) => !row || row.every((v) => v === null || v === "");
  const stats = { changed: 0, addedRows: 0, removedRows: 0, addedCols: 0, removedCols: 0 };
  leftCols.forEach((l, i) => {
    if (l < 0) stats.addedCols++;
    else if (rightCols[i]! < 0) stats.removedCols++;
  });
  for (let y = 0; y < leftRows.length; y++) {
    const l = leftRows[y]!;
    const r = rightRows[y]!;
    if (l < 0 || r < 0) {
      // Blank rows coming or going aren't worth counting or stopping at.
      const row = l < 0 ? after?.rows[r] : before?.rows[l];
      const formulas = l < 0 ? after?.formulas[r] : before?.formulas[l];
      if (blank(row) && !(formulas && Object.keys(formulas).length)) continue;
      stats[l < 0 ? "addedRows" : "removedRows"]++;
      rowChanged[y] = 1;
      continue;
    }
    const a = before!.rows[l]!;
    const b = after!.rows[r]!;
    const fa = before!.formulas[l];
    const fb = after!.formulas[r];
    for (let x = 0; x < leftCols.length; x++) {
      const cl = leftCols[x]!;
      const cr = rightCols[x]!;
      if (cl < 0 || cr < 0) {
        // A column on one side only: rows with content there are changes to stop at (not counted as cells).
        const v = cl < 0 ? b[cr] : a[cl];
        if ((v !== null && v !== undefined && v !== "") || (cl < 0 ? fb?.[cr] : fa?.[cl])) rowChanged[y] = 1;
        continue;
      }
      // A formula whose text shifted but whose value is the same is not a change (as in diffSheet).
      if ((a[cl] ?? null) !== (b[cr] ?? null) || Boolean(fa?.[cl]) !== Boolean(fb?.[cr])) {
        if (changed.length < MAX_CHANGED) changed.push([y, x]);
        changedCount++;
        rowChanged[y] = 1;
      }
    }
  }
  stats.changed = changedCount;
  const hunks: [number, number][] = [];
  rowChanged.forEach((v, y) => {
    if (!v) return;
    const last = hunks.at(-1);
    if (last && last[1] === y - 1) last[1] = y;
    else hunks.push([y, y]);
  });
  return { leftRows, rightRows, leftCols, rightCols, changed, changedCount, hunks, stats, approximate };
}
