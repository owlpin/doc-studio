/** Side-by-side alignment of two Word block lists: one row per displayed pair, VSCode-diff style. */
import { blockText, isInline, isText, type Block, type Marks, type Para } from "../formats/word/model";
import { diffSeq, diffText, diffTooLarge, type DiffStep } from "../formats/word/diff";
import { anchoredDiff } from "./anchored";
import { pairUp } from "./pair";

export type WordRow =
  | { kind: "eq"; left: Block; right: Block }
  | { kind: "changed"; left: Block; right: Block; textChanged: boolean }
  | { kind: "deleted"; left: Block }
  | { kind: "inserted"; right: Block }
  /** Draft only: a block moved elsewhere (shown at its old place on the left, its new place on the right). */
  | { kind: "moved-from"; left: Block }
  | { kind: "moved-to"; right: Block };

export type WordAlign = {
  rows: WordRow[];
  /** [first, last] row indexes of each run of consecutive changes. */
  hunks: [number, number][];
  stats: { rewritten: number; formatted: number; inserted: number; deleted: number; moved: number };
  /** Too long to align exactly: aligned on paragraphs that occur once on each side. */
  approximate?: boolean;
};

/** Pairs below this similarity are shown as a deletion plus an insertion rather than a rewrite. */
const MIN_SIMILARITY = 0.5;

const visible = (b: Block) => !(b.type === "opaque" && b.hidden);

/** The block's content without its position-derived identity. */
function contentKey(b: Block): string {
  return JSON.stringify(b, (k, v) => (k === "id" || k === "o" ? undefined : v));
}

const MARK_KEYS: (keyof Marks)[] = ["bold", "italic", "underline", "strike", "color", "highlight", "size", "font"];
const marksKey = (m: Marks) => MARK_KEYS.map((k) => m[k] ?? "").join("|");

/** What a paragraph shows: role, list, alignment, text by formatting, inline objects (no raw XML, bookmarks or proofing marks). */
function visiblePara(p: Para): unknown[] {
  const runs: [string, string][] = [];
  for (const r of p.runs) {
    // Word splits runs freely (spell check, revision ids): adjacent text with the same look is one piece.
    const piece: [string, string] | null = isText(r) ? [r.t, marksKey(r.m)] : isInline(r) ? [`⟦${r.kind}:${r.img ?? ""}:${r.text ?? ""}⟧`, "obj"] : null;
    if (!piece || !piece[0]) continue;
    const last = runs.at(-1);
    if (last && last[1] === piece[1] && piece[1] !== "obj") last[0] += piece[0];
    else runs.push(piece);
  }
  return [p.role, p.list ? `${p.list.ordered ? "o" : "u"}${p.list.level}` : "", p.align ?? "", runs];
}

/**
 * Key for comparing blocks of different files. Raw XML is left out: Word rewrites it (run
 * splits, proofing marks, bookmarks, property order) without any visible change on resave.
 */
export function visibleKey(b: Block): string {
  if (b.type === "p") return JSON.stringify(["p", visiblePara(b)]);
  if (b.type === "opaque") return JSON.stringify(["o", b.label, b.text]);
  return JSON.stringify(["t", b.rows.map((r) => r.cells.map((c) => c.paras.map(visiblePara)))]);
}

export function similarity(a: Block, b: Block): number {
  if (a.type !== b.type) return 0;
  const ta = blockText(a);
  const tb = blockText(b);
  if (!ta && !tb) return 1;
  let same = 0;
  for (const part of diffText(ta, tb)) if (part.op === "eq") same += part.text.length;
  return (2 * same) / (ta.length + tb.length);
}

function finish(rows: WordRow[]): WordAlign {
  const hunks: [number, number][] = [];
  const stats = { rewritten: 0, formatted: 0, inserted: 0, deleted: 0, moved: 0 };
  rows.forEach((r, i) => {
    if (r.kind === "eq") return;
    if (r.kind === "changed") stats[r.textChanged ? "rewritten" : "formatted"]++;
    else if (r.kind === "inserted") stats.inserted++;
    else if (r.kind === "deleted") stats.deleted++;
    else if (r.kind === "moved-to") stats.moved++;
    const last = hunks.at(-1);
    if (last && last[1] === i - 1) last[1] = i;
    else hunks.push([i, i]);
  });
  return { rows, hunks, stats };
}

function changedRow(left: Block, right: Block): WordRow {
  return { kind: "changed", left, right, textChanged: blockText(left) !== blockText(right) };
}

/**
 * Same base file (a draft against what it started from): block ids are stable, so align on them.
 * Blocks whose id survives but sits out of order are shown as moved.
 */
export function alignById(before: Block[], after: Block[]): WordAlign {
  const a = before.filter(visible);
  const b = after.filter(visible);
  const inA = new Set(a.map((x) => x.id));
  const inB = new Set(b.map((x) => x.id));
  const rows: WordRow[] = [];
  const ida = a.map((x) => x.id);
  const idb = b.map((x) => x.id);
  for (const s of diffTooLarge(ida, idb) ? walkIds(ida, idb) : diffSeq(ida, idb)) {
    if (s.op === "eq") {
      const l = a[s.a]!;
      const r = b[s.b]!;
      rows.push(l === r || contentKey(l) === contentKey(r) ? { kind: "eq", left: l, right: r } : changedRow(l, r));
    } else if (s.op === "del") {
      const l = a[s.a]!;
      rows.push(inB.has(l.id) ? { kind: "moved-from", left: l } : { kind: "deleted", left: l });
    } else {
      const r = b[s.b]!;
      rows.push(inA.has(r.id) ? { kind: "moved-to", right: r } : { kind: "inserted", right: r });
    }
  }
  return finish(rows);
}

/**
 * Id alignment without the LCS, for documents too long to diff: ids are unique, so walk the new
 * order and match each id with its old position (an id found behind the old cursor was moved).
 */
function walkIds(a: string[], b: string[]): DiffStep[] {
  const posA = new Map(a.map((id, i) => [id, i]));
  const out: DiffStep[] = [];
  let i = 0;
  b.forEach((id, j) => {
    const k = posA.get(id);
    if (k === undefined || k < i) return void out.push({ op: "ins", b: j });
    // Old blocks skipped over: removed, or moved further down (they come back as insertions).
    for (; i < k; i++) out.push({ op: "del", a: i });
    out.push({ op: "eq", a: k, b: j });
    i = k + 1;
  });
  for (; i < a.length; i++) out.push({ op: "del", a: i });
  return out;
}

/** Different files (two saved versions): ids mean nothing across them, so align on content. */
export function alignByContent(before: Block[], after: Block[]): WordAlign {
  const a = before.filter(visible);
  const b = after.filter(visible);
  const rows: WordRow[] = [];
  let dels: Block[] = [];
  let ins: Block[] = [];
  const flush = () => {
    for (const p of pairUp(dels, ins, (x, y) => similarity(x, y) >= MIN_SIMILARITY))
      rows.push(p.left && p.right ? changedRow(p.left, p.right) : p.left ? { kind: "deleted", left: p.left } : { kind: "inserted", right: p.right! });
    dels = [];
    ins = [];
  };
  const { steps, approximate } = anchoredDiff(a.map(visibleKey), b.map(visibleKey));
  for (const s of steps) {
    if (s.op === "eq") {
      flush();
      rows.push({ kind: "eq", left: a[s.a]!, right: b[s.b]! });
    } else if (s.op === "del") dels.push(a[s.a]!);
    else ins.push(b[s.b]!);
  }
  flush();
  return { ...finish(rows), approximate };
}
