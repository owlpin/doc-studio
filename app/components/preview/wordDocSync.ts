import type { WordOp } from "../../../agent/lib/drafts/word-ops";
import type { EditUnit } from "../../../agent/lib/formats/word/text";

/**
 * The whole-document Word editor (WordDocEditor) as a list of top-level items, and the draft
 * operations that turn the document it was loaded from into what it shows now.
 *
 * Paragraphs are edited; everything else (tables, locked paragraphs, content controls…) is an atom
 * that can only stay or be deleted. Items carry the id of the block they show; an item without one
 * is a paragraph the user made (Enter, paste…).
 */
export type DocItem = {
  id: string | null;
  kind: "p" | "atom";
  /** Paragraphs: their content. */
  units?: EditUnit[];
  /** An atom the draft can't delete (a locked paragraph). */
  locked?: boolean;
};

export type SyncedItem = DocItem & { id: string };

export type DocDiff = {
  ops: WordOp[];
  /** The block id of each current item once the ops are applied (null: an atom with no block, dropped). */
  ids: (string | null)[];
};

const sameUnits = (a: EditUnit[] = [], b: EditUnit[] = []) => JSON.stringify(a) === JSON.stringify(b);

/**
 * Indices into `seq` of a longest strictly increasing subsequence (the most items that kept their
 * order: the others moved).
 */
function increasing(seq: number[]): Set<number> {
  const tails: number[] = []; // index into seq of the smallest tail of each length
  const prev: number[] = new Array(seq.length).fill(-1);
  seq.forEach((v, i) => {
    let lo = 0;
    let hi = tails.length;
    while (lo < hi) {
      const mid = (lo + hi) >> 1;
      if (seq[tails[mid]!]! < v) lo = mid + 1;
      else hi = mid;
    }
    if (lo > 0) prev[i] = tails[lo - 1]!;
    tails[lo] = i;
  });
  const out = new Set<number>();
  for (let i = tails.at(-1) ?? -1; i >= 0; i = prev[i]!) out.add(i);
  return out;
}

/**
 * The ops that turn `before` (the items as the draft has them) into `now` (the editor's).
 *
 * - An item keeps its block when it has that block's id (the first item with it, of the same kind).
 *   The most of those that are in their old order stay; a paragraph out of order with its content
 *   unchanged was moved (dragged): `move`, keeping all of the paragraph. Out of order and changed, or
 *   a second copy of an id, it's a new paragraph (the original is deleted).
 * - New paragraphs after a kept paragraph are pieces of it (`edit` with several paragraphs, as Enter
 *   makes); after an atom, a moved paragraph or at the start they are inserted, then filled.
 * - Paragraphs gone right after a kept paragraph whose text changed were joined into it (`merge`, as
 *   Backspace at the start of a paragraph or deleting across paragraphs makes); others are deleted.
 */
export function diffDoc(before: SyncedItem[], now: DocItem[], newPrefix: () => string): DocDiff {
  const at = new Map(before.map((b, i) => [b.id, i] as const));
  // Items that may keep their block: the first with each id, of the block's kind.
  const candidates: number[] = [];
  const claimed = new Set<string>();
  now.forEach((item, k) => {
    const i = item.id === null ? undefined : at.get(item.id);
    if (i === undefined || claimed.has(item.id!) || before[i]!.kind !== item.kind) return;
    claimed.add(item.id!);
    candidates.push(k);
  });
  const inOrder = increasing(candidates.map((k) => at.get(now[k]!.id!)!));
  /** Per current item: "kept" (in order), "moved" (out of order, unchanged paragraph) or new. */
  const role: ("kept" | "moved" | null)[] = now.map(() => null);
  candidates.forEach((k, n) => {
    const item = now[k]!;
    if (inOrder.has(n)) role[k] = "kept";
    else if (item.kind === "p" && sameUnits(before[at.get(item.id!)!]!.units, item.units)) role[k] = "moved";
  });
  const stays = new Set(now.flatMap((item, k) => (role[k] ? [at.get(item.id!)!] : [])));
  const gone = new Set(before.map((_, i) => i).filter((i) => !stays.has(i)));

  const ops: WordOp[] = [];
  const ids: (string | null)[] = now.map((item, k) => (role[k] ? item.id : null));
  /** The id of the item placed last (in the editor's order), once its op is in `ops`. */
  const previous = (k: number): string | undefined => {
    for (let j = k - 1; j >= 0; j--) if (ids[j]) return ids[j]!;
    return undefined;
  };
  const firstKept = () => {
    const k = role.indexOf("kept");
    return k >= 0 ? now[k]!.id! : undefined;
  };

  /** Insert `news` (current item indices) after `after` (or before the first kept block, or at the end), then fill them. */
  const insert = (news: number[], anchor: { after?: string; before?: string }) => {
    const units = news.map((k) => now[k]!.units ?? []);
    const prefix = newPrefix();
    const first = `${prefix}0`;
    ops.push({ kind: "insert", ...anchor, markdown: "", prefix });
    ids[news[0]!] = first;
    if (units.length > 1 || units[0]!.length) {
      const fill = newPrefix();
      news.slice(1).forEach((k, n) => (ids[k] = `${fill}${n + 1}`));
      ops.push({ kind: "edit", id: first, paras: units, prefix: fill, links: true });
    }
  };

  // Each kept or moved item (or the start), with the new paragraphs that follow it.
  type Group = { head: number | null; news: number[] };
  const groups: Group[] = [{ head: null, news: [] }];
  now.forEach((item, k) => {
    if (role[k]) groups.push({ head: k, news: [] });
    else if (item.kind === "p") groups.at(-1)!.news.push(k);
  });

  for (const g of groups) {
    if (g.head === null) {
      if (g.news.length) {
        const first = firstKept();
        insert(g.news, first ? { before: first } : {});
      }
      continue;
    }
    const item = now[g.head]!;
    const old = before[at.get(item.id!)!]!;
    if (role[g.head] === "moved") {
      const after = previous(g.head);
      const next = firstKept();
      ops.push({ kind: "move", ids: [old.id], ...(after ? { after } : next && next !== old.id ? { before: next } : {}) });
      if (g.news.length) insert(g.news, { after: old.id });
      continue;
    }
    if (item.kind !== "p") {
      if (g.news.length) insert(g.news, { after: old.id });
      continue;
    }
    const bi = at.get(old.id)!;
    const changed = !sameUnits(old.units, item.units);
    // Joined into it: the paragraphs gone right after it (up to the first atom or block that stays).
    const merge: string[] = [];
    if (changed)
      for (let j = bi + 1; j < before.length && gone.has(j) && before[j]!.kind === "p"; j++) {
        merge.push(before[j]!.id);
        gone.delete(j);
      }
    if (!changed && !g.news.length) continue;
    const prefix = newPrefix();
    g.news.forEach((k, n) => (ids[k] = `${prefix}${n + 1}`));
    ops.push({ kind: "edit", id: old.id, paras: [item.units ?? [], ...g.news.map((k) => now[k]!.units ?? [])], ...(merge.length ? { merge } : {}), prefix, links: true });
  }

  // A locked paragraph can't be deleted: it comes back.
  const del = [...gone].filter((i) => !before[i]!.locked).map((i) => before[i]!.id);
  if (del.length) ops.push({ kind: "delete", ids: del });
  return { ops, ids };
}

/**
 * Why the draft would refuse what the editor now shows, if it would: a paragraph ending a section
 * (its section break) can't take in the paragraph after it. `section`: block ids of such paragraphs.
 */
export function refusedMerge(before: SyncedItem[], now: DocItem[], section: Set<string>): string | null {
  const { ops } = diffDoc(before, now, () => "x");
  for (const op of ops) {
    if (op.kind !== "edit" || !op.merge?.length) continue;
    if ([op.id, ...op.merge.slice(0, -1)].some((id) => section.has(id))) return "分节符处的两段不能合并。";
  }
  return null;
}
