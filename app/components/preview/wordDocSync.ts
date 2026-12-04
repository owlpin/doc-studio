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
 * The ops that turn `before` (the items as the draft has them) into `now` (the editor's).
 *
 * - An item keeps its block when it has that block's id, in the same order as before (a duplicate
 *   or a paragraph dragged above an earlier one is a new paragraph; the original is deleted).
 * - New paragraphs after a kept paragraph are pieces of it (`edit` with several paragraphs, as Enter
 *   makes); after an atom or at the start they are inserted, then filled.
 * - Paragraphs gone right after a kept paragraph whose text changed were joined into it (`merge`, as
 *   Backspace at the start of a paragraph or deleting across paragraphs makes); others are deleted.
 */
export function diffDoc(before: SyncedItem[], now: DocItem[], newPrefix: () => string): DocDiff {
  const at = new Map(before.map((b, i) => [b.id, i] as const));
  // Index in `before` of the block each current item keeps, or null.
  const kept: (number | null)[] = [];
  let last = -1;
  const seen = new Set<string>();
  for (const item of now) {
    const i = item.id === null ? undefined : at.get(item.id);
    if (i !== undefined && i > last && !seen.has(item.id!) && before[i]!.kind === item.kind) {
      kept.push(i);
      seen.add(item.id!);
      last = i;
    } else kept.push(null);
  }
  const keptSet = new Set(kept.filter((i): i is number => i !== null));
  const gone = new Set(before.map((_, i) => i).filter((i) => !keptSet.has(i)));

  const ops: WordOp[] = [];
  const ids: (string | null)[] = now.map((_, k) => (kept[k] !== null ? before[kept[k]!]!.id : null));

  // Each kept item (or the start), with the new paragraphs that follow it.
  type Group = { head: number | null; news: number[] };
  const groups: Group[] = [{ head: null, news: [] }];
  now.forEach((item, k) => {
    if (kept[k] !== null) groups.push({ head: k, news: [] });
    else if (item.kind === "p") groups.at(-1)!.news.push(k);
  });

  for (const g of groups) {
    const newUnits = g.news.map((k) => now[k]!.units ?? []);
    if (g.head !== null && now[g.head]!.kind === "p") {
      const item = now[g.head]!;
      const bi = kept[g.head]!;
      const old = before[bi]!;
      const changed = !sameUnits(old.units, item.units);
      // Joined into it: the paragraphs gone right after it (up to the first atom or kept item).
      const merge: string[] = [];
      if (changed)
        for (let j = bi + 1; j < before.length && gone.has(j) && before[j]!.kind === "p"; j++) {
          merge.push(before[j]!.id);
          gone.delete(j);
        }
      if (!changed && !newUnits.length) continue;
      const prefix = newPrefix();
      g.news.forEach((k, n) => (ids[k] = `${prefix}${n + 1}`));
      ops.push({ kind: "edit", id: old.id, paras: [item.units ?? [], ...newUnits], ...(merge.length ? { merge } : {}), prefix });
      continue;
    }
    if (!newUnits.length) continue;
    // After an atom, or before everything kept: insert an empty paragraph, then give it the content.
    const anchor =
      g.head !== null
        ? { after: before[kept[g.head]!]!.id }
        : (() => {
            const first = kept.find((i) => i !== null);
            return first != null ? { before: before[first]!.id } : {};
          })();
    const prefix = newPrefix();
    const first = `${prefix}0`;
    ops.push({ kind: "insert", ...anchor, markdown: "", prefix });
    ids[g.news[0]!] = first;
    if (newUnits.length > 1 || newUnits[0]!.length) {
      const fill = newPrefix();
      g.news.slice(1).forEach((k, n) => (ids[k] = `${fill}${n + 1}`));
      ops.push({ kind: "edit", id: first, paras: newUnits, prefix: fill });
    }
  }

  // A locked paragraph can't be deleted: it comes back.
  const del = [...gone].filter((i) => !before[i]!.locked).map((i) => before[i]!.id);
  if (del.length) ops.push({ kind: "delete", ids: del });
  return { ops, ids };
}
