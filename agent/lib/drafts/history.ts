import type { DraftFile } from "./ops";

/**
 * Undo history of a draft, shared by spreadsheets and Word documents. Besides undoing and redoing one
 * entry at a time, 放弃 (discard) is itself a step in the history: it sets every change aside, and the
 * next undo brings them all back (redo then discards them again).
 */

/** Set every change aside (undoable). */
export function discardDraft<Op>(d: DraftFile<Op>): void {
  if (!d.entries.length) return;
  d.discarded = d.entries;
  d.entries = [];
  d.redo = [];
  d.redoDiscard = undefined;
}

export function undoDraft<Op>(d: DraftFile<Op>): void {
  if (d.entries.length === 0 && d.discarded?.length) {
    d.entries = d.discarded;
    d.discarded = undefined;
    d.redo = [];
    d.redoDiscard = true;
    return;
  }
  const last = d.entries.pop();
  if (last) d.redo.push(last);
}

export function redoDraft<Op>(d: DraftFile<Op>): void {
  const next = d.redo.pop();
  if (next) d.entries.push({ ...next, status: "applied" });
  else if (d.redoDiscard) discardDraft(d);
}

export const canUndo = <Op>(d: DraftFile<Op> | null | undefined): boolean => Boolean(d && (d.entries.length || d.discarded?.length));
export const canRedo = <Op>(d: DraftFile<Op> | null | undefined): boolean => Boolean(d && (d.redo.length || (d.redoDiscard && d.entries.length)));

/** A new change: what was undone can no longer be redone (a discard stays undoable behind it). */
export function startOver<Op>(d: DraftFile<Op>): void {
  d.redo = [];
  d.redoDiscard = undefined;
}

/** Nothing to show, undo or redo: the draft file can go. */
export const isEmptyDraft = <Op>(d: DraftFile<Op>): boolean => !d.entries.length && !d.redo.length && !d.discarded?.length && !d.redoDiscard;
