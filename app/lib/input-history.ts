/**
 * Undo history of the chat input. The input is a controlled textarea whose value is also changed in code
 * (selection tokens, @ references, carried drafts), which the browser's own undo can't follow; so it keeps
 * its own: snapshots of the text and caret before each step.
 */
export type Snap = { text: string; caret: number };

/** Typing within this long of the previous keystroke joins its step. */
const JOIN_MS = 1000;
const MAX_STEPS = 100;

export class InputHistory {
  private past: Snap[] = [];
  private future: Snap[] = [];
  /** The last step was typing: what kind, and when (to join a burst of keystrokes into one step). */
  private last: { at: number; deleting: boolean } | null = null;

  /**
   * Record a change from `before` to `after`. `kind: "type"` joins the previous step while typing goes on
   * in the same direction (inserting or deleting) without a pause or a line break; any other edit is a step.
   */
  record(before: Snap, after: Snap, kind: "type" | "edit", now = Date.now()): void {
    if (before.text === after.text) return;
    const deleting = after.text.length < before.text.length;
    const lineBreak = after.text.length > before.text.length && after.text.slice(after.caret - 1, after.caret) === "\n";
    const joins = kind === "type" && this.last !== null && now - this.last.at < JOIN_MS && this.last.deleting === deleting && !lineBreak;
    if (!joins) {
      this.past.push(before);
      if (this.past.length > MAX_STEPS) this.past.shift();
    }
    this.future = [];
    this.last = kind === "type" ? { at: now, deleting } : null;
  }

  /** The text to go back to (null: nothing to undo); `current` becomes redoable. */
  undo(current: Snap): Snap | null {
    const prev = this.past.pop();
    if (!prev) return null;
    this.future.push(current);
    this.last = null;
    return prev;
  }

  redo(current: Snap): Snap | null {
    const next = this.future.pop();
    if (!next) return null;
    this.past.push(current);
    this.last = null;
    return next;
  }

  reset(): void {
    this.past = [];
    this.future = [];
    this.last = null;
  }
}
