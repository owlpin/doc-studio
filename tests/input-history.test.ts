import { describe, expect, it } from "vitest";
import { InputHistory } from "../app/lib/input-history";

const snap = (text: string, caret = text.length) => ({ text, caret });

describe("chat input undo history", () => {
  it("joins a burst of typing into one step, splits after a pause", () => {
    const h = new InputHistory();
    h.record(snap(""), snap("a"), "type", 0);
    h.record(snap("a"), snap("ab"), "type", 300);
    h.record(snap("ab"), snap("abc"), "type", 2000); // paused: a new step
    expect(h.undo(snap("abc"))).toEqual(snap("ab"));
    expect(h.undo(snap("ab"))).toEqual(snap(""));
    expect(h.undo(snap(""))).toBeNull();
  });

  it("starts a new step when typing turns into deleting, or at a line break", () => {
    const h = new InputHistory();
    h.record(snap(""), snap("ab"), "type", 0);
    h.record(snap("ab"), snap("a"), "type", 100);
    h.record(snap("a"), snap("a\n"), "type", 200);
    expect(h.undo(snap("a\n"))).toEqual(snap("a"));
    expect(h.undo(snap("a"))).toEqual(snap("ab"));
    expect(h.undo(snap("ab"))).toEqual(snap(""));
  });

  it("makes each token insertion a step, and redoes", () => {
    const h = new InputHistory();
    h.record(snap(""), snap("看"), "type", 0);
    h.record(snap("看"), snap("看 [S!A1] "), "edit", 100);
    h.record(snap("看 [S!A1] "), snap("看 [S!A1] 和"), "type", 200);
    expect(h.undo(snap("看 [S!A1] 和"))).toEqual(snap("看 [S!A1] "));
    expect(h.undo(snap("看 [S!A1] "))).toEqual(snap("看"));
    expect(h.redo(snap("看"))).toEqual(snap("看 [S!A1] "));
    expect(h.redo(snap("看 [S!A1] "))).toEqual(snap("看 [S!A1] 和"));
    expect(h.redo(snap("看 [S!A1] 和"))).toBeNull();
  });

  it("drops what could be redone on a new change", () => {
    const h = new InputHistory();
    h.record(snap(""), snap("a"), "edit");
    h.undo(snap("a"));
    h.record(snap(""), snap("b"), "edit");
    expect(h.redo(snap("b"))).toBeNull();
  });

  it("keeps at most 100 steps and can be reset", () => {
    const h = new InputHistory();
    for (let i = 0; i < 150; i++) h.record(snap(String(i)), snap(String(i + 1)), "edit");
    let n = 0;
    let cur = snap("150");
    for (let s = h.undo(cur); s; s = h.undo(cur)) {
      cur = s;
      n++;
    }
    expect(n).toBe(100);
    h.record(snap("x"), snap("y"), "edit");
    h.reset();
    expect(h.undo(snap("y"))).toBeNull();
  });
});
