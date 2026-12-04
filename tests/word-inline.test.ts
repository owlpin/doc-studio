import { describe, expect, it } from "vitest";
import { applyWordOps } from "../agent/lib/drafts/word-engine";
import type { Block, Para } from "../agent/lib/formats/word/model";
import { paraUnits, type EditUnit } from "../agent/lib/formats/word/text";
import { type DocItem, diffDoc, refusedMerge, type SyncedItem } from "../app/components/preview/wordDocSync";

const P = (id: string, t: string, extra: Partial<Para> = {}): Para => ({ type: "p", id, role: "p", runs: t ? [{ t, m: {} }] : [], ...extra });
const T = (id: string): Block => ({ type: "table", id, rows: [{ cells: [{ paras: [P(`${id}.0.0.0`, "格")] }] }] });

/** The editor's items for blocks (as WordDocEditor loads them). */
const items = (blocks: Block[]): SyncedItem[] =>
  blocks.map((b) => (b.type === "p" && !b.locked ? { id: b.id, kind: "p", units: paraUnits(b) } : { id: b.id, kind: "atom", ...(b.type === "p" ? { locked: true } : {}) }));

const u = (t: string): EditUnit[] => (t ? [{ t }] : []);
const p = (id: string | null, t: string): DocItem => ({ id, kind: "p", units: u(t) });
const atom = (id: string): DocItem => ({ id, kind: "atom" });

let n = 0;
const prefix = () => `n${++n}_`;

/** Apply the diff of `now` against `blocks`: the resulting blocks must show `now`, under the ids the diff gave. */
function roundTrip(blocks: Block[], now: DocItem[]) {
  const { ops, ids } = diffDoc(items(blocks), now, prefix);
  const state = structuredClone(blocks);
  applyWordOps(state, ops);
  const shown = now.map((it, k) => ({ id: ids[k], text: it.kind === "p" ? (it.units ?? []).map((x) => ("t" in x ? x.t : x.inline)).join("") : "atom" }));
  const got = state.map((b) => ({ id: b.id, text: b.type === "p" && !b.locked ? paraUnits(b).map((x) => ("t" in x ? x.t : x.inline)).join("") : "atom" }));
  expect(got).toEqual(shown.filter((s) => s.id !== null));
  return ops;
}

describe("whole-document editor → draft ops", () => {
  const doc = [P("b0", "第一段"), P("b1", "第二段"), T("b2"), P("b3", "第三段")];

  it("nothing changed: no ops", () => {
    expect(diffDoc(items(doc), items(doc), prefix).ops).toEqual([]);
  });

  it("typing in a paragraph edits it", () => {
    const ops = roundTrip(doc, [p("b0", "第一段改"), p("b1", "第二段"), atom("b2"), p("b3", "第三段")]);
    expect(ops.map((o) => o.kind)).toEqual(["edit"]);
  });

  it("Enter splits: the new paragraph is a piece of the one it came from", () => {
    const ops = roundTrip(doc, [p("b0", "第一"), p(null, "段"), p("b1", "第二段"), atom("b2"), p("b3", "第三段")]);
    expect(ops).toHaveLength(1);
    expect(ops[0]).toMatchObject({ kind: "edit", id: "b0" });
  });

  it("Backspace at the start joins into the paragraph before (merge)", () => {
    const ops = roundTrip(doc, [p("b0", "第一段第二段"), atom("b2"), p("b3", "第三段")]);
    expect(ops).toEqual([expect.objectContaining({ kind: "edit", id: "b0", merge: ["b1"] })]);
  });

  it("deleting across paragraphs and a table", () => {
    const ops = roundTrip(doc, [p("b0", "第一三段")]);
    expect(ops.map((o) => o.kind)).toEqual(["edit", "delete"]);
  });

  it("an emptied paragraph removed with nothing else changed is a delete", () => {
    const ops = roundTrip([P("b0", "a"), P("b1", ""), P("b2", "c")], [p("b0", "a"), p("b2", "c")]);
    expect(ops).toEqual([{ kind: "delete", ids: ["b1"] }]);
  });

  it("typing after a table inserts paragraphs there", () => {
    const ops = roundTrip([P("b0", "a"), T("b1")], [p("b0", "a"), atom("b1"), p(null, "x"), p(null, "y")]);
    expect(ops.map((o) => o.kind)).toEqual(["insert", "edit"]);
  });

  it("paragraphs before everything are inserted before the first block", () => {
    roundTrip([T("b0"), P("b1", "a")], [p(null, "新"), atom("b0"), p("b1", "a")]);
  });

  it("an empty document gets its first paragraphs", () => {
    roundTrip([], [p(null, "第一段"), p(null, "第二段")]);
  });

  it("a duplicated id (paste, drag) is a new paragraph", () => {
    roundTrip([P("b0", "a"), P("b1", "b")], [p("b0", "a"), p("b1", "b"), p("b0", "a")]);
  });

  it("a paragraph dragged elsewhere is moved, not made again (it keeps its style and the rest)", () => {
    const blocks = [P("b0", "a"), P("b1", "标题", { role: "h1" }), P("b2", "c"), P("b3", "d")];
    const ops = roundTrip(blocks, [p("b0", "a"), p("b2", "c"), p("b3", "d"), p("b1", "标题")]);
    expect(ops).toEqual([{ kind: "move", ids: ["b1"], after: "b3" }]);
    // To the top: before the first block that stays.
    expect(roundTrip(blocks, [p("b3", "d"), p("b0", "a"), p("b1", "标题"), p("b2", "c")])).toEqual([{ kind: "move", ids: ["b3"], before: "b0" }]);
  });

  it("a moved paragraph with new paragraphs typed after it", () => {
    roundTrip([P("b0", "a"), P("b1", "b"), P("b2", "c")], [p("b1", "b"), p(null, "新"), p("b0", "a"), p("b2", "c")]);
  });

  it("a paragraph out of order and changed is new; the original goes", () => {
    const ops = roundTrip([P("b0", "a"), P("b1", "b"), P("b2", "c")], [p("b1", "b改"), p("b0", "a"), p("b2", "c")]);
    expect(ops.map((o) => o.kind)).toEqual(["insert", "edit", "delete"]);
  });

  it("a merge the draft refuses (into a paragraph ending a section) is found before it's sent", () => {
    const blocks = [P("b0", "节末"), P("b1", "下一节")];
    const section = new Set(["b0"]);
    expect(refusedMerge(items(blocks), [p("b0", "节末下一节")], section)).toMatch(/分节符/);
    // The paragraph ending the section may itself be joined into the one before it.
    expect(refusedMerge(items([P("a0", "前"), ...blocks]), [p("a0", "前节末"), p("b1", "下一节")], section)).toBeNull();
    expect(refusedMerge(items(blocks), [p("b0", "节末改"), p("b1", "下一节")], section)).toBeNull();
  });

  it("a locked paragraph deleted in the editor isn't deleted in the draft", () => {
    const blocks = [P("b0", "a"), P("b1", "锁", { locked: "域" }), P("b2", "c")];
    expect(diffDoc(items(blocks), [p("b0", "a"), p("b2", "c")], prefix).ops).toEqual([]);
  });
});
