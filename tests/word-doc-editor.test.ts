// @vitest-environment jsdom
import { act, createElement } from "react";
import { createRoot } from "react-dom/client";
import { describe, expect, it } from "vitest";
import { applyWordOps } from "../agent/lib/drafts/word-engine";
import type { WordOp } from "../agent/lib/drafts/word-ops";
import type { Block, Para } from "../agent/lib/formats/word/model";
import type { WordDocHandle } from "../app/components/preview/WordDocEditor";

// What ProseMirror asks the layout for (jsdom has none).
(globalThis as { IS_REACT_ACT_ENVIRONMENT?: boolean }).IS_REACT_ACT_ENVIRONMENT = true;
Range.prototype.getClientRects = () => [] as unknown as DOMRectList;
Range.prototype.getBoundingClientRect = () => ({ top: 0, left: 0, right: 0, bottom: 0, width: 0, height: 0, x: 0, y: 0, toJSON() {} }) as DOMRect;
document.elementFromPoint = () => null;
// view.pasteHTML builds one (a real paste: the slice is open, its ends join the paragraph pasted into).
(globalThis as { ClipboardEvent?: unknown }).ClipboardEvent ??= class extends Event {
  clipboardData = null;
};

const { default: WordDocEditor } = await import("../app/components/preview/WordDocEditor");

const P = (id: string, t: string, extra: Partial<Para> = {}): Para => ({ type: "p", id, role: "p", runs: t ? [{ t, m: {} }] : [], ...extra });
const T = (id: string): Block => ({ type: "table", id, rows: [{ cells: [{ paras: [P(`${id}.0.0.0`, "格")] }] }] });

type Editor = import("@tiptap/core").Editor;

/** The editor on `blocks`, with the draft simulated: ops sent are applied when `apply()` is called. */
async function mount(initial: Block[]) {
  const box = document.createElement("div");
  document.body.appendChild(box);
  const root = createRoot(box);
  let blocks = initial;
  let gen = 0;
  let editable = true;
  const notices: string[] = [];
  const sent: { ops: WordOp[]; gen: number }[] = [];
  let handle: WordDocHandle | null = null;
  const render = () =>
    root.render(
      createElement(WordDocEditor, {
        blocks,
        images: {},
        gen,
        onEdit: (ops: WordOp[], _label: string, g: number) => void sent.push({ ops, gen: g }),
        onReady: (h: WordDocHandle | null) => void (handle = h),
        onNotice: (m: string) => void notices.push(m),
        editable,
      }),
    );
  await act(async () => render());
  const editor = (box.querySelector(".ProseMirror") as unknown as { editor: Editor }).editor;
  const t = {
    editor,
    sent,
    notices,
    setEditable: async (on: boolean) => {
      editable = on;
      await act(async () => render());
    },
    /** Top-level nodes: [block id, text]. */
    nodes: () => {
      const out: [string | null, string][] = [];
      editor.state.doc.forEach((n) => out.push([n.attrs.blockId, n.type.name === "paragraph" ? n.textContent : "atom"]));
      return out;
    },
    commit: () => act(async () => handle!.commit()),
    handle: () => handle!,
    /** The draft applies what was sent; the preview shows the result. */
    apply: async () => {
      const next = structuredClone(blocks);
      for (const s of sent.splice(0)) applyWordOps(next, s.ops);
      blocks = next;
      await act(async () => render());
    },
    /** New blocks from elsewhere (a save renumbering, undo, the AI). */
    load: async (next: Block[], nextGen = gen) => {
      blocks = next;
      gen = nextGen;
      await act(async () => render());
    },
    /** Put the caret `offset` characters into top-level node `index`. */
    caret: (index: number, offset: number) => {
      let pos = 0;
      for (let i = 0; i < index; i++) pos += editor.state.doc.child(i).nodeSize;
      editor.commands.setTextSelection(pos + 1 + offset);
    },
    unmount: () => act(async () => root.unmount()),
  };
  return t;
}

describe("whole-document editor", () => {
  it("Enter, typing, a save's renumbering and a join, as draft ops", async () => {
    const t = await mount([P("b0", "第一段"), P("b1", "第二段"), T("b2")]);
    expect(t.nodes()).toEqual([["b0", "第一段"], ["b1", "第二段"], ["b2", "atom"]]);

    // Enter at the end of the first paragraph.
    t.caret(0, 3);
    t.editor.commands.splitBlock();
    await t.commit();
    expect(t.sent).toHaveLength(1);
    const split = t.sent[0]!.ops;
    expect(split).toEqual([expect.objectContaining({ kind: "edit", id: "b0", paras: [[{ t: "第一段" }], []] })]);
    const prefix = (split[0] as { prefix: string }).prefix;
    // The new paragraph has its block id at once: what's typed next edits it, not a second new one.
    expect(t.nodes()[1]).toEqual([`${prefix}1`, ""]);

    await t.apply();
    t.editor.commands.insertContent("新");
    await t.commit();
    expect(t.sent[0]!.ops).toEqual([expect.objectContaining({ kind: "edit", id: `${prefix}1`, paras: [[{ t: "新" }]] })]);
    await t.apply();
    expect(t.nodes()).toEqual([["b0", "第一段"], [`${prefix}1`, "新"], ["b1", "第二段"], ["b2", "atom"]]);

    // Saved: the blocks are numbered again. The editor takes the new ids, its content and caret stay.
    await t.load([P("b0", "第一段"), P("b1", "新"), P("b2", "第二段"), T("b3")], 1);
    expect(t.nodes()).toEqual([["b0", "第一段"], ["b1", "新"], ["b2", "第二段"], ["b3", "atom"]]);
    expect(t.editor.state.selection.$from.parent.textContent).toBe("新");

    // Backspace at the start of 第二段 joins it into 新.
    t.caret(2, 0);
    t.editor.commands.joinBackward();
    await t.commit();
    expect(t.sent[0]).toEqual({ gen: 1, ops: [expect.objectContaining({ kind: "edit", id: "b1", paras: [[{ t: "新第二段" }]], merge: ["b2"] })] });
    await t.apply();
    expect(t.nodes()).toEqual([["b0", "第一段"], ["b1", "新第二段"], ["b3", "atom"]]);
    await t.unmount();
  });

  it("selecting across paragraphs and a table and deleting", async () => {
    const t = await mount([P("b0", "甲乙"), T("b1"), P("b2", "丙丁")]);
    const doc = t.editor.state.doc;
    const end = doc.content.size;
    // From after 甲 to before 丁.
    t.editor.commands.setTextSelection({ from: 2, to: end - 2 });
    t.editor.commands.deleteSelection();
    expect(t.nodes()).toEqual([["b0", "甲丁"]]);
    await t.commit();
    expect(t.sent[0]!.ops).toEqual([expect.objectContaining({ kind: "edit", id: "b0", paras: [[{ t: "甲丁" }]] }), { kind: "delete", ids: ["b1", "b2"] }]);
    await t.apply();
    expect(t.nodes()).toEqual([["b0", "甲丁"]]);
    await t.unmount();
  });

  it("formatting a selection over two paragraphs edits both", async () => {
    const t = await mount([P("b0", "一"), P("b1", "二")]);
    t.editor.commands.selectAll();
    t.editor.commands.toggleMark("bold");
    await t.commit();
    expect(t.sent[0]!.ops.map((o) => [o.kind, "id" in o && o.id])).toEqual([
      ["edit", "b0"],
      ["edit", "b1"],
    ]);
    await t.unmount();
  });

  it("content changed elsewhere (undo, the AI) replaces the editor's, the caret stays in its paragraph", async () => {
    const t = await mount([P("b0", "一"), P("b1", "二二二")]);
    t.caret(1, 2);
    await t.load([P("b0", "AI 改过的第一段"), P("b1", "二二二")]);
    expect(t.nodes()).toEqual([["b0", "AI 改过的第一段"], ["b1", "二二二"]]);
    const { $from } = t.editor.state.selection;
    expect([$from.parent.attrs.blockId, $from.parentOffset]).toEqual(["b1", 2]);
    expect(t.sent).toHaveLength(0);
    await t.unmount();
  });

  it("typed text isn't overwritten by blocks that arrive before it's handed over", async () => {
    const t = await mount([P("b0", "一"), P("b1", "二")]);
    t.caret(0, 1);
    t.editor.commands.insertContent("加");
    // E.g. a save of an earlier edit renumbered nothing but reloaded: the typing goes first.
    await t.load([P("b0", "一"), P("b1", "二")]);
    expect(t.sent[0]!.ops).toEqual([expect.objectContaining({ kind: "edit", id: "b0", paras: [[{ t: "一加" }]] })]);
    expect(t.nodes()[0]).toEqual(["b0", "一加"]);
    await t.unmount();
  });

  it("pasting paragraphs in the middle of one makes paragraphs", async () => {
    const t = await mount([P("b0", "前后"), P("b1", "下一段")]);
    t.caret(0, 1);
    t.editor.view.pasteHTML("<p>甲</p><p>乙</p>");
    await t.commit();
    await t.apply();
    expect(t.nodes().map(([, text]) => text)).toEqual(["前甲", "乙后", "下一段"]);
    expect(t.nodes().every(([id]) => id)).toBe(true);
    await t.unmount();
  });

  it("the editor's own undo takes back a split it handed over", async () => {
    const t = await mount([P("b0", "一二"), P("b1", "三")]);
    t.caret(0, 1);
    t.editor.commands.splitBlock();
    await t.commit();
    await t.apply();
    expect(t.nodes().map(([, text]) => text)).toEqual(["一", "二", "三"]);
    t.editor.commands.undo();
    await t.commit();
    expect(t.sent[0]!.ops).toEqual([expect.objectContaining({ kind: "edit", id: "b0", paras: [[{ t: "一二" }]], merge: [expect.stringMatching(/^n/)] })]);
    await t.apply();
    expect(t.nodes()).toEqual([["b0", "一二"], ["b1", "三"]]);
    await t.unmount();
  });

  it("a selected table isn't replaced by what's typed", async () => {
    const t = await mount([P("b0", "a"), T("b1"), P("b2", "c")]);
    t.editor.commands.setNodeSelection(t.editor.state.doc.child(0).nodeSize);
    expect(t.editor.state.selection.constructor.name).toBe("NodeSelection");
    const view = t.editor.view;
    const { from, to } = view.state.selection;
    expect(view.someProp("handleTextInput", (f) => f(view, from, to, "x", () => view.state.tr))).toBe(true);
    const input = new InputEvent("beforeinput", { inputType: "insertText", data: "x", cancelable: true, bubbles: true });
    view.dom.dispatchEvent(input);
    expect(input.defaultPrevented).toBe(true);
    expect(t.nodes()).toEqual([["b0", "a"], ["b1", "atom"], ["b2", "c"]]);
    await t.unmount();
  });

  it("joining across a section break is refused in the editor, so nothing typed is lost", async () => {
    const t = await mount([P("b0", "第一节末", { pPr: '<w:pPr><w:sectPr><w:pgSz w:w="11906"/></w:sectPr></w:pPr>' }), P("b1", "第二节")]);
    t.caret(1, 0);
    t.editor.commands.joinBackward();
    expect(t.nodes()).toEqual([["b0", "第一节末"], ["b1", "第二节"]]);
    expect(t.notices).toEqual([expect.stringMatching(/分节符/)]);
    // Other typing still works.
    t.editor.commands.insertContent("改");
    await t.commit();
    expect(t.sent[0]!.ops).toEqual([expect.objectContaining({ kind: "edit", id: "b1", paras: [[{ t: "改第二节" }]] })]);
    await t.unmount();
  });

  it("a paragraph the draft wrote back differently is changed in place: the editor's history stays", async () => {
    const t = await mount([P("b0", "一"), P("b1", "二")]);
    t.caret(1, 1);
    t.editor.commands.insertContent("三");
    await t.commit();
    // The draft gave the typed text the paragraph's formatting.
    await t.load([P("b0", "一"), { ...P("b1", ""), runs: [{ t: "二三", m: { bold: true } }] }]);
    expect(t.editor.state.doc.child(1).firstChild!.marks.map((m) => m.type.name)).toEqual(["bold"]);
    expect(t.editor.state.selection.$from.parentOffset).toBe(2);
    expect(t.editor.can().undo()).toBe(true);
    await t.unmount();
  });

  it("read-only for a while (the AI, an undo): the editor stays, its history starts again", async () => {
    const t = await mount([P("b0", "一")]);
    t.caret(0, 1);
    t.editor.commands.insertContent("二");
    await t.setEditable(false);
    // What was typed was handed over before.
    expect(t.sent[0]!.ops).toEqual([expect.objectContaining({ kind: "edit", id: "b0", paras: [[{ t: "一二" }]] })]);
    expect(t.editor.isEditable).toBe(false);
    await t.apply();
    await t.load([P("b0", "AI 写的"), P("b1", "新段")]);
    await t.setEditable(true);
    expect(t.editor.isEditable).toBe(true);
    expect(t.nodes()).toEqual([["b0", "AI 写的"], ["b1", "新段"]]);
    expect(t.editor.can().undo()).toBe(false);
    await t.unmount();
  });

  it("Tab and Shift+Tab change the level of the list paragraphs selected", async () => {
    const t = await mount([P("b0", "一", { list: { ordered: true, level: 0, numId: "1" } }), P("b1", "二", { list: { ordered: true, level: 0, numId: "1" } }), P("b2", "正文")]);
    t.caret(1, 0);
    t.editor.view.someProp("handleKeyDown", (f) => f(t.editor.view, new KeyboardEvent("keydown", { key: "Tab" })));
    expect(t.sent[0]!.ops).toEqual([{ kind: "style", ids: ["b1"], level: 1 }]);
    await t.apply();
    expect(t.editor.state.doc.child(1).attrs.list.level).toBe(1);
    t.editor.view.someProp("handleKeyDown", (f) => f(t.editor.view, new KeyboardEvent("keydown", { key: "Tab", shiftKey: true })));
    expect(t.sent[0]!.ops).toEqual([{ kind: "style", ids: ["b1"], level: 0 }]);
    // Not in a list: a tab character.
    t.caret(2, 0);
    t.editor.view.someProp("handleKeyDown", (f) => f(t.editor.view, new KeyboardEvent("keydown", { key: "Tab" })));
    expect(t.nodes()[2]).toEqual(["b2", "\t正文"]);
    await t.unmount();
  });

  it("a paragraph dragged elsewhere is a move: the draft keeps it whole (style included)", async () => {
    const t = await mount([P("b0", "标题", { role: "h1" }), P("b1", "正文一"), P("b2", "正文二")]);
    const { state } = t.editor;
    const heading = state.doc.child(0);
    // What a drop does: the dragged node (with its attributes) taken out and put back elsewhere.
    const tr = state.tr.delete(0, heading.nodeSize);
    tr.insert(tr.doc.content.size, heading);
    t.editor.view.dispatch(tr);
    await t.commit();
    expect(t.sent[0]!.ops).toEqual([{ kind: "move", ids: ["b0"], after: "b2" }]);
    await t.apply();
    expect(t.nodes()).toEqual([["b1", "正文一"], ["b2", "正文二"], ["b0", "标题"]]);
    expect(t.editor.state.doc.child(2).attrs.role).toBe("h1");
    await t.unmount();
  });

  it("links: shown with where they go, made on a selection, taken off; the edit carries them", async () => {
    const key = JSON.stringify([["r:id", "rId9"]]);
    const t = await mount([P("b0", "", { runs: [{ t: "看", m: {} }, { t: "这里", m: {}, link: key, href: "https://a.example/" }, { t: "和官网", m: {} }] })]);
    t.caret(0, 2);
    t.editor.commands.setTextSelection({ from: 5, to: 7 });
    t.handle().setLink("b.example");
    await t.commit();
    const l = JSON.stringify([["@url", "https://b.example"]]);
    expect(t.sent[0]!.ops).toEqual([
      expect.objectContaining({
        kind: "edit",
        id: "b0",
        links: true,
        paras: [[{ t: "看" }, { t: "这里", l: key }, { t: "和" }, { t: "官网", l, m: { underline: true, color: "0563C1" } }]],
      }),
    ]);
    await t.apply();
    // The caret in the old link, nothing selected: the link comes off all of it.
    t.caret(0, 2);
    t.handle().setLink(null);
    await t.commit();
    expect(t.sent[0]!.ops).toEqual([expect.objectContaining({ paras: [[{ t: "看这里和" }, { t: "官网", l, m: { underline: true, color: "0563C1" } }]] })]);
    await t.unmount();
  });

  it("the font of a selection, as an edit", async () => {
    const t = await mount([P("b0", "正文")]);
    t.editor.commands.setTextSelection({ from: 1, to: 2 });
    t.handle().setStyle({ font: "黑体" });
    await t.commit();
    expect(t.sent[0]!.ops).toEqual([expect.objectContaining({ paras: [[{ t: "正", m: { font: "黑体" } }, { t: "文" }]] })]);
    await t.unmount();
  });

  it("the link box takes an address as typed or adds what it lacks", async () => {
    const { normalizeUrl } = await import("../app/components/preview/wordSchema");
    expect(normalizeUrl(" example.com ")).toBe("https://example.com");
    expect(normalizeUrl("http://x.cn/a")).toBe("http://x.cn/a");
    expect(normalizeUrl("a@b.cn")).toBe("mailto:a@b.cn");
    expect(normalizeUrl("#_Toc1")).toBe("#_Toc1");
  });
});
