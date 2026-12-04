import { Extension, type JSONContent, mergeAttributes, Node } from "@tiptap/core";
import Bold from "@tiptap/extension-bold";
import Document from "@tiptap/extension-document";
import HardBreak from "@tiptap/extension-hard-break";
import Italic from "@tiptap/extension-italic";
import Strike from "@tiptap/extension-strike";
import Text from "@tiptap/extension-text";
import Underline from "@tiptap/extension-underline";
import { Dropcursor, Gapcursor, UndoRedo } from "@tiptap/extensions";
import type { Node as PmNode } from "@tiptap/pm/model";
import { EditorState, NodeSelection, Plugin, PluginKey, type Selection, TextSelection, type Transaction } from "@tiptap/pm/state";
import { Decoration, DecorationSet } from "@tiptap/pm/view";
import { EditorContent, NodeViewWrapper, type NodeViewProps, ReactNodeViewRenderer, useEditor } from "@tiptap/react";
import { createContext, type ReactNode, useContext, useEffect, useRef, useState } from "react";
import type { WordBlock, WordOp } from "@/lib/bridge";
import { cn } from "@/lib/utils";
import type { InlineRun, ListInfo, Para } from "../../../agent/lib/formats/word/model";
import { type EditMarks, listNumbers } from "../../../agent/lib/formats/word/text";
import { BlockView, type CellContent, paraClass } from "./DocxPreview";
import { type DocItem, diffDoc, refusedMerge, type SyncedItem } from "./wordDocSync";
import { CELL_EDITOR_ATTR, EDIT_COMMAND_EVENT, EDITOR_ATTR } from "./wordEditorDom";
import { inlineRuns, marksAt, paraContent, paraUnitsOf, type CaretMarks, setLink, WordInline, WordLink, WordStyle } from "./wordSchema";

/** What the toolbar and the preview can do to the open document editor. */
export type WordDocHandle = {
  toggle(mark: "bold" | "italic" | "underline" | "strike"): void;
  setStyle(attrs: { color?: string | null; highlight?: string | null; size?: number | null; font?: string | null }): void;
  /** Link the selection (or the link at the caret) to an address; null: take the link off. */
  setLink(url: string | null): void;
  /** Hand over what was typed now. */
  commit(): void;
  /** The paragraphs in the selection, by block id (handing over first, so new paragraphs have one). */
  selectedParagraphs(): string[];
};

/** The paragraph the caret is in, as the toolbar shows it. */
export type CaretPara = Pick<Para, "role" | "align" | "list"> & { id: string | null };

/** How long typing pauses before the text is handed over. */
const COMMIT_AFTER_MS = 600;

/** Transactions the editor makes itself (block ids, the document reloaded): not the user's edits. */
const SYNC = "wordDocSync";

/** A paragraph that ends a section (its pPr holds the section's properties). */
const SECTION_BREAK = /<w:sectPr\b/;

const newPrefix = () => `n${Date.now().toString(36)}${Math.random().toString(36).slice(2, 6)}_`;

/** What a table cell shows instead of its paragraphs (the cell editor, when it's open there). */
export type RenderCell = (table: string, r: number, c: number) => ReactNode | undefined;
/** `editing`: the table whose cell editor is open. */
const CellContext = createContext<{ render?: RenderCell; editing?: string }>({});

type Store = { blocks: Map<string, WordBlock>; runs: Map<string, InlineRun>; images: Record<string, string>; numbers: Map<string, string> };

/**
 * The whole Word document as one editor: the caret moves between paragraphs, a selection can span
 * them, Enter / Backspace / paste work as in a word processor.
 *
 * The editor doesn't hold the document: the draft does. Paragraphs carry the id of their block and
 * only the formatting the editor can change; when typing pauses the editor compares what it shows
 * with what it was given (`wordDocSync`) and hands over the difference as draft ops, whose
 * paragraph edits keep the rest of each paragraph's formatting (the draft engine matches characters).
 * Tables and other blocks it can't edit are atoms: shown as the preview draws them, deletable. A
 * table cell is edited by an editor of its own opened inside the atom (`renderCell`).
 *
 * When new blocks come (the edits saved, an undo, the AI), the editor takes their ids when its
 * content is the same, and their content otherwise.
 */
export default function WordDocEditor({
  blocks,
  images,
  gen,
  onEdit,
  onReady,
  onMarks,
  onCaret,
  onHistory,
  onNotice,
  renderCell,
  editingTable,
  editable = true,
}: {
  blocks: WordBlock[];
  images: Record<string, string>;
  /** The generation of `blocks`' ids (see DocxPreview). */
  gen: number;
  onEdit: (ops: WordOp[], label: string, gen: number) => void;
  onReady?: (handle: WordDocHandle | null) => void;
  onMarks?: (marks: CaretMarks) => void;
  onCaret?: (para: CaretPara | null) => void;
  /** Undo / redo with nothing left in the editor's own history: the draft's. */
  onHistory?: (cmd: "undo" | "redo") => void;
  /** Something the user tried that can't be done (said briefly). */
  onNotice?: (message: string) => void;
  renderCell?: RenderCell;
  /** The table a cell editor is open in. */
  editingTable?: string;
  /** Off while the document can't be changed (the AI working, an undo…): shown, kept, not editable. */
  editable?: boolean;
}) {
  const store = useRef<Store>({ blocks: new Map(), runs: new Map(), images: {}, numbers: new Map() }).current;
  store.blocks = new Map(blocks.map((b) => [b.id, b]));
  store.runs = inlineRuns(blocks.filter((b): b is Para => b.type === "p"));
  store.images = images;
  store.numbers = listNumbers(blocks);

  /** The blocks as the draft has them, and the generation of their ids: what typing is compared with. */
  const synced = useRef<{ items: SyncedItem[]; gen: number }>({ items: [], gen });
  /** The user changed the content since it was last handed over. */
  const dirty = useRef(false);
  const timer = useRef<ReturnType<typeof setTimeout>>(undefined);
  /** Bumped to follow new blocks again once an input method stops composing. */
  const [retry, setRetry] = useState(0);
  const props = useRef({ onEdit, onMarks, onCaret, onHistory, onNotice });
  props.current = { onEdit, onMarks, onCaret, onHistory, onNotice };

  const editor = useEditor({
    extensions: [
      Document,
      WordParagraph,
      Text,
      Bold.extend({ addInputRules: () => [], addPasteRules: () => [] }),
      Italic.extend({ addInputRules: () => [], addPasteRules: () => [] }),
      Underline.extend({ addInputRules: () => [], addPasteRules: () => [] }),
      Strike.extend({ addInputRules: () => [], addPasteRules: () => [] }),
      HardBreak.configure({ keepMarks: true }),
      UndoRedo,
      Gapcursor,
      Dropcursor,
      WordStyle,
      WordLink,
      WordInline.configure({ runs: () => store.runs, images: () => store.images }),
      WordBlockNode.configure({ store: () => store }),
      ListMarkers,
      KeepBlocks,
      Extension.create({
        name: "wordDocKeys",
        addKeyboardShortcuts: () => ({
          Escape: ({ editor }) => (editor.commands.blur(), true),
          Tab: () => listLevel(1),
          "Shift-Tab": () => listLevel(-1),
        }),
        addProseMirrorPlugins: () => [
          new Plugin({
            key: new PluginKey("wordSectionMerge"),
            // Joining paragraphs the draft wouldn't (at a section break): refused here, so nothing typed is lost.
            filterTransaction: (tr, state) => {
              if (!tr.docChanged || tr.getMeta(SYNC) || tr.doc.childCount >= state.doc.childCount) return true;
              const section = new Set([...store.blocks.values()].filter((b) => b.type === "p" && !!b.pPr && SECTION_BREAK.test(b.pPr)).map((b) => b.id));
              if (!section.size) return true;
              const why = refusedMerge(synced.current.items, itemsOf(tr.doc), section);
              if (why) props.current.onNotice?.(why);
              return !why;
            },
          }),
        ],
      }),
    ],
    content: toDoc(blocks),
    editable,
    editorProps: {
      // A copied object would be a second copy of the same image or footnote: paste it as text.
      transformPastedHTML: (html) => html.replace(/data-word-inline=/g, "data-pasted-inline="),
    },
    onCreate: ({ editor }) => {
      synced.current = { items: syncedOf(editor.state.doc), gen };
    },
    onUpdate: ({ transaction }) => {
      if (transaction.getMeta(SYNC)) return;
      dirty.current = true;
      schedule();
    },
    onBlur: () => commit(),
    onSelectionUpdate: ({ editor }) => report(editor.state),
    onTransaction: ({ editor }) => report(editor.state),
  });

  function report(state: EditorState) {
    props.current.onMarks?.(marksAt(state.selection.$from.marks(), state));
    const node = state.selection.$from.node(1);
    props.current.onCaret?.(node?.type.name === "paragraph" ? { id: node.attrs.blockId, role: node.attrs.role, align: node.attrs.align ?? undefined, list: node.attrs.list ?? undefined } : null);
  }

  /**
   * Tab / Shift+Tab: the list paragraphs in the selection one level in or out. Elsewhere Tab is a tab
   * character (Word's); Shift+Tab does nothing (it doesn't leave the editor either).
   */
  function listLevel(by: 1 | -1): boolean {
    if (!editor || !editor.isEditable) return false;
    const { from, to } = editor.state.selection;
    const lists: { id: string | null; level: number }[] = [];
    editor.state.doc.nodesBetween(from, to, (node) => {
      if (node.type.name === "paragraph" && node.attrs.list) lists.push({ id: node.attrs.blockId, level: node.attrs.list.level });
      return false;
    });
    if (!lists.length) {
      if (by === 1) editor.commands.insertContent("\t");
      return true;
    }
    // New paragraphs get their block ids when handed over: then the ids are those of the selection.
    const ids = selectedParagraphs();
    const levels = new Map<string, number>();
    editor.state.doc.nodesBetween(editor.state.selection.from, editor.state.selection.to, (node) => {
      if (node.type.name === "paragraph" && node.attrs.list && node.attrs.blockId) levels.set(node.attrs.blockId, node.attrs.list.level);
      return false;
    });
    const ops: WordOp[] = ids.flatMap((id) => {
      const level = levels.get(id);
      if (level === undefined) return [];
      const next = Math.min(8, Math.max(0, level + by));
      return next === level ? [] : [{ kind: "style" as const, ids: [id], level: next }];
    });
    if (ops.length) props.current.onEdit(ops, by === 1 ? "增加列表级别" : "减少列表级别", synced.current.gen);
    return true;
  }

  /** The paragraphs in the selection, by block id (handing over first, so new paragraphs have one). */
  function selectedParagraphs(): string[] {
    if (!editor) return [];
    commit();
    const { from, to } = editor.state.selection;
    const out: string[] = [];
    editor.state.doc.nodesBetween(from, to, (node) => {
      if (node.type.name === "paragraph" && node.attrs.blockId) out.push(node.attrs.blockId);
      return false;
    });
    return out;
  }

  function schedule() {
    clearTimeout(timer.current);
    timer.current = setTimeout(() => commit(), COMMIT_AFTER_MS);
  }

  /** Hand over the difference between the editor and the draft; new paragraphs get their block ids. */
  function commit() {
    clearTimeout(timer.current);
    if (!editor || editor.isDestroyed || !dirty.current) return;
    // An input method still composing: its letters aren't the text yet.
    if (editor.view.composing) return schedule();
    const doc = editor.state.doc;
    const { ops, ids } = diffDoc(synced.current.items, itemsOf(doc), newPrefix);
    const tr = editor.state.tr;
    doc.forEach((node, pos, k) => {
      const id = ids[k];
      if (id && node.attrs.blockId !== id) tr.setNodeMarkup(pos, undefined, { ...node.attrs, blockId: id });
    });
    if (tr.docChanged) editor.view.dispatch(tr.setMeta(SYNC, true).setMeta("addToHistory", false));
    dirty.current = false;
    synced.current = { items: syncedOf(editor.state.doc), gen: synced.current.gen };
    if (ops.length) props.current.onEdit(ops, "编辑文字", synced.current.gen);
  }
  const commitRef = useRef(commit);
  commitRef.current = commit;
  const selectedParagraphsRef = useRef(selectedParagraphs);
  selectedParagraphsRef.current = selectedParagraphs;

  // Not editable for a while (the AI, an undo, a save…): what's typed goes first. Editable again: the
  // editor's history starts again, its steps were made on content that may since have changed.
  const wasEditable = useRef(editable);
  useEffect(() => {
    if (!editor || editor.isDestroyed || wasEditable.current === editable) return;
    wasEditable.current = editable;
    if (!editable) commitRef.current();
    else restart(editor.view, editor.state.doc, editor.state.selection);
    editor.setEditable(editable, false);
  }, [editor, editable]);
  useEffect(() => () => commitRef.current(), []);

  // New blocks: hand over what's pending first (its ops make the next blocks), then follow them.
  useEffect(() => {
    if (!editor || editor.isDestroyed) return;
    if (dirty.current) return commitRef.current();
    if (editor.view.composing) {
      const t = setTimeout(() => setRetry((n) => n + 1), 300);
      return () => clearTimeout(t);
    }
    follow(editor.view, blocks);
    synced.current = { items: syncedOf(editor.state.doc), gen };
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [editor, blocks, gen, retry]);

  useEffect(() => {
    if (!editor || !onReady) return;
    onReady({
      toggle: (mark) => editor.chain().focus().toggleMark(mark).run(),
      setStyle: (attrs) => editor.chain().focus().setMark("wordStyle", attrs).run(),
      setLink: (url) => setLink(editor, url),
      commit: () => commitRef.current(),
      selectedParagraphs: () => selectedParagraphsRef.current(),
    });
    return () => onReady(null);
  }, [editor, onReady]);

  // The Edit menu (⌘Z…): the editor's own history first, then the draft's.
  const box = useRef<HTMLDivElement>(null);
  useEffect(() => {
    const el = box.current;
    if (!el || !editor) return;
    const onCommand = (e: Event) => {
      const cmd = (e as CustomEvent<string>).detail;
      if (cmd === "undo" || cmd === "redo") {
        if (cmd === "undo" ? editor.can().undo() : editor.can().redo()) return void editor.commands[cmd]();
        commitRef.current();
        return props.current.onHistory?.(cmd);
      }
      if (cmd === "selectAll") editor.commands.selectAll();
      else document.execCommand(cmd);
    };
    el.addEventListener(EDIT_COMMAND_EVENT, onCommand);
    return () => el.removeEventListener(EDIT_COMMAND_EVENT, onCommand);
  }, [editor]);

  return (
    <div ref={box} {...{ [EDITOR_ATTR]: "" }}>
      {/* Node views are rendered inside EditorContent: the tables get the cell editor from the context. */}
      <CellContext.Provider value={{ render: renderCell, editing: editingTable }}>
        <EditorContent editor={editor} className="[&_.ProseMirror]:outline-none" />
      </CellContext.Provider>
    </div>
  );
}

// ---- schema ----

/** A paragraph of the document: its block id and the paragraph formatting the preview shows. */
const WordParagraph = Node.create({
  name: "paragraph",
  priority: 1000,
  group: "block",
  content: "inline*",
  addAttributes: () => ({
    // Never from pasted HTML (it would be a second copy of the block), not carried to the half Enter splits off.
    blockId: { default: null, keepOnSplit: false, parseHTML: () => null, renderHTML: (a) => (a.blockId ? { "data-block-id": a.blockId } : {}) },
    role: { default: "p", parseHTML: () => "p", renderHTML: () => ({}) },
    align: { default: null, parseHTML: () => null, renderHTML: () => ({}) },
    list: { default: null, parseHTML: () => null, renderHTML: () => ({}) },
  }),
  parseHTML: () => [{ tag: "p" }],
  renderHTML: ({ node, HTMLAttributes }) => {
    const list = node.attrs.list as ListInfo | null;
    return [
      "p",
      mergeAttributes(HTMLAttributes, {
        class: cn(paraClass({ role: node.attrs.role, align: node.attrs.align ?? undefined }), list && "relative"),
        ...(list ? { style: `padding-left: ${list.level * 1.5 + 1.75}rem` } : {}),
      }),
      0,
    ];
  },
});

/** A block the editor can't edit (table, locked paragraph, content control…): shown as the preview draws it. */
const WordBlockNode = Node.create<{ store: () => Store }>({
  name: "wordBlock",
  group: "block",
  atom: true,
  selectable: true,
  draggable: false,
  addOptions: () => ({ store: () => ({ blocks: new Map(), runs: new Map(), images: {}, numbers: new Map() }) }),
  addAttributes: () => ({
    blockId: { default: null, parseHTML: () => null, renderHTML: (a) => ({ "data-block-id": a.blockId }) },
    /** Changes when the block does, so the view draws it again. */
    sig: { default: "", parseHTML: () => "", renderHTML: () => ({}) },
  }),
  parseHTML: () => [],
  renderHTML: ({ HTMLAttributes }) => ["div", HTMLAttributes],
  addNodeView() {
    return ReactNodeViewRenderer(BlockAtom, {
      // A cell editor inside is an editor of its own: its keys, clipboard and selection aren't the document's.
      // A press in a cell opens that editor (DocxPreview): the document mustn't select the table for it.
      stopEvent: ({ event }) => inCellEditor(event.target) || (event.type === "mousedown" && inCell(event.target)),
      // The caret put in a cell by a click isn't the document's (it would take it for the table selected).
      ignoreMutation: ({ mutation }) => (mutation.type === "selection" ? inCell(mutation.target) : true),
    });
  },
});

// `Node` here is TipTap's: the DOM's is globalThis.Node.
const elementOf = (target: EventTarget | globalThis.Node | null) =>
  target instanceof Element ? target : target instanceof globalThis.Node ? target.parentElement : null;
const inCellEditor = (target: EventTarget | globalThis.Node | null) => !!elementOf(target)?.closest(`[${CELL_EDITOR_ATTR}]`);
const inCell = (target: EventTarget | globalThis.Node | null) => !!elementOf(target)?.closest("td");

/**
 * A selected table (or other block) isn't replaced by what's typed or pasted, as ProseMirror would:
 * one key would delete the whole table. It goes with Backspace / Delete, or the table menu.
 */
const KeepBlocks = Extension.create({
  name: "wordKeepBlocks",
  addProseMirrorPlugins: () => {
    const blockSelected = (state: EditorState) => state.selection instanceof NodeSelection && state.selection.node.type.name === "wordBlock";
    return [
      new Plugin({
        key: new PluginKey("wordKeepBlocks"),
        props: {
          handleTextInput: (view) => blockSelected(view.state),
          handlePaste: (view) => blockSelected(view.state),
          handleDrop: (view) => blockSelected(view.state),
          // A printable key, or text the browser is about to insert (an input method, dictation…).
          handleKeyDown: (view, e) => blockSelected(view.state) && e.key.length === 1 && !e.metaKey && !e.ctrlKey,
          handleDOMEvents: {
            beforeinput: (view, e) => {
              if (!blockSelected(view.state) || !e.inputType.startsWith("insert")) return false;
              e.preventDefault();
              return true;
            },
          },
        },
      }),
    ];
  },
});

function BlockAtom({ node, selected, extension }: NodeViewProps) {
  const store = (extension.options as { store: () => Store }).store();
  const { render, editing } = useContext(CellContext);
  const id = node.attrs.blockId as string;
  const block = store.blocks.get(id);
  const cellContent: CellContent | undefined = block?.type === "table" && render ? (r, c) => render(id, r, c) : undefined;
  return (
    // Selected by a click in a cell for its editor: that isn't the table selected (to delete it).
    <NodeViewWrapper data-block-id={id} className={cn("rounded-sm", selected && editing !== id && "ring-2 ring-primary/60")} contentEditable={false}>
      {block && !(block.type === "opaque" && block.hidden) ? <BlockView block={block} images={store.images} numbers={store.numbers} cellContent={cellContent} /> : null}
    </NodeViewWrapper>
  );
}

/** List numbers and bullets before list paragraphs, counted from the editor's paragraphs (new ones included). */
const ListMarkers = Extension.create({
  name: "wordListMarkers",
  addProseMirrorPlugins: () => [
    new Plugin({
      key: new PluginKey("wordListMarkers"),
      props: {
        decorations: (state) => {
          const items: { pos: number; list: ListInfo }[] = [];
          state.doc.forEach((node, pos) => {
            if (node.type.name === "paragraph" && node.attrs.list) items.push({ pos, list: node.attrs.list });
          });
          if (!items.length) return null;
          const numbers = listNumbers(items.map((x) => ({ type: "p", id: String(x.pos), role: "p", runs: [], list: x.list })));
          return DecorationSet.create(
            state.doc,
            items.map(({ pos, list }) => {
              const text = numbers.get(String(pos)) ?? "•";
              return Decoration.widget(
                pos + 1,
                () => {
                  const el = document.createElement("span");
                  el.textContent = text;
                  el.contentEditable = "false";
                  el.className = "absolute text-muted-foreground tabular-nums select-none";
                  el.style.left = `${list.level * 1.5 + 0.25}rem`;
                  return el;
                },
                { side: -1, key: `${text}@${list.level}`, ignoreSelection: true },
              );
            }),
          );
        },
      },
    }),
  ],
});

// ---- blocks <-> editor ----

const isEditable = (b: WordBlock): b is Para => b.type === "p" && !b.locked;

/** What of a block the atom shows; ids and positions in the file aside (they change when the edits are saved). */
function signature(b: WordBlock): string {
  const json = JSON.stringify(b, (k, v) => (k === "id" || k === "o" || k === "tpl" ? undefined : v));
  let h = 0;
  for (let i = 0; i < json.length; i++) h = (Math.imul(h, 31) + json.charCodeAt(i)) | 0;
  return `${json.length}:${h >>> 0}`;
}

function nodeFor(b: WordBlock): JSONContent {
  if (!isEditable(b)) return { type: "wordBlock", attrs: { blockId: b.id, sig: signature(b) } };
  const content = paraContent(b);
  return {
    type: "paragraph",
    attrs: { blockId: b.id, role: b.role, align: b.align ?? null, list: b.list ? { ordered: b.list.ordered, level: b.list.level, ...(b.list.numId ? { numId: b.list.numId } : {}) } : null },
    ...(content.length ? { content } : {}),
  };
}

function toDoc(blocks: WordBlock[]): JSONContent {
  const content = blocks.map(nodeFor);
  return { type: "doc", content: content.length ? content : [{ type: "paragraph" }] };
}

/** The editor's top-level items, one per node. */
function itemsOf(doc: PmNode): DocItem[] {
  const out: DocItem[] = [];
  doc.forEach((node) => {
    const id = (node.attrs.blockId as string | null) ?? null;
    if (node.type.name === "paragraph") out.push({ id, kind: "p", units: paraUnitsOf(node.toJSON() as JSONContent) });
    else out.push({ id, kind: "atom" });
  });
  return out;
}

/** The items as the draft has them: those with a block (a node without one is a paragraph not handed over yet). */
const syncedOf = (doc: PmNode): SyncedItem[] => itemsOf(doc).filter((x): x is SyncedItem => x.id !== null);

type View = { state: EditorState; dispatch: (tr: Transaction) => void; updateState: (s: EditorState) => void };

/** `doc` in a new editor state (no history: its steps would undo into other content), the caret where it was. */
function restart(view: View, doc: PmNode, from: Selection) {
  const { state } = view;
  const { $from } = from;
  const index = $from.index(0);
  const id = state.doc.maybeChild(index)?.attrs.blockId as string | null | undefined;
  const offset = $from.depth ? $from.parentOffset : 0;
  // The caret's paragraph: by id, else by position; as far into it as before.
  let k = -1;
  doc.forEach((n, _pos, i) => {
    if (k < 0 && id && n.attrs.blockId === id) k = i;
  });
  if (k < 0) k = Math.min(index, doc.childCount - 1);
  let pos = 0;
  for (let i = 0; i < k; i++) pos += doc.child(i).nodeSize;
  const target = doc.child(k);
  const caret = target.isTextblock ? pos + 1 + Math.min(offset, target.content.size) : pos;
  view.updateState(EditorState.create({ schema: state.schema, doc, plugins: state.plugins, selection: TextSelection.near(doc.resolve(caret)) }));
}

/**
 * Show `blocks`. The same blocks (by kind, in the same number): what differs (ids, paragraph
 * formatting, a paragraph's content as the draft wrote it back) is changed in place, the caret and
 * the editor's history kept. Otherwise (blocks added or removed elsewhere: an undo, the AI, a refused
 * edit…) the content is replaced, the caret kept in its paragraph.
 */
function follow(view: View, blocks: WordBlock[]) {
  const { state } = view;
  const schema = state.schema;
  const want = toDoc(blocks).content!.map((json) => schema.nodeFromJSON(json));
  const doc = state.doc;
  if (doc.childCount !== want.length || want.some((w, k) => doc.child(k).type !== w.type)) {
    return restart(view, schema.topNodeType.create(null, want), state.selection);
  }
  const tr = state.tr;
  const starts: number[] = [];
  doc.forEach((_n, pos) => starts.push(pos));
  const { $from } = state.selection;
  const caretIndex = $from.index(0);
  const caretOffset = $from.depth ? $from.parentOffset : 0;
  let caretMoved = false;
  // From the end: changing a node leaves the positions of those before it as they were.
  for (let k = want.length - 1; k >= 0; k--) {
    const node = doc.child(k);
    const w = want[k]!;
    const pos = starts[k]!;
    if (JSON.stringify(node.attrs) !== JSON.stringify(w.attrs)) tr.setNodeMarkup(pos, undefined, w.attrs);
    if (node.type.name === "paragraph" && !node.content.eq(w.content)) {
      tr.replaceWith(pos + 1, pos + 1 + node.content.size, w.content);
      if (k === caretIndex) caretMoved = true;
    }
  }
  if (!tr.docChanged) return;
  // The caret's paragraph was rewritten: the caret stays as far into it as it was.
  if (caretMoved && state.selection.empty) {
    let pos = 0;
    for (let i = 0; i < caretIndex; i++) pos += tr.doc.child(i).nodeSize;
    const para = tr.doc.child(caretIndex);
    tr.setSelection(TextSelection.near(tr.doc.resolve(pos + 1 + Math.min(caretOffset, para.content.size))));
  }
  view.dispatch(tr.setMeta(SYNC, true).setMeta("addToHistory", false));
}
