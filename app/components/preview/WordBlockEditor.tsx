import { Extension, type JSONContent, Mark, Node } from "@tiptap/core";
import Bold from "@tiptap/extension-bold";
import Document from "@tiptap/extension-document";
import HardBreak from "@tiptap/extension-hard-break";
import Italic from "@tiptap/extension-italic";
import Paragraph from "@tiptap/extension-paragraph";
import Strike from "@tiptap/extension-strike";
import Text from "@tiptap/extension-text";
import Underline from "@tiptap/extension-underline";
import { UndoRedo } from "@tiptap/extensions";
import type { Node as PmNode } from "@tiptap/pm/model";
import { EditorContent, NodeViewWrapper, type NodeViewProps, ReactNodeViewRenderer, useEditor } from "@tiptap/react";
import { useEffect, useRef } from "react";
import { cn } from "@/lib/utils";
import { type InlineRun, isInline, type Para } from "../../../agent/lib/formats/word/model";
import { EDIT_MARKS, editMarks, type EditMarks, type EditUnit, paraUnits } from "../../../agent/lib/formats/word/text";
import { InlineView, listIndent, markStyle, paraClass } from "./DocxPreview";
import { EDIT_COMMAND_EVENT, EDITOR_ATTR } from "./wordEditorDom";
import { asLines } from "./wordPaste";

/** What the toolbar can do to the open editor. */
export type WordEditorHandle = {
  toggle(mark: "bold" | "italic" | "underline" | "strike"): void;
  /** Set (a value) or clear (null) the color, highlight or size of the selection. */
  setStyle(attrs: { color?: string | null; highlight?: string | null; size?: number | null }): void;
  /** Drop what hasn't been handed over (the block is being deleted). */
  discard(): void;
  /** Hand the text over now. */
  commit(): void;
};

/** How long typing pauses before the text is handed over (the file is written later, see drafts-worker). */
const COMMIT_AFTER_MS = 600;

/**
 * In-place editor for one paragraph, or the paragraphs of one table cell. Text keeps the formatting
 * the editor doesn't know (fonts, character styles…) through the draft engine, which matches
 * characters by diff, so the editor only tracks what can be changed here.
 *
 * A paragraph editor holds exactly one paragraph: Enter, Backspace at the start and Delete at the end
 * are handed to the preview (`onSplit` / `onMergeBack` / `onMergeForward`), which turns them into one
 * change and opens the editor on the paragraph the caret lands in.
 */
export default function WordBlockEditor({
  paras,
  images,
  marker,
  at,
  offset,
  onCommit,
  onSplit,
  onMergeBack,
  onMergeForward,
  onClose,
  onReady,
  onMarks,
  typedAhead,
}: {
  paras: Para[];
  images: Record<string, string>;
  /** List number or bullet shown before a list paragraph. */
  marker?: string;
  /** Where the user clicked: the caret starts there. */
  at?: { x: number; y: number };
  /** Or this many characters into the paragraph (objects and line breaks count one). */
  offset?: number;
  /** The content changed (typing paused, or the editor is closing). */
  onCommit: (units: EditUnit[][]) => void;
  /** Enter in a paragraph editor: the text before and after the caret. */
  onSplit?: (before: EditUnit[], after: EditUnit[]) => void;
  /** Backspace at the start of the paragraph: join it to the one before. */
  onMergeBack?: (units: EditUnit[]) => void;
  /** Delete at the end of the paragraph: join the next one to it. */
  onMergeForward?: (units: EditUnit[]) => void;
  /** Escape. */
  onClose: () => void;
  onReady?: (handle: WordEditorHandle | null) => void;
  /** Formatting at the caret / selection, for the toolbar. */
  onMarks?: (marks: EditMarks) => void;
  /** Text typed after the click, before the editor was ready: inserted at the caret. */
  typedAhead?: () => string;
}) {
  const first = paras[0]!;
  const single = paras.length === 1 && !!onSplit;
  /** The content last handed over (or loaded): equal content isn't handed over again. */
  const committed = useRef(JSON.stringify(paras.map((p) => normalize(paraUnits(p)))));
  /** Set once the content went into a split or merge: closing must not hand it over again. */
  const done = useRef(false);
  const timer = useRef<ReturnType<typeof setTimeout>>(undefined);
  const props = useRef({ onCommit, onSplit, onMergeBack, onMergeForward, onClose, onMarks });
  props.current = { onCommit, onSplit, onMergeBack, onMergeForward, onClose, onMarks };

  const editor = useEditor({
    extensions: [
      Document,
      Paragraph,
      Text,
      // No markdown-style input rules: typing ** or ~~ stays literal.
      Bold.extend({ addInputRules: () => [], addPasteRules: () => [] }),
      Italic.extend({ addInputRules: () => [], addPasteRules: () => [] }),
      Underline.extend({ addInputRules: () => [], addPasteRules: () => [] }),
      Strike.extend({ addInputRules: () => [], addPasteRules: () => [] }),
      HardBreak.configure({ keepMarks: true }),
      UndoRedo,
      WordStyle,
      WordInline.configure({ runs: inlineRuns(paras), images }),
      Extension.create({
        name: "wordEditorKeys",
        // Before TipTap's own Enter / Backspace / Delete (which would split or clear inside the editor).
        priority: 1000,
        addKeyboardShortcuts: () => ({
          Escape: () => (props.current.onClose(), true),
          Enter: ({ editor }) => {
            const p = props.current;
            if (!single || !p.onSplit) return false;
            editor.commands.deleteSelection();
            const { doc, selection } = editor.state;
            const pos = selection.from;
            done.current = true;
            p.onSplit(unitsOf(doc.cut(0, pos)), unitsOf(doc.cut(pos)));
            return true;
          },
          Backspace: ({ editor }) => {
            const p = props.current;
            const { selection } = editor.state;
            if (!single || !p.onMergeBack || !selection.empty || selection.$from.parentOffset !== 0) return false;
            done.current = true;
            p.onMergeBack(unitsOf(editor.state.doc));
            return true;
          },
          Delete: ({ editor }) => {
            const p = props.current;
            const { selection } = editor.state;
            const $from = selection.$from;
            if (!single || !p.onMergeForward || !selection.empty || $from.parentOffset !== $from.parent.content.size) return false;
            done.current = true;
            p.onMergeForward(unitsOf(editor.state.doc));
            return true;
          },
        }),
      }),
    ],
    content: toDoc(paras),
    editorProps: {
      // A copied object would be a second copy of the same image or footnote: paste it as text.
      transformPastedHTML: (html) => html.replace(/data-word-inline=/g, "data-pasted-inline="),
      // A paragraph editor holds one paragraph (see above): pasted or dropped paragraphs become its
      // lines. As paragraphs they would be handed over, and inserted into the document, on every commit.
      transformPasted: (slice, view) => (single ? asLines(slice, view.state.schema.nodes.hardBreak) : slice),
    },
    onUpdate: () => {
      clearTimeout(timer.current);
      timer.current = setTimeout(function later() {
        // An input method still composing (pinyin not chosen yet): its letters aren't the text. Wait.
        if (editor?.view.composing) timer.current = setTimeout(later, COMMIT_AFTER_MS);
        else commit();
      }, COMMIT_AFTER_MS);
    },
    onBlur: () => commit(),
    onSelectionUpdate: ({ editor }) => props.current.onMarks?.(marksAt(editor.state.selection.$from.marks(), editor.state)),
    onTransaction: ({ editor }) => props.current.onMarks?.(marksAt(editor.state.selection.$from.marks(), editor.state)),
  });

  function commit() {
    clearTimeout(timer.current);
    if (!editor || editor.isDestroyed || done.current) return;
    const units = fromDoc(editor.getJSON());
    const key = JSON.stringify(units);
    if (key === committed.current) return;
    committed.current = key;
    props.current.onCommit(units);
  }
  const commitRef = useRef(commit);
  commitRef.current = commit;
  // Closing hands over what's left (the editor is gone by the time a blur would).
  useEffect(() => () => commitRef.current(), []);

  // The caret starts where the user clicked (the editor renders where the text was), or at `offset`.
  useEffect(() => {
    if (!editor) return;
    const id = requestAnimationFrame(() => {
      const pos = offset !== undefined ? Math.min(1 + offset, editor.state.doc.content.size - 1) : at ? editor.view.posAtCoords({ left: at.x, top: at.y })?.pos : undefined;
      editor.commands.focus(pos ?? "end");
      // An empty paragraph: typing takes the formatting of its mark (e.g. the text before Enter), as in Word.
      const { $from } = editor.state.selection;
      const mark = paras[$from.index(0)]?.mark;
      if (mark && !$from.parent.content.size) {
        const { schema } = editor.state;
        const stored = marksFor(editMarks(mark.m)).map((m) => schema.marks[m.type]!.create(m.attrs));
        if (stored.length) editor.view.dispatch(editor.state.tr.setStoredMarks(stored));
      }
      const typed = typedAhead?.();
      // insertText keeps the stored marks (insertContent would drop them).
      if (typed) editor.view.dispatch(editor.state.tr.insertText(typed));
    });
    return () => cancelAnimationFrame(id);
  }, [editor, at, offset]);

  useEffect(() => {
    if (!editor || !onReady) return;
    onReady({
      toggle: (mark) => editor.chain().focus().toggleMark(mark).run(),
      setStyle: (attrs) => editor.chain().focus().setMark("wordStyle", attrs).run(),
      commit: () => commitRef.current(),
      discard: () => {
        clearTimeout(timer.current);
        done.current = true;
      },
    });
    return () => onReady(null);
  }, [editor, onReady]);

  // The preview's Edit menu (⌘Z…) reaches the editor through an event: ProseMirror keeps its own history.
  const box = useRef<HTMLDivElement>(null);
  useEffect(() => {
    const el = box.current;
    if (!el || !editor) return;
    const onCommand = (e: Event) => {
      const cmd = (e as CustomEvent<string>).detail;
      if (cmd === "undo") editor.commands.undo();
      else if (cmd === "redo") editor.commands.redo();
      else if (cmd === "selectAll") editor.commands.selectAll();
      else document.execCommand(cmd);
    };
    el.addEventListener(EDIT_COMMAND_EVENT, onCommand);
    return () => el.removeEventListener(EDIT_COMMAND_EVENT, onCommand);
  }, [editor]);

  return (
    <div ref={box} {...{ [EDITOR_ATTR]: "" }} className="relative">
      <div
        // No frame: the text looks as it does in the page, the caret shows where the user is.
        className={cn(single && paraClass(first), single && first.list && "flex gap-2")}
        style={single && first.list ? listIndent(first) : undefined}
      >
        {single && first.list && marker && <span className="shrink-0 text-muted-foreground tabular-nums select-none">{marker}</span>}
        <EditorContent
          editor={editor}
          className={cn(
            "min-w-0 flex-1 [&_.ProseMirror]:outline-none",
            // Cell paragraphs: each as the preview draws them (spacing included, so the text doesn't move).
            !single && "[&_.ProseMirror_p]:my-1.5 [&_.ProseMirror_p]:break-words [&_.ProseMirror_p]:whitespace-pre-wrap",
          )}
        />
      </div>
    </div>
  );
}

// ---- schema ----

/** Color, highlight and size of the text (bold, italic, underline and strike have their own marks). */
const WordStyle = Mark.create({
  name: "wordStyle",
  addAttributes: () => ({ color: { default: null }, highlight: { default: null }, size: { default: null } }),
  parseHTML: () => [],
  renderHTML: ({ HTMLAttributes: a }) => {
    const css = markStyle({ color: a.color ?? undefined, highlight: a.highlight ?? undefined, size: a.size ?? undefined });
    const style = Object.entries(css)
      .filter(([, v]) => v !== undefined && v !== "")
      .map(([k, v]) => `${k.replace(/[A-Z]/g, (c) => `-${c.toLowerCase()}`)}: ${v}`)
      .join("; ");
    return ["span", style ? { style } : {}, 0];
  },
});

/** An image, footnote, field… kept as one uneditable piece; deleting it deletes the object. */
const WordInline = Node.create<{ runs: Map<string, InlineRun>; images: Record<string, string> }>({
  name: "wordInline",
  group: "inline",
  inline: true,
  atom: true,
  selectable: true,
  addOptions: () => ({ runs: new Map(), images: {} }),
  addAttributes: () => ({
    label: {
      default: "",
      parseHTML: (el) => el.getAttribute("data-word-inline"),
      renderHTML: (attrs) => ({ "data-word-inline": attrs.label }),
    },
  }),
  parseHTML: () => [{ tag: "span[data-word-inline]" }],
  renderHTML: ({ HTMLAttributes }) => ["span", HTMLAttributes],
  addNodeView() {
    return ReactNodeViewRenderer(InlineChip);
  },
});

function InlineChip({ node, selected, extension }: NodeViewProps) {
  const { runs, images } = extension.options as { runs: Map<string, InlineRun>; images: Record<string, string> };
  const run = runs.get(node.attrs.label as string);
  return (
    <NodeViewWrapper as="span" className={cn("rounded-sm", selected && "ring-2 ring-primary/60")}>
      {run ? <InlineView run={run} images={images} /> : <span className="rounded bg-muted px-1 text-xs">{node.attrs.label}</span>}
    </NodeViewWrapper>
  );
}

function inlineRuns(paras: Para[]): Map<string, InlineRun> {
  return new Map(paras.flatMap((p) => p.runs.filter(isInline).map((r) => [r.inline, r] as const)));
}

// ---- model <-> editor document ----

type PmMark = { type: string; attrs?: Record<string, unknown> };

function marksFor(m: EditMarks = {}): PmMark[] {
  const out: PmMark[] = [];
  for (const k of ["bold", "italic", "underline", "strike"] as const) if (m[k]) out.push({ type: k });
  if (m.color || m.highlight || m.size) out.push({ type: "wordStyle", attrs: { color: m.color ?? null, highlight: m.highlight ?? null, size: m.size ?? null } });
  return out;
}

function editMarksOf(marks: readonly PmMark[] | undefined): EditMarks {
  const m: EditMarks = {};
  for (const mark of marks ?? []) {
    if (mark.type === "bold" || mark.type === "italic" || mark.type === "underline" || mark.type === "strike") m[mark.type] = true;
    if (mark.type === "wordStyle") {
      const a = mark.attrs ?? {};
      if (a.color) m.color = String(a.color);
      if (a.highlight) m.highlight = String(a.highlight);
      if (a.size) m.size = Number(a.size);
    }
  }
  return m;
}

function marksAt(marks: readonly { type: { name: string }; attrs: Record<string, unknown> }[], state: { storedMarks: readonly { type: { name: string }; attrs: Record<string, unknown> }[] | null }) {
  return editMarksOf((state.storedMarks ?? marks).map((m) => ({ type: m.type.name, attrs: m.attrs })));
}

function toDoc(paras: Para[]): JSONContent {
  return {
    type: "doc",
    content: paras.map((p) => {
      const content: JSONContent[] = [];
      for (const u of paraUnits(p)) {
        if ("inline" in u) {
          content.push({ type: "wordInline", attrs: { label: u.inline } });
          continue;
        }
        const marks = marksFor(u.m);
        u.t.split("\n").forEach((t, k) => {
          if (k) content.push({ type: "hardBreak", ...(marks.length ? { marks } : {}) });
          if (t) content.push({ type: "text", text: t, ...(marks.length ? { marks } : {}) });
        });
      }
      return { type: "paragraph", ...(content.length ? { content } : {}) };
    }),
  };
}

function paraUnitsOf(para: JSONContent): EditUnit[] {
  const units: EditUnit[] = [];
  for (const n of para.content ?? []) {
    if (n.type === "wordInline") units.push({ inline: String(n.attrs?.label ?? "") });
    else if (n.type === "hardBreak" || n.type === "text") {
      const m = editMarksOf(n.marks as PmMark[] | undefined);
      units.push({ t: n.type === "text" ? (n.text ?? "") : "\n", ...(Object.keys(m).length ? { m } : {}) });
    }
  }
  return normalize(units);
}

function fromDoc(doc: JSONContent): EditUnit[][] {
  return (doc.content ?? []).map(paraUnitsOf);
}

/** The units of a one-paragraph document (or the first paragraph of a cut). */
function unitsOf(doc: PmNode): EditUnit[] {
  return fromDoc(doc.toJSON() as JSONContent).flat();
}

const sameMarks = (a: EditMarks = {}, b: EditMarks = {}) => EDIT_MARKS.every((k) => (a[k] || undefined) === (b[k] || undefined));

/** Adjacent text with the same formatting merged, empty text dropped (so equal content compares equal). */
function normalize(units: EditUnit[]): EditUnit[] {
  const out: EditUnit[] = [];
  for (const u of units) {
    if ("t" in u && !u.t) continue;
    const last = out.at(-1);
    if (last && "t" in last && "t" in u && sameMarks(last.m, u.m)) last.t += u.t;
    else out.push("t" in u ? { t: u.t, ...(u.m && Object.keys(u.m).length ? { m: { ...u.m } } : {}) } : { ...u });
  }
  return out;
}
