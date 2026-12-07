import { Extension, type JSONContent } from "@tiptap/core";
import Bold from "@tiptap/extension-bold";
import Document from "@tiptap/extension-document";
import HardBreak from "@tiptap/extension-hard-break";
import Italic from "@tiptap/extension-italic";
import Paragraph from "@tiptap/extension-paragraph";
import Strike from "@tiptap/extension-strike";
import Text from "@tiptap/extension-text";
import Underline from "@tiptap/extension-underline";
import { UndoRedo } from "@tiptap/extensions";
import { EditorContent, useEditor } from "@tiptap/react";
import { useEffect, useRef } from "react";
import type { Para } from "../../../agent/lib/formats/word/model";
import { editMarks, type EditMarks, type EditUnit, paraUnits } from "../../../agent/lib/formats/word/text";
import { CELL_EDITOR_ATTR, EDIT_COMMAND_EVENT, EDITOR_ATTR } from "./wordEditorDom";
import { inlineRuns, marksAt, marksFor, normalizeUnits, paraContent, paraUnitsOf, type CaretMarks, setLink, WordInline, WordLink, WordStyle } from "./wordSchema";

/** What the toolbar can do to the open cell editor. */
export type WordCellHandle = {
  toggle(mark: "bold" | "italic" | "underline" | "strike"): void;
  /** Set (a value) or clear (null) the color, highlight or size of the selection. */
  setStyle(attrs: { color?: string | null; highlight?: string | null; size?: number | null; font?: string | null }): void;
  /** Link the selection (or the link at the caret) to an address; null: take the link off. */
  setLink(url: string | null): void;
  /** Drop what hasn't been handed over (the table is being changed or deleted). */
  discard(): void;
  /** Hand the text over now. */
  commit(): void;
};

/** Where Tab / Shift+Tab / ↑ / ↓ take the caret from a cell. */
export type CellMove = "next" | "prev" | "up" | "down";

/** How long typing pauses before the text is handed over (the file is written later, see drafts-worker). */
const COMMIT_AFTER_MS = 600;

/**
 * Editor for the paragraphs of one table cell, opened in place inside the document editor's table
 * (WordDocEditor). Text keeps the formatting the editor doesn't know (fonts, character styles…)
 * through the draft engine, which matches characters by diff, so the editor only tracks what can be
 * changed here.
 */
export default function WordCellEditor({
  paras,
  images,
  at,
  onCommit,
  onClose,
  onMove,
  onReady,
  onMarks,
  typedAhead,
}: {
  paras: Para[];
  images: Record<string, string>;
  /** Where the user clicked: the caret starts there. */
  at?: { x: number; y: number };
  /** The content changed (typing paused, or the editor is closing). */
  onCommit: (units: EditUnit[][]) => void;
  /** Escape. */
  onClose: () => void;
  /** Go to another cell (false: there's none that way). */
  onMove?: (dir: CellMove) => boolean;
  onReady?: (handle: WordCellHandle | null) => void;
  /** Formatting at the caret / selection, for the toolbar. */
  onMarks?: (marks: CaretMarks) => void;
  /** Text typed after the click, before the editor was ready: inserted at the caret. */
  typedAhead?: () => string;
}) {
  /** The content last handed over (or loaded): equal content isn't handed over again. */
  const committed = useRef(JSON.stringify(paras.map((p) => normalizeUnits(paraUnits(p)))));
  /** Set when what's typed must not be handed over any more. */
  const done = useRef(false);
  const timer = useRef<ReturnType<typeof setTimeout>>(undefined);
  const props = useRef({ onCommit, onClose, onMove, onMarks });
  props.current = { onCommit, onClose, onMove, onMarks };

  const runs = inlineRuns(paras);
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
      WordLink,
      WordInline.configure({ runs: () => runs, images: () => images }),
      Extension.create({
        name: "wordCellKeys",
        addKeyboardShortcuts: () => ({
          Escape: () => (props.current.onClose(), true),
          // Tab never leaves the table (nor types a tab): it goes from cell to cell, as in Word.
          Tab: () => (props.current.onMove?.("next"), true),
          "Shift-Tab": () => (props.current.onMove?.("prev"), true),
          // ↑ on the cell's first line / ↓ on its last: the cell above / below.
          ArrowUp: ({ editor }) => {
            const { selection } = editor.state;
            if (!selection.empty || selection.$from.index(0) !== 0 || !editor.view.endOfTextblock("up")) return false;
            return props.current.onMove?.("up") ?? false;
          },
          ArrowDown: ({ editor }) => {
            const { selection, doc } = editor.state;
            if (!selection.empty || selection.$from.index(0) !== doc.childCount - 1 || !editor.view.endOfTextblock("down")) return false;
            return props.current.onMove?.("down") ?? false;
          },
        }),
      }),
    ],
    content: toDoc(paras),
    editorProps: {
      // A copied object would be a second copy of the same image or footnote: paste it as text.
      transformPastedHTML: (html) => html.replace(/data-word-inline=/g, "data-pasted-inline="),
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
    const units = (editor.getJSON().content ?? []).map(paraUnitsOf);
    const key = JSON.stringify(units);
    if (key === committed.current) return;
    committed.current = key;
    props.current.onCommit(units);
  }
  const commitRef = useRef(commit);
  commitRef.current = commit;
  // Closing hands over what's left (the editor is gone by the time a blur would).
  useEffect(() => () => commitRef.current(), []);

  // The caret starts where the user clicked (the editor renders where the text was).
  useEffect(() => {
    if (!editor) return;
    const id = requestAnimationFrame(() => {
      const pos = at ? editor.view.posAtCoords({ left: at.x, top: at.y })?.pos : undefined;
      editor.commands.focus(pos ?? "end");
      // An empty paragraph: typing takes the formatting of its mark, as in Word.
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
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [editor, at]);

  useEffect(() => {
    if (!editor || !onReady) return;
    onReady({
      toggle: (mark) => editor.chain().focus().toggleMark(mark).run(),
      setStyle: (attrs) => editor.chain().focus().setMark("wordStyle", attrs).run(),
      setLink: (url) => setLink(editor, url),
      commit: () => commitRef.current(),
      discard: () => {
        clearTimeout(timer.current);
        done.current = true;
      },
    });
    return () => onReady(null);
  }, [editor, onReady]);

  // The Edit menu (⌘Z…) reaches the editor through an event: ProseMirror keeps its own history.
  const box = useRef<HTMLDivElement>(null);
  useEffect(() => {
    const el = box.current;
    if (!el || !editor) return;
    const onCommand = (e: Event) => {
      e.stopPropagation(); // not the document editor's too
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
    <div ref={box} {...{ [EDITOR_ATTR]: "", [CELL_EDITOR_ATTR]: "" }}>
      <EditorContent
        editor={editor}
        // Each paragraph as the preview draws cell paragraphs (spacing included, so the text doesn't move).
        className="[&_.ProseMirror]:outline-none [&_.ProseMirror_p]:my-1.5 [&_.ProseMirror_p]:break-words [&_.ProseMirror_p]:whitespace-pre-wrap"
      />
    </div>
  );
}

function toDoc(paras: Para[]): JSONContent {
  return {
    type: "doc",
    content: paras.map((p) => {
      const content = paraContent(p);
      return { type: "paragraph", ...(content.length ? { content } : {}) };
    }),
  };
}
