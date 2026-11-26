import { Extension, type JSONContent, Mark, Node } from "@tiptap/core";
import Bold from "@tiptap/extension-bold";
import Document from "@tiptap/extension-document";
import HardBreak from "@tiptap/extension-hard-break";
import Italic from "@tiptap/extension-italic";
import Paragraph from "@tiptap/extension-paragraph";
import Text from "@tiptap/extension-text";
import { UndoRedo } from "@tiptap/extensions";
import { EditorContent, NodeViewWrapper, type NodeViewProps, ReactNodeViewRenderer, useEditor } from "@tiptap/react";
import { type CSSProperties, useEffect, useMemo, useRef } from "react";
import { cn } from "@/lib/utils";
import { type InlineRun, isInline, isText, type Marks, type Para } from "../../../agent/lib/formats/word/model";
import { type EditUnit, paraUnits } from "../../../agent/lib/formats/word/text";
import { EDITOR_ATTR, InlineView, listIndent, markStyle, paraClass } from "./DocxPreview";

/**
 * In-place editor for one paragraph, or the paragraphs of one table cell. Text keeps its
 * formatting through the draft engine (characters are matched by diff), so the editor only
 * tracks what the user can change here: text, paragraph breaks, line breaks, bold and italic.
 * Other formatting (color, size…) is shown but not editable.
 */
export default function WordBlockEditor({
  paras,
  images,
  marker,
  at,
  onSave,
  onCancel,
}: {
  paras: Para[];
  images: Record<string, string>;
  /** List number or bullet shown before a list paragraph. */
  marker?: string;
  /** Where the user double-clicked: the caret starts there. */
  at?: { x: number; y: number };
  /** Resolves true when saved (the editor then closes). */
  onSave: (units: EditUnit[][]) => Promise<boolean>;
  onCancel: () => void;
}) {
  const first = paras[0]!;
  const original = useMemo(() => JSON.stringify(paras.map((p) => normalize(paraUnits(p)))), [paras]);
  const saving = useRef(false);
  const actions = useRef({ save: async () => {}, cancel: () => {} });

  const editor = useEditor({
    extensions: [
      Document,
      Paragraph.configure({ HTMLAttributes: { class: paraClass(first) } }),
      Text,
      // No markdown-style input rules: typing ** or * stays literal.
      Bold.extend({ addInputRules: () => [], addPasteRules: () => [] }),
      Italic.extend({ addInputRules: () => [], addPasteRules: () => [] }),
      HardBreak.configure({ keepMarks: true }),
      UndoRedo,
      Look,
      WordInline.configure({ runs: inlineRuns(paras), images }),
      Extension.create({
        name: "wordEditorKeys",
        addKeyboardShortcuts: () => ({
          "Mod-Enter": () => (void actions.current.save(), true),
          Escape: () => (actions.current.cancel(), true),
        }),
      }),
    ],
    content: toDoc(paras),
    onBlur: () => {
      // Switching to another app isn't leaving the editor.
      if (document.hasFocus()) void actions.current.save();
    },
  });

  actions.current = {
    save: async () => {
      if (saving.current || !editor) return;
      const units = fromDoc(editor.getJSON());
      if (JSON.stringify(units) === original) return onCancel();
      saving.current = true;
      const ok = await onSave(units);
      saving.current = false;
      if (!ok && !editor.isDestroyed) editor.commands.focus();
    },
    cancel: onCancel,
  };

  // Put the caret where the user double-clicked (the editor renders where the text was).
  useEffect(() => {
    if (!editor) return;
    const id = requestAnimationFrame(() => {
      const pos = at ? editor.view.posAtCoords({ left: at.x, top: at.y })?.pos : undefined;
      editor.commands.focus(pos ?? "end");
    });
    return () => cancelAnimationFrame(id);
  }, [editor, at]);

  return (
    <div {...{ [EDITOR_ATTR]: "" }} className="relative">
      <div
        className={cn("rounded-sm ring-2 ring-primary/40 ring-offset-4 ring-offset-background", first.list && "flex gap-2")}
        style={first.list ? listIndent(first) : undefined}
      >
        {first.list && marker && <span className="mt-1.5 shrink-0 text-muted-foreground tabular-nums select-none">{marker}</span>}
        <EditorContent editor={editor} className="min-w-0 flex-1 [&_.ProseMirror]:outline-none" />
      </div>
      <div className="mt-2 mb-1 truncate text-right text-[11px] leading-4 text-muted-foreground select-none">
        回车分段 · ⇧回车换行 · ⌘B 粗体 · ⌘I 斜体 · ⌘回车保存 · Esc 取消
      </div>
    </div>
  );
}

// ---- schema ----

/** Formatting the editor shows but doesn't edit (color, size, underline…). Typed text continues it. */
const Look = Mark.create({
  name: "look",
  addAttributes: () => ({ style: { default: null } }),
  parseHTML: () => [],
  renderHTML: ({ HTMLAttributes }) => ["span", { style: HTMLAttributes.style }, 0],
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

function lookStyle(m: Marks): string | null {
  const { fontWeight: _w, fontStyle: _s, ...rest } = markStyle(m);
  const css = Object.entries(rest as CSSProperties)
    .filter(([, v]) => v !== undefined && v !== "")
    .map(([k, v]) => `${k.replace(/[A-Z]/g, (c) => `-${c.toLowerCase()}`)}: ${v}`)
    .join("; ");
  return css || null;
}

function toDoc(paras: Para[]): JSONContent {
  return {
    type: "doc",
    content: paras.map((p) => {
      const content: JSONContent[] = [];
      for (const r of p.runs) {
        if (isInline(r)) content.push({ type: "wordInline", attrs: { label: r.inline } });
        else if (isText(r)) {
          const marks = [
            ...(r.m.bold ? [{ type: "bold" }] : []),
            ...(r.m.italic ? [{ type: "italic" }] : []),
            ...(lookStyle(r.m) ? [{ type: "look", attrs: { style: lookStyle(r.m) } }] : []),
          ];
          r.t.split("\n").forEach((t, k) => {
            if (k) content.push({ type: "hardBreak", ...(marks.length ? { marks } : {}) });
            if (t) content.push({ type: "text", text: t, ...(marks.length ? { marks } : {}) });
          });
        }
      }
      return { type: "paragraph", ...(content.length ? { content } : {}) };
    }),
  };
}

function fromDoc(doc: JSONContent): EditUnit[][] {
  return (doc.content ?? []).map((para) => {
    const units: EditUnit[] = [];
    for (const n of para.content ?? []) {
      if (n.type === "wordInline") units.push({ inline: String(n.attrs?.label ?? "") });
      else if (n.type === "hardBreak" || n.type === "text") {
        const has = (type: string) => !!n.marks?.some((m) => m.type === type);
        units.push({ t: n.type === "text" ? (n.text ?? "") : "\n", ...(has("bold") ? { b: true } : {}), ...(has("italic") ? { i: true } : {}) });
      }
    }
    return normalize(units);
  });
}

/** Adjacent text with the same bold/italic merged, empty text dropped (so equal content compares equal). */
function normalize(units: EditUnit[]): EditUnit[] {
  const out: EditUnit[] = [];
  for (const u of units) {
    if ("t" in u && !u.t) continue;
    const last = out.at(-1);
    if (last && "t" in last && "t" in u && !!last.b === !!u.b && !!last.i === !!u.i) last.t += u.t;
    else out.push({ ...u });
  }
  return out;
}
