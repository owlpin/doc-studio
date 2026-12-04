import { type JSONContent, Mark, Node } from "@tiptap/core";
import { NodeViewWrapper, type NodeViewProps, ReactNodeViewRenderer } from "@tiptap/react";
import { cn } from "@/lib/utils";
import { type InlineRun, isInline, type Para } from "../../../agent/lib/formats/word/model";
import { EDIT_MARKS, type EditMarks, type EditUnit, paraUnits } from "../../../agent/lib/formats/word/text";
import { InlineView, markStyle } from "./DocxPreview";

/**
 * The pieces of the Word editors' schema both share: the paragraph editor (one paragraph or cell,
 * WordBlockEditor) and the whole-document editor (WordDocEditor).
 */

/** Color, highlight and size of the text (bold, italic, underline and strike have their own marks). */
export const WordStyle = Mark.create({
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

/**
 * Where an object's run and the images come from. Functions, not values: the whole-document editor's
 * objects change as the document does (options are fixed when the editor starts).
 */
export type InlineSource = { runs: () => Map<string, InlineRun>; images: () => Record<string, string> };

/** An image, footnote, field… kept as one uneditable piece; deleting it deletes the object. */
export const WordInline = Node.create<InlineSource>({
  name: "wordInline",
  group: "inline",
  inline: true,
  atom: true,
  selectable: true,
  addOptions: () => ({ runs: () => new Map(), images: () => ({}) }),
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
  const src = extension.options as InlineSource;
  const run = src.runs().get(node.attrs.label as string);
  return (
    <NodeViewWrapper as="span" className={cn("rounded-sm", selected && "ring-2 ring-primary/60")}>
      {run ? <InlineView run={run} images={src.images()} /> : <span className="rounded bg-muted px-1 text-xs">{node.attrs.label}</span>}
    </NodeViewWrapper>
  );
}

export function inlineRuns(paras: Para[]): Map<string, InlineRun> {
  return new Map(paras.flatMap((p) => p.runs.filter(isInline).map((r) => [r.inline, r] as const)));
}

// ---- model <-> editor content ----

export type PmMark = { type: string; attrs?: Record<string, unknown> };

export function marksFor(m: EditMarks = {}): PmMark[] {
  const out: PmMark[] = [];
  for (const k of ["bold", "italic", "underline", "strike"] as const) if (m[k]) out.push({ type: k });
  if (m.color || m.highlight || m.size) out.push({ type: "wordStyle", attrs: { color: m.color ?? null, highlight: m.highlight ?? null, size: m.size ?? null } });
  return out;
}

export function editMarksOf(marks: readonly PmMark[] | undefined): EditMarks {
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

type LiveMark = { type: { name: string }; attrs: Record<string, unknown> };

/** Formatting at the caret: the stored marks (set by a toolbar click with nothing selected), else those of the text. */
export function marksAt(marks: readonly LiveMark[], state: { storedMarks: readonly LiveMark[] | null }): EditMarks {
  return editMarksOf((state.storedMarks ?? marks).map((m) => ({ type: m.type.name, attrs: m.attrs })));
}

/** A paragraph's inline content for the editor. */
export function paraContent(p: Para): JSONContent[] {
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
  return content;
}

/** The units of an editor paragraph (its JSON). */
export function paraUnitsOf(para: JSONContent): EditUnit[] {
  const units: EditUnit[] = [];
  for (const n of para.content ?? []) {
    if (n.type === "wordInline") units.push({ inline: String(n.attrs?.label ?? "") });
    else if (n.type === "hardBreak" || n.type === "text") {
      const m = editMarksOf(n.marks as PmMark[] | undefined);
      units.push({ t: n.type === "text" ? (n.text ?? "") : "\n", ...(Object.keys(m).length ? { m } : {}) });
    }
  }
  return normalizeUnits(units);
}

const sameMarks = (a: EditMarks = {}, b: EditMarks = {}) => EDIT_MARKS.every((k) => (a[k] || undefined) === (b[k] || undefined));

/** Adjacent text with the same formatting merged, empty text dropped (so equal content compares equal). */
export function normalizeUnits(units: EditUnit[]): EditUnit[] {
  const out: EditUnit[] = [];
  for (const u of units) {
    if ("t" in u && !u.t) continue;
    const last = out.at(-1);
    if (last && "t" in last && "t" in u && sameMarks(last.m, u.m)) last.t += u.t;
    else out.push("t" in u ? { t: u.t, ...(u.m && Object.keys(u.m).length ? { m: { ...u.m } } : {}) } : { ...u });
  }
  return out;
}
