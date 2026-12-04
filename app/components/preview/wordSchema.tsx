import { type Editor, type JSONContent, Mark, Node } from "@tiptap/core";
import { NodeViewWrapper, type NodeViewProps, ReactNodeViewRenderer } from "@tiptap/react";
import { cn } from "@/lib/utils";
import { type InlineRun, isInline, type Para } from "../../../agent/lib/formats/word/model";
import { EDIT_MARKS, type EditMarks, type EditUnit, linkHref, paraUnits, urlLinkKey } from "../../../agent/lib/formats/word/text";
import { InlineView, markStyle } from "./DocxPreview";

/**
 * The pieces of the Word editors' schema both share:
 * the cell editor (WordCellEditor) and the document editor (WordDocEditor).
 */

/** Color, highlight, size and font of the text (bold, italic, underline and strike have their own marks). */
export const WordStyle = Mark.create({
  name: "wordStyle",
  addAttributes: () => ({ color: { default: null }, highlight: { default: null }, size: { default: null }, font: { default: null } }),
  parseHTML: () => [],
  renderHTML: ({ HTMLAttributes: a }) => {
    const css = markStyle({ color: a.color ?? undefined, highlight: a.highlight ?? undefined, size: a.size ?? undefined, font: a.font ?? undefined });
    const style = Object.entries(css)
      .filter(([, v]) => v !== undefined && v !== "")
      .map(([k, v]) => `${k.replace(/[A-Z]/g, (c) => `-${c.toLowerCase()}`)}: ${v}`)
      .join("; ");
    return ["span", style ? { style } : {}, 0];
  },
});

/**
 * The hyperlink text is in. `key`: the link as the document has it (see TextRun.link); `href`: where it
 * goes, for showing. Typing at its end doesn't extend it.
 */
export const WordLink = Mark.create({
  name: "wordLink",
  inclusive: false,
  addAttributes: () => ({ key: { default: null }, href: { default: "" } }),
  // Never from pasted HTML: a link of the document is its key, which a paste doesn't carry.
  parseHTML: () => [],
  renderHTML: ({ HTMLAttributes: a }) => ["a", { title: a.href || undefined, class: "cursor-text" }, 0],
});

/** Color Word gives hyperlinks (its Hyperlink style), for links made here. */
const LINK_COLOR = "0563C1";

/** What's typed in the link box as an address: a bookmark (#…), mail, or a web address (https:// added). */
export function normalizeUrl(input: string): string {
  const s = input.trim();
  if (!s || s.startsWith("#") || /^[a-z][a-z0-9+.-]*:/i.test(s)) return s;
  if (/^[^\s@/]+@[^\s@/]+\.[^\s@/]+$/.test(s)) return `mailto:${s}`;
  return `https://${s}`;
}

/**
 * Link the selection to `url` (null: take the link off the link at the caret or in the selection).
 * With nothing selected: the link at the caret gets the new address, or the address is typed as
 * linked text. Text linked here looks as Word makes it (blue, underlined).
 */
export function setLink(editor: Editor, url: string | null) {
  editor.chain().focus().extendMarkRange("wordLink").run();
  if (!url) return void editor.chain().unsetMark("wordLink").run();
  const href = normalizeUrl(url);
  const key = href.startsWith("#")
    ? JSON.stringify([
        ["w:anchor", href.slice(1)],
        ["w:history", "1"],
      ])
    : urlLinkKey(href);
  const relink = editor.isActive("wordLink");
  const { from, empty } = editor.state.selection;
  // insertText keeps the stored marks (the formatting of the text around).
  if (empty) {
    editor.view.dispatch(editor.state.tr.insertText(href));
    editor.commands.setTextSelection({ from, to: from + href.length });
  }
  const chain = editor.chain().setMark("wordLink", { key, href });
  if (!relink) chain.setMark("underline").setMark("wordStyle", { color: LINK_COLOR });
  chain.run();
  if (empty) editor.commands.setTextSelection(from + href.length);
}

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
  if (m.color || m.highlight || m.size || m.font)
    out.push({ type: "wordStyle", attrs: { color: m.color ?? null, highlight: m.highlight ?? null, size: m.size ?? null, font: m.font ?? null } });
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
      if (a.font) m.font = String(a.font);
    }
  }
  return m;
}

type LiveMark = { type: { name: string }; attrs: Record<string, unknown> };

/** What the toolbar shows of the text at the caret: its formatting, and where the link it's in goes. */
export type CaretMarks = EditMarks & { link?: string };

/** Formatting at the caret: the stored marks (set by a toolbar click with nothing selected), else those of the text. */
export function marksAt(marks: readonly LiveMark[], state: { storedMarks: readonly LiveMark[] | null }): CaretMarks {
  const live = (state.storedMarks ?? marks).map((m) => ({ type: m.type.name, attrs: m.attrs }));
  // The link of the text itself (a link mark isn't inclusive: at its end it isn't stored).
  const link = marks.find((m) => m.type.name === "wordLink");
  const m: CaretMarks = editMarksOf(live);
  if (link) m.link = String(link.attrs.href || "") || "（链接）";
  return m;
}

/** Link keys of a paragraph's text and where they go. */
function hrefs(p: Para): Map<string, string> {
  const out = new Map<string, string>();
  for (const r of p.runs) if ("t" in r && r.link && !out.has(r.link)) out.set(r.link, linkHref(r.link, r.href));
  return out;
}

/** A paragraph's inline content for the editor. */
export function paraContent(p: Para): JSONContent[] {
  const content: JSONContent[] = [];
  const links = hrefs(p);
  for (const u of paraUnits(p)) {
    if ("inline" in u) {
      content.push({ type: "wordInline", attrs: { label: u.inline } });
      continue;
    }
    const marks = marksFor(u.m);
    if (u.l) marks.push({ type: "wordLink", attrs: { key: u.l, href: links.get(u.l) ?? "" } });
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
      const link = (n.marks as PmMark[] | undefined)?.find((x) => x.type === "wordLink")?.attrs?.key;
      units.push({ t: n.type === "text" ? (n.text ?? "") : "\n", ...(Object.keys(m).length ? { m } : {}), ...(link ? { l: String(link) } : {}) });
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
    if (last && "t" in last && "t" in u && sameMarks(last.m, u.m) && last.l === u.l) last.t += u.t;
    else out.push("t" in u ? { t: u.t, ...(u.m && Object.keys(u.m).length ? { m: { ...u.m } } : {}), ...(u.l ? { l: u.l } : {}) } : { ...u });
  }
  return out;
}
