/**
 * Word document model: the body of `word/document.xml` as plain, serializable blocks.
 *
 * Blocks keep the raw XML of what they don't model (paragraph/run properties, images,
 * fields…), so a block nobody changed is written back byte-for-byte and a changed one only
 * loses what the change itself replaced. `o` is the index of the block's original body
 * element; blocks the draft adds have none.
 */

export type Role = "p" | "title" | "h1" | "h2" | "h3" | "h4" | "h5" | "h6" | "quote";
export type Align = "left" | "center" | "right" | "justify";

export type Marks = {
  bold?: boolean;
  italic?: boolean;
  underline?: boolean;
  strike?: boolean;
  /** Hex RGB without '#', e.g. "FF0000". */
  color?: string;
  /** Word highlight name ("yellow") or hex fill. */
  highlight?: string;
  /** Points. */
  size?: number;
  font?: string;
};

/** Text with direct formatting. `\t` and `\n` stand for tabs and line breaks. */
export type TextRun = {
  t: string;
  /** Original `<w:rPr>` XML. */
  rPr?: string;
  /** Effective direct formatting (parsed from rPr, plus `set`). */
  m: Marks;
  /** Formatting changed by the draft; the writer patches rPr with it. */
  set?: Marks;
  /** Hyperlink key (serialized attributes of the enclosing `<w:hyperlink>`). */
  link?: string;
  /** Where the hyperlink goes, when the reader resolved it (a web address); for showing it only. */
  href?: string;
};

/** Something that isn't text: an image, a footnote reference, a field, a page break… */
export type InlineRun = {
  /** Placeholder the model sees and must keep, e.g. "⟦图1⟧". */
  inline: string;
  kind: "image" | "note" | "field" | "break" | "object";
  /** Text shown in the preview (a field's current result, a control's content). */
  text?: string;
  /** Zip path of an image (word/media/…). */
  img?: string;
  xml: string;
  link?: string;
};

/** Zero-width markup kept in place: bookmarks, comment ranges, proofing marks. */
export type MarkerRun = { marker: string; link?: string };

export type Run = TextRun | InlineRun | MarkerRun;

/**
 * A paragraph's list numbering. `fromStyle`: given by its paragraph style (a heading style numbered
 * 第1章 / 1.1), not by the paragraph itself: it follows the style when the paragraph's role changes.
 */
export type ListInfo = { ordered: boolean; level: number; numId?: string; fromStyle?: boolean };

export type Para = {
  type: "p";
  id: string;
  o?: number;
  /** Original `<w:pPr>` XML. */
  pPr?: string;
  role: Role;
  list?: ListInfo;
  align?: Align;
  runs: Run[];
  /**
   * Formatting of the paragraph mark (`<w:pPr><w:rPr>`), with `t` always "": what text typed into the
   * paragraph takes while it has none. Read for empty paragraphs; set by manual edits that leave one empty.
   */
  mark?: TextRun;
  /** Why the paragraph can't be edited (e.g. part of a field spanning paragraphs). */
  locked?: string;
  /** The original contains tracked changes (read as if accepted). */
  revisions?: boolean;
  /** role/list/align changed by the draft; the writer patches pPr. */
  propsChanged?: boolean;
};

/**
 * `span`: grid columns the cell covers (gridSpan, when > 1). `vMerge`: vertical merge — "restart"
 * starts a merged cell, "continue" extends the one above.
 */
export type TableCell = { o?: number; paras: Para[]; locked?: string; span?: number; vMerge?: "restart" | "continue" };
/** `tpl`: for rows the draft added, the original row whose properties they copy. `gridBefore`: grid columns skipped before the first cell. */
export type TableRow = { o?: number; tpl?: number; gridBefore?: number; cells: TableCell[] };

/**
 * `grid`: set once the draft inserted or deleted columns of a table from the file: for each grid
 * column now, the index of the file's column it is (null: a new one). The writer rebuilds tblGrid from it.
 */
export type TableBlock = { type: "table"; id: string; o?: number; rows: TableRow[]; locked?: string; grid?: (number | null)[] };

/** A body element the model doesn't edit (content controls, tables of contents…). Movable and deletable. */
export type OpaqueBlock = { type: "opaque"; id: string; o?: number; label: string; text: string; hidden?: boolean };

export type Block = Para | TableBlock | OpaqueBlock;

export type StyleInfo = { name: string; role?: Role };

export type WordDoc = {
  blocks: Block[];
  /** styleId -> info (paragraph styles). */
  styles: Record<string, StyleInfo>;
  /** numId -> ordered flag per level. */
  numbering: Record<string, boolean[]>;
  /** Paragraph styles that number their paragraphs (e.g. "List Bullet"). */
  styleLists?: string[];
};

export const isText = (r: Run): r is TextRun => "t" in r;
export const isInline = (r: Run): r is InlineRun => "inline" in r;
export const isMarker = (r: Run): r is MarkerRun => "marker" in r;

/** Plain text of a paragraph (inline objects as their placeholders). */
export function paraText(p: Para, inlineAs: "placeholder" | "text" = "placeholder"): string {
  return p.runs.map((r) => (isText(r) ? r.t : isInline(r) ? (inlineAs === "text" ? (r.text ?? "") : r.inline) : "")).join("");
}

export function blockText(b: Block): string {
  if (b.type === "p") return paraText(b, "text");
  if (b.type === "opaque") return b.text;
  return b.rows.map((r) => r.cells.map((c) => c.paras.map((p) => paraText(p, "text")).join("\n")).join("\t")).join("\n");
}

/** The grid column each cell of a row starts at (gridBefore and column spans counted). */
export function gridStarts(row: TableRow): number[] {
  let g = row.gridBefore ?? 0;
  return row.cells.map((c) => {
    const start = g;
    g += c.span ?? 1;
    return start;
  });
}

/** The table's number of grid columns (its widest row). */
export const gridCount = (t: TableBlock): number => Math.max(1, ...t.rows.map((r) => (r.gridBefore ?? 0) + r.cells.reduce((n, c) => n + (c.span ?? 1), 0)));

export function cellText(c: TableCell): string {
  return c.paras.map((p) => paraText(p)).join("\n");
}

export const ROLE_LABEL: Record<Role, string> = {
  p: "正文",
  title: "标题",
  h1: "标题1",
  h2: "标题2",
  h3: "标题3",
  h4: "标题4",
  h5: "标题5",
  h6: "标题6",
  quote: "引用",
};

export function headingLevel(role: Role): number {
  if (role === "title") return 0;
  const m = /^h(\d)$/.exec(role);
  return m ? Number(m[1]) : -1;
}
