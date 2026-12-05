import { type Block, headingLevel, isInline, isText, type Marks, type Para, paraText, ROLE_LABEL, type TableBlock, type WordDoc } from "./model";

/**
 * How the model sees a Word document: one line per block, tagged with its id.
 *
 *   [b2 · 正文] 本季度收入**增长 20%**，详见官网⟦脚注1⟧。
 *
 * Inline markup: `**bold**`, `*italic*`, `↵` for a line break, `\*` for a literal asterisk.
 * `⟦…⟧` placeholders stand for images, footnotes, fields and other objects.
 */

export const LINE_BREAK = "↵";
/** Separates the paragraphs of a table cell. */
export const CELL_PARA = "¶";

const escapeText = (s: string) => s.replace(/\\/g, "\\\\").replace(/\*/g, "\\*").replace(/\n/g, LINE_BREAK);

/** A paragraph's text with bold/italic markup. */
export function inlineMarkup(p: Para): string {
  let out = "";
  let bold = false;
  let italic = false;
  const set = (b: boolean, i: boolean) => {
    // Markers toggle: `*` italic, `**` bold, `***` both (see parseInlineMarkup).
    out += "*".repeat((b !== bold ? 2 : 0) + (i !== italic ? 1 : 0));
    bold = b;
    italic = i;
  };
  // Whitespace at the edges of a run is written outside its markers ("*斜体* 正文", not
  // "*斜体 * 正文"): a lone `*` between spaces reads back as a literal asterisk.
  let pending = "";
  for (const r of p.runs) {
    if (isText(r)) {
      // Markup around whitespace-only text is noise: keep the current state.
      if (!r.t.trim()) {
        pending += escapeText(r.t);
        continue;
      }
      const [, lead, core, trail] = /^(\s*)([\s\S]*?)(\s*)$/.exec(r.t)!;
      if (!out) {
        out = pending + escapeText(lead!);
        pending = "";
        set(!!r.m.bold, !!r.m.italic);
        out += escapeText(core!);
      } else {
        set(!!r.m.bold, !!r.m.italic);
        out += pending + escapeText(lead! + core!);
      }
      pending = escapeText(trail!);
    } else if (isInline(r)) {
      set(false, false);
      out += pending + r.inline;
      pending = "";
    }
  }
  set(false, false);
  return out + pending;
}

/** Numbers of numbered list items, per block id (restarting per list and level like Word does by default). */
export function listNumbers(blocks: Block[]): Map<string, string> {
  const out = new Map<string, string>();
  const counters = new Map<string, number[]>();
  for (const b of blocks) {
    if (b.type !== "p" || !b.list) continue;
    const key = b.list.numId ?? "new";
    const c = counters.get(key) ?? [];
    c[b.list.level] = (c[b.list.level] ?? 0) + 1;
    c.length = b.list.level + 1;
    counters.set(key, c);
    if (b.list.ordered) out.set(b.id, `${c[b.list.level]}.`);
  }
  return out;
}

export function blockTag(b: Block): string {
  if (b.type === "table") {
    const lockedCells = !b.locked && b.rows.some((r) => r.cells.some((c) => c.locked));
    return `表格 ${b.rows.length}行×${Math.max(0, ...b.rows.map((r) => r.cells.length))}列${b.locked ? " · 只读" : lockedCells ? " · 部分单元格只读" : ""}`;
  }
  if (b.type === "opaque") return `${b.label} · 只读`;
  // A numbered heading is a heading first (word_format selects it by that role).
  const listLabel = b.list ? (b.list.ordered ? "编号列表" : "项目符号") : undefined;
  const parts: string[] = b.list && b.role !== "p" ? [ROLE_LABEL[b.role], listLabel!] : [listLabel ?? ROLE_LABEL[b.role]];
  if (b.list && b.list.level > 0) parts.push(`${b.list.level + 1}级`);
  if (b.align && b.align !== "left") parts.push({ center: "居中", right: "右对齐", justify: "两端对齐", left: "" }[b.align]);
  if (b.locked) parts.push("只读");
  return parts.join(" · ");
}

/** One cell paragraph as the model sees it: `|` and a literal `¶` are escaped. */
export const cellParaMarkup = (p: Para) => inlineMarkup(p).replace(/\|/g, "\\|").replace(/¶/g, `\\${CELL_PARA}`);

const cellMarkup = (c: TableBlock["rows"][number]["cells"][number]) => c.paras.map(cellParaMarkup).join(` ${CELL_PARA} `);

/**
 * Split cell text at unescaped `¶` (`\¶` is a literal one). word_read joins the paragraphs with
 * " ¶ ", so one space on each side of a separator belongs to it; other spacing is kept.
 */
export function splitCellParas(text: string): string[] {
  const parts: string[] = [];
  let cur = "";
  const chars = Array.from(text);
  for (let i = 0; i < chars.length; i++) {
    const ch = chars[i]!;
    if (ch === "\\" && i + 1 < chars.length) {
      cur += ch + chars[++i]!;
    } else if (ch === CELL_PARA) {
      parts.push(cur);
      cur = "";
    } else cur += ch;
  }
  parts.push(cur);
  return parts.map((s, k) => {
    let out = s;
    if (k > 0 && out.startsWith(" ")) out = out.slice(1);
    if (k < parts.length - 1 && out.endsWith(" ")) out = out.slice(0, -1);
    return out;
  });
}

/** Model-facing text of one block. */
export function formatBlock(b: Block, numbers?: Map<string, string>, maxChars = 4000): string {
  if (b.type === "table") {
    const rows = b.rows.map((r) => `| ${r.cells.map(cellMarkup).join(" | ")} |`);
    return `[${b.id} · ${blockTag(b)}]\n${rows.join("\n")}`;
  }
  if (b.type === "opaque") return `[${b.id} · ${blockTag(b)}] ${clip(b.text.replace(/\n/g, LINE_BREAK), 300)}`;
  const marker = b.list ? `${"  ".repeat(b.list.level)}${numbers?.get(b.id) ?? "-"} ` : "";
  const text = inlineMarkup(b);
  const shown =
    text.length > maxChars
      ? `${text.slice(0, maxChars)}…（共 ${text.length} 字符，已截断。整段改写前先用 word_read 的 from/to 只读 ${b.id}，看到全文再改，否则后面的内容会丢）`
      : text;
  return `[${b.id} · ${blockTag(b)}] ${marker}${shown}`;
}

function clip(s: string, max: number) {
  return s.length > max ? `${s.slice(0, max)}…（共 ${s.length} 字符，已截断）` : s;
}

/** Word-style count: each CJK character is a word, plus runs of other non-space characters. */
export function countWords(text: string): number {
  const cjk = text.match(/[㐀-鿿豈-﫿぀-ヿ가-힯]/g)?.length ?? 0;
  const rest = text.replace(/[㐀-鿿豈-﫿぀-ヿ가-힯]/g, " ").match(/[A-Za-z0-9][\w'’.-]*/g)?.length ?? 0;
  return cjk + rest;
}

export type OutlineItem = { id: string; level: number; text: string; end: string; words: number };

/** Headings with the block range their section spans (up to the next heading of the same or higher level). */
export function outline(blocks: Block[]): OutlineItem[] {
  const heads: { i: number; level: number }[] = [];
  blocks.forEach((b, i) => {
    if (b.type === "p" && headingLevel(b.role) >= 0) heads.push({ i, level: headingLevel(b.role) });
  });
  return heads.map((h, k) => {
    let end = blocks.length - 1;
    for (const n of heads.slice(k + 1))
      if (n.level <= h.level) {
        end = n.i - 1;
        break;
      }
    const b = blocks[h.i] as Para;
    const words = blocks.slice(h.i, end + 1).reduce((s, x) => s + countWords(blockTextFor(x)), 0);
    return { id: b.id, level: headingLevel(b.role), text: paraText(b, "text"), end: blocks[end]!.id, words };
  });
}

function blockTextFor(b: Block): string {
  if (b.type === "p") return paraText(b, "text");
  if (b.type === "opaque") return b.text;
  return b.rows.map((r) => r.cells.map((c) => c.paras.map((p) => paraText(p, "text")).join(" ")).join(" ")).join(" ");
}

export function docStats(doc: WordDoc) {
  let paragraphs = 0;
  let tables = 0;
  let images = 0;
  let words = 0;
  let revisions = false;
  let locked = 0;
  const visit = (p: Para) => {
    for (const r of p.runs) if (isInline(r) && r.kind === "image") images++;
    if (p.revisions) revisions = true;
  };
  for (const b of doc.blocks) {
    words += countWords(blockTextFor(b));
    if (b.type === "p") {
      if (paraText(b).trim()) paragraphs++;
      if (b.locked) locked++;
      visit(b);
    } else if (b.type === "table") {
      tables++;
      for (const r of b.rows) for (const c of r.cells) c.paras.forEach(visit);
    }
  }
  return { blocks: doc.blocks.length, paragraphs, tables, images, words, revisions, locked };
}

/** Index of a block id (top-level), or throw a model-friendly error. */
export function indexOfBlock(blocks: Block[], id: string): number {
  const i = blocks.findIndex((b) => b.id === id);
  if (i < 0) throw new Error(`找不到块 ${id}。块 id 来自 word_inspect / word_read 的输出（如 b12）；块 id 按位置编号，插入、删除、移动块之后会变：以最近一次工具返回的 id 为准，不确定时重新读取。`);
  return i;
}

/** One character (or placeholder) of model-written text, with the formatting its markup asks for. */
export type Unit = {
  s: string;
  inline: boolean;
  bold?: boolean;
  italic?: boolean;
  /** The character formatting it must end up with (manual edits): every key of EDIT_MARKS, absent = off/default. */
  marks?: EditMarks;
  /** The hyperlink it must end up in (manual edits that carry links): a link key, null = none, absent = as before. */
  link?: string | null;
};

/**
 * Parse text written in the inline markup of `inlineMarkup`. With `marks: false` asterisks
 * are plain text and units carry no formatting (used for find/replace).
 */
export function parseInlineMarkup(
  text: string,
  marks = true,
  /**
   * For text that is the paragraph's own (find/replace) rather than written by the model:
   * `placeholders`: the paragraph's objects, so a `⟦…⟧` typed in the document itself stays text;
   * `literalBreak`: the paragraph holds a `↵` character of its own, which is not a line break.
   */
  opts: { placeholders?: ReadonlySet<string>; literalBreak?: boolean } = {},
): Unit[] {
  const chars = Array.from(text);
  const first = parseUnits(chars, marks, opts, new Set());
  if (!first.open) return first.units;
  // Markers left open ("单价*数量", "*注：…") are literal asterisks, not the start of italics to the end.
  return parseUnits(chars, marks, opts, unpairedStars(chars)).units;
}

/** Start indices of asterisk runs no later run of the same length closes (escapes and "5 * 3" aside). */
function unpairedStars(chars: string[]): Set<number> {
  const open: { at: number; n: number }[] = [];
  for (let i = 0; i < chars.length; i++) {
    if (chars[i] === "\\") {
      i++;
      continue;
    }
    if (chars[i] !== "*") continue;
    let n = 1;
    while (chars[i + n] === "*") n++;
    const lone = n === 1 && /\s/.test(chars[i - 1] ?? " ") && /\s/.test(chars[i + 1] ?? " ");
    if (!lone) {
      let k = open.length - 1;
      while (k >= 0 && open[k]!.n !== n) k--;
      if (k >= 0) open.splice(k, 1);
      else open.push({ at: i, n });
    }
    i += n - 1;
  }
  return new Set(open.map((o) => o.at));
}

function parseUnits(
  chars: string[],
  marks: boolean,
  opts: { placeholders?: ReadonlySet<string>; literalBreak?: boolean },
  literalStars: ReadonlySet<number>,
): { units: Unit[]; open: boolean } {
  const out: Unit[] = [];
  let bold = false;
  let italic = false;
  for (let i = 0; i < chars.length; i++) {
    const ch = chars[i]!;
    if (ch === "⟦") {
      const end = chars.indexOf("⟧", i);
      if (end > i && (!opts.placeholders || opts.placeholders.has(chars.slice(i, end + 1).join("")))) {
        out.push({ s: chars.slice(i, end + 1).join(""), inline: true });
        i = end;
        continue;
      }
    }
    const unit = (s: string): Unit => (marks ? { s, inline: false, bold, italic } : { s, inline: false });
    if (marks && ch === "\\" && (chars[i + 1] === "*" || chars[i + 1] === "\\" || chars[i + 1] === "|" || chars[i + 1] === CELL_PARA)) {
      out.push(unit(chars[++i]!));
      continue;
    }
    if (marks && ch === "*") {
      let n = 1;
      while (chars[i + n] === "*") n++;
      // A lone asterisk between spaces ("5 * 3") is literal, not markup.
      if (n === 1 && /\s/.test(chars[i - 1] ?? " ") && /\s/.test(chars[i + 1] ?? " ")) {
        out.push(unit("*"));
        continue;
      }
      if (literalStars.has(i)) {
        for (let k = 0; k < n; k++) out.push(unit("*"));
        i += n - 1;
        continue;
      }
      for (let k = n; k > 0; ) {
        const take = Math.min(3, k);
        if (take !== 2) italic = !italic;
        if (take >= 2) bold = !bold;
        k -= take;
      }
      i += n - 1;
      continue;
    }
    out.push(unit(ch === LINE_BREAK && !opts.literalBreak ? "\n" : ch === "\r" ? "" : ch));
  }
  return { units: out.filter((u) => u.s !== ""), open: bold || italic };
}

// ---- manual edits (the preview's editor) ----

/** The character formatting the preview's editor can change; other formatting is kept as is. */
export const EDIT_MARKS = ["bold", "italic", "underline", "strike", "color", "highlight", "size", "font"] as const;
export type EditMarks = Pick<Marks, (typeof EDIT_MARKS)[number]>;

/**
 * A piece of a manually edited paragraph: text with its formatting (and the key of the hyperlink it
 * is in, `l`), or an object kept by its placeholder.
 */
export type EditUnit = { t: string; m?: EditMarks; l?: string } | { inline: string };

/** Key of a hyperlink the draft makes (the writer gives it a relationship): see `linkHref`. */
export const urlLinkKey = (url: string) => JSON.stringify([["@url", url]]);

/**
 * Where a hyperlink goes, for showing it: a web address, `#bookmark`, or "" when not known. `href`: the
 * address the reader resolved (a run's), for links of the file.
 */
export function linkHref(key: string, href?: string): string {
  if (href) return href;
  try {
    const attrs = new Map(JSON.parse(key) as [string, string][]);
    const anchor = attrs.get("w:anchor");
    return attrs.get("@url") ?? (anchor ? `#${anchor}` : "");
  } catch {
    return "";
  }
}

/** The editable formatting of `m`, without keys that are off or default. */
export function editMarks(m: Marks): EditMarks {
  const out: EditMarks = {};
  for (const k of EDIT_MARKS) {
    const v = m[k];
    if (v) (out as Record<string, unknown>)[k] = v;
  }
  return out;
}

const sameEditMarks = (a: EditMarks = {}, b: EditMarks = {}) => EDIT_MARKS.every((k) => (a[k] || undefined) === (b[k] || undefined));

/** A paragraph's content as edit units (the form the preview editor starts from). */
export function paraUnits(p: Para): EditUnit[] {
  const out: EditUnit[] = [];
  for (const r of p.runs) {
    if (isInline(r)) out.push({ inline: r.inline });
    else if (isText(r)) {
      if (!r.t) continue;
      const m = editMarks(r.m);
      const last = out.at(-1);
      if (last && "t" in last && sameEditMarks(last.m, m) && last.l === r.link) last.t += r.t;
      else out.push({ t: r.t, ...(Object.keys(m).length ? { m } : {}), ...(r.link ? { l: r.link } : {}) });
    }
  }
  return out;
}

/**
 * Edit units as characters for rewritePara. `links`: the units carry their hyperlinks (text without
 * `l` is in none); edits saved before links could be edited don't, and keep the links text had.
 */
export function editUnitsToUnits(units: EditUnit[], links = false): Unit[] {
  return units.flatMap((u): Unit[] =>
    "inline" in u
      ? [{ s: u.inline, inline: true }]
      : Array.from(u.t.replace(/\r/g, "")).map((s) => ({ s, inline: false, marks: u.m ?? {}, ...(links ? { link: u.l ?? null } : {}) })),
  );
}
