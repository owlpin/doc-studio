import { diffSeq } from "../formats/word/diff";
import { assertRegexInput, compileSafeRegex } from "../safe-regex";
import { cellPara, markdownToBlocks } from "../formats/word/markdown";
import {
  type Block,
  cellText,
  type InlineRun,
  isInline,
  isMarker,
  isText,
  type Marks,
  type MarkerRun,
  type Para,
  paraText,
  type Run,
  type TableBlock,
  type TableCell,
  type TableRow,
  type TextRun,
  gridCount,
  gridStarts,
} from "../formats/word/model";
import {
  cellParaMarkup,
  EDIT_MARKS,
  type EditUnit,
  editUnitsToUnits,
  indexOfBlock,
  inlineMarkup,
  parseInlineMarkup,
  splitCellParas,
  type Unit,
} from "../formats/word/text";
import type { WordOp } from "./word-ops";

/**
 * The Word draft state is the list of top-level blocks. Ops replace the blocks they change
 * with new objects (copy-on-write), so unchanged blocks stay identical to the parsed file
 * and the writer moves their original XML over.
 */
export type WordState = Block[];

const ROLE_NAME: Record<string, string> = { p: "正文", title: "标题", quote: "引用" };
const roleName = (r: string) => ROLE_NAME[r] ?? `标题${r.slice(1)}`;

// ---- runs <-> characters ----

type Item = { k: "c"; s: string; run: TextRun } | { k: "i"; run: InlineRun } | { k: "m"; run: MarkerRun };

function explode(p: Para): Item[] {
  const out: Item[] = [];
  for (const r of p.runs) {
    if (isText(r)) for (const s of Array.from(r.t)) out.push({ k: "c", s, run: r });
    else if (isInline(r)) out.push({ k: "i", run: r });
    else out.push({ k: "m", run: r });
  }
  return out;
}

const sameFormat = (a: TextRun, b: TextRun) =>
  a.rPr === b.rPr && a.link === b.link && JSON.stringify(a.m) === JSON.stringify(b.m) && JSON.stringify(a.set) === JSON.stringify(b.set);

function implode(items: Item[]): Run[] {
  const runs: Run[] = [];
  for (const it of items) {
    if (it.k !== "c") {
      runs.push(it.run);
      continue;
    }
    const last = runs.at(-1);
    if (last && isText(last) && sameFormat(last, it.run)) last.t += it.s;
    else {
      const { t: _t, ...fmt } = it.run;
      runs.push({ ...fmt, t: it.s });
    }
  }
  return runs;
}

function withMarks(tpl: TextRun, marks: Marks): TextRun {
  const over: Marks = {};
  for (const [k, v] of Object.entries(marks) as [keyof Marks, Marks[keyof Marks]][]) {
    if (v === undefined) continue;
    const cur = tpl.m[k];
    // `false` is written explicitly: bold/italic may come from the paragraph or character style.
    if (v === "" || v === 0 ? cur !== undefined : cur !== v) (over as Record<string, unknown>)[k] = v;
  }
  if (!Object.keys(over).length) return tpl;
  const m = { ...tpl.m };
  for (const [k, v] of Object.entries(over)) {
    if (v === "" || v === 0) delete (m as Record<string, unknown>)[k];
    else (m as Record<string, unknown>)[k] = v;
  }
  return { ...tpl, m, set: { ...tpl.set, ...over } };
}

/** Explicit bold/italic of a unit (from markup), or its full formatting (manual edits), applied to the formatting it inherits. */
function unitStyle(tpl: TextRun, u: Unit): TextRun {
  if (u.link !== undefined && (u.link ?? undefined) !== tpl.link) {
    const { link: _l, href: _h, ...rest } = tpl;
    tpl = u.link ? { ...rest, link: u.link } : rest;
  }
  const marks: Marks = {};
  if (u.marks) {
    const over = marks as Record<string, unknown>;
    for (const k of EDIT_MARKS) {
      const cur = tpl.m[k];
      const want = u.marks[k];
      if (k === "size") {
        if ((cur || 0) !== (want || 0)) over[k] = want || 0;
      } else if (k === "font") {
        if ((cur || "") !== (want || "")) over[k] = want || "";
      } else if (k === "color" || k === "highlight") {
        if (String(cur || "").toUpperCase() !== String(want || "").toUpperCase()) over[k] = want || "";
      } else if (!!cur !== !!want) over[k] = !!want;
    }
    return Object.keys(marks).length ? withMarks(tpl, marks) : tpl;
  }
  if (u.bold !== undefined && !!tpl.m.bold !== u.bold) marks.bold = u.bold;
  if (u.italic !== undefined && !!tpl.m.italic !== u.italic) marks.italic = u.italic;
  return Object.keys(marks).length ? withMarks(tpl, marks) : tpl;
}

const EMPTY_RUN: TextRun = { t: "", m: {} };

/** Paragraph separator inside a manual edit (never part of document text). */
const SPLIT = "\u2029";

/**
 * Replace a paragraph's text, keeping the formatting of every character that survives
 * (aligned by diff). New characters take the formatting of the text they replace, or else of the
 * text before them. `replaced`: indices (into the paragraph's characters and objects) of text a
 * find/replace matched, which is replaced as a whole rather than aligned.
 * Images, footnotes and other objects are matched by their placeholders.
 */
export function rewritePara(p: Para, units: Unit[], dropInline = false, replaced?: ReadonlySet<number>): Para {
  const items = explode(p);
  const content: Exclude<Item, { k: "m" }>[] = [];
  const markersAt = new Map<number, MarkerRun[]>();
  for (const it of items) {
    if (it.k === "m") markersAt.set(content.length, [...(markersAt.get(content.length) ?? []), it.run]);
    else content.push(it);
  }
  const oldInline = content.filter((c): c is Extract<Item, { k: "i" }> => c.k === "i").map((c) => c.run.inline);
  const newInline = units.filter((u) => u.inline).map((u) => u.s);
  const remaining = [...oldInline];
  for (const label of newInline) {
    const i = remaining.indexOf(label);
    if (i < 0) throw new Error(`${p.id} 中没有 ${label}：占位符只能保留或删除，不能新增或改名。`);
    remaining.splice(i, 1);
  }
  if (remaining.length && !dropInline)
    throw new Error(`改写 ${p.id} 时漏掉了 ${remaining.join("、")}（图片、脚注等对象）。请在文字中原样保留这些占位符；确实要删除时传 dropInline: true。`);

  // Characters a find/replace matched never align with the new text: the match is replaced as a whole.
  const a = content.map((c, i) => (replaced?.has(i) ? `x${i}` : c.k === "c" ? `c${c.s}` : `i${c.run.inline}`));
  const b = units.map((u) => (u.inline ? `i${u.s}` : `c${u.s}`));
  const steps = diffSeq(a, b);
  // A paragraph without text: what's typed takes the formatting of its mark.
  const firstText = content.find((c): c is Extract<Item, { k: "c" }> => c.k === "c" && c.s !== SPLIT)?.run ?? (p.mark && asMark(p.mark));
  // Formatting of the next surviving character after each step, for text inserted at the start.
  const nextTpl: (TextRun | undefined)[] = new Array(steps.length + 1).fill(undefined);
  for (let k = steps.length - 1; k >= 0; k--) {
    const s = steps[k]!;
    const c = s.op === "eq" ? content[s.a] : undefined;
    nextTpl[k] = c?.k === "c" && c.s !== SPLIT ? c.run : nextTpl[k + 1];
  }

  // As typing over a selection in Word: text inserted where text was deleted (one change, between two
  // surviving characters) takes the formatting of the first character deleted there.
  const overTpl: (TextRun | undefined)[] = new Array(steps.length).fill(undefined);
  const wholeLink: boolean[] = new Array(steps.length).fill(false);
  for (let k = 0; k < steps.length; ) {
    if (steps[k]!.op === "eq") {
      k++;
      continue;
    }
    let end = k;
    while (end < steps.length && steps[end]!.op !== "eq") end++;
    const deleted = steps
      .slice(k, end)
      .flatMap((s) => (s.op === "del" && content[s.a]!.k === "c" && (content[s.a] as { s: string }).s !== SPLIT ? [content[s.a]!.run as TextRun] : []));
    const first = deleted[0];
    const all = !!first?.link && deleted.every((r) => r.link === first.link);
    for (let j = k; j < end; j++) {
      overTpl[j] = first;
      wholeLink[j] = all;
    }
    k = end;
  }

  const out: Item[] = [];
  let pos = 0;
  const flushMarkers = (upTo: number) => {
    for (; pos <= upTo; pos++) for (const m of markersAt.get(pos) ?? []) out.push({ k: "m", run: m });
  };
  const usedInline = new Set<InlineRun>();
  let prev: TextRun | undefined;
  let lastA = -1;
  steps.forEach((s, k) => {
    if (s.op !== "ins") {
      flushMarkers(s.a);
      lastA = s.a;
    } else if (units[s.b]!.s === SPLIT) flushMarkers(lastA + 1); // e.g. a bookmark end stays with the text before a new paragraph break
    if (s.op === "del") return;
    if (s.op === "eq") {
      const c = content[s.a]!;
      if (c.k === "i") {
        usedInline.add(c.run);
        out.push(c);
        return;
      }
      // Text typed at the start of a paragraph (after a separator) takes the formatting that follows it.
      prev = c.s === SPLIT ? undefined : c.run;
      out.push({ k: "c", s: c.s, run: c.s === SPLIT ? c.run : unitStyle(c.run, units[s.b]!) });
      return;
    }
    const u = units[s.b]!;
    if (u.inline) {
      const run = content.find((c): c is Extract<Item, { k: "i" }> => c.k === "i" && c.run.inline === u.s && !usedInline.has(c.run))!.run;
      usedInline.add(run);
      out.push({ k: "i", run });
      return;
    }
    const next = nextTpl[k + 1];
    const over = overTpl[k];
    let tpl = over ?? prev ?? next ?? firstText ?? EMPTY_RUN;
    // New text continues a hyperlink only when it lands inside one, or replaces a link's text.
    if (tpl.link && !(over && wholeLink[k]) && next?.link !== tpl.link && !(over && prev?.link === tpl.link)) {
      const { link: _link, href: _href, ...rest } = tpl;
      tpl = rest;
    }
    out.push({ k: "c", s: u.s, run: unitStyle(tpl, u) });
  });
  flushMarkers(content.length);
  const { revisions: _rev, ...rest } = p;
  return { ...rest, runs: implode(out) };
}

// ---- manual edits ----

/**
 * The runs of each paragraph after a manual edit of `olds` (one paragraph, or the paragraphs
 * of a cell). They are rewritten as one sequence joined by separators, so text and objects
 * keep their formatting even when they move to a neighbouring paragraph (Enter, Backspace).
 */
function splitEdit(olds: Para[], parts: EditUnit[][], links = false): Run[][] {
  const joined: Para = {
    ...olds[0]!,
    runs: olds.flatMap((p, k) => (k ? [{ t: SPLIT, m: {} }, ...p.runs] : p.runs)),
    mark: olds.find((p) => p.mark)?.mark,
  };
  const units = parts.flatMap((u, k): Unit[] => (k ? [{ s: SPLIT, inline: false }, ...editUnitsToUnits(u, links)] : editUnitsToUnits(u, links)));
  const pieces: Run[][] = [[]];
  for (const r of rewritePara(joined, units, true).runs) {
    if (!isText(r) || !r.t.includes(SPLIT)) {
      pieces.at(-1)!.push(r);
      continue;
    }
    r.t.split(SPLIT).forEach((t, k) => {
      if (k) pieces.push([]);
      if (t) pieces.at(-1)!.push({ ...r, t });
    });
  }
  return pieces;
}

const sameRuns = (a: Run[], b: Run[]) => deepEqual(a, b);

/** Structural equality of plain JSON values, key order aside. (Not node:util: the preview applies manual edits locally too.) */
function deepEqual(a: unknown, b: unknown): boolean {
  if (a === b) return true;
  if (typeof a !== "object" || typeof b !== "object" || !a || !b || Array.isArray(a) !== Array.isArray(b)) return false;
  const ka = Object.keys(a).filter((k) => (a as Record<string, unknown>)[k] !== undefined);
  const kb = Object.keys(b).filter((k) => (b as Record<string, unknown>)[k] !== undefined);
  return ka.length === kb.length && ka.every((k) => deepEqual((a as Record<string, unknown>)[k], (b as Record<string, unknown>)[k]));
}

function withoutRevisions(p: Para): Para {
  const { revisions: _r, ...rest } = p;
  return rest;
}

const SECTION = /<w:sectPr\b[^>]*\/>|<w:sectPr\b[\s\S]*?<\/w:sectPr>/g;
const hasSection = (p: Para) => !!p.pPr && new RegExp(SECTION.source).test(p.pPr);
const stripSection = (pPr: string) => pPr.replace(SECTION, "");

/**
 * A new paragraph made from `from` by a manual edit: its style, without breaks, revisions or the file's
 * position. `sectionFrom`: the pPr whose section break it ends with.
 */
function splitOff(from: Para, id: string, runs: Run[], sectionFrom?: string): Para {
  const { o: _o, revisions: _r, pPr, mark: _m, ...rest } = from;
  const next: Para = { ...rest, id, runs };
  if (pPr) next.pPr = stripParagraphBreaks(pPr);
  if (sectionFrom) next.pPr = withSection(next.pPr, sectionFrom);
  return next;
}

/** A text run as the formatting of a paragraph mark, or the mark as the template of new text: no text, link or tracked changes. */
function asMark(r: TextRun): TextRun {
  return { t: "", m: { ...r.m }, ...(r.rPr ? { rPr: stripRevisionMarks(r.rPr) } : {}), ...(r.set ? { set: { ...r.set } } : {}) };
}

const textRuns = (p: Para) => p.runs.filter((r): r is TextRun => isText(r) && r.t !== "");

/**
 * Paragraphs a manual edit left without text (Enter at the end, all text deleted) keep the formatting of
 * the text next to them, the text before first, for what's typed into them later (as Word does through
 * the paragraph mark). `olds`: the paragraphs before the edit (left as they are); `skip`: an index to leave.
 */
function keepMarks(paras: Para[], olds: Para[], skip = -1): Para[] {
  const texts = paras.map(textRuns);
  const fallback = olds.flatMap(textRuns)[0];
  return paras.map((p, k) => {
    if (k === skip || p.mark || texts[k]!.length || olds.includes(p)) return p;
    const tpl =
      texts
        .slice(0, k)
        .reverse()
        .find((t) => t.length)
        ?.at(-1) ??
      texts.slice(k + 1).find((t) => t.length)?.[0] ??
      fallback;
    if (!tpl) return p;
    // An existing paragraph: the writer writes its mark with its other properties.
    return { ...p, mark: asMark(tpl), ...(p.o !== undefined ? { propsChanged: true } : {}) };
  });
}

// ---- helpers ----

function findPara(state: WordState, id: string, what: string): { i: number; p: Para } {
  const i = indexOfBlock(state, id);
  const p = state[i]!;
  if (p.type !== "p") throw new Error(`${id} 是${p.type === "table" ? "表格" : p.label}，不能${what}${p.type === "table" ? "（表格用 cell / addRows / deleteRows / addCols / deleteCols）" : ""}。`);
  if (p.locked) throw new Error(`${id} ${p.locked}。`);
  return { i, p };
}

function findTable(state: WordState, id: string): { i: number; t: TableBlock } {
  const i = indexOfBlock(state, id);
  const t = state[i]!;
  if (t.type !== "table") throw new Error(`${id} 不是表格。`);
  if (t.locked) throw new Error(`${id} ${t.locked}。`);
  return { i, t };
}

/** Apply `fn` to the paragraphs of a block: itself, or every cell paragraph of a table. */
function mapParas(b: Block, fn: (p: Para) => Para): Block {
  if (b.type === "p") return b.locked ? b : fn(b);
  if (b.type === "table" && !b.locked)
    return {
      ...b,
      rows: b.rows.map((r) => ({ ...r, cells: r.cells.map((c) => (c.locked ? c : { ...c, paras: c.paras.map(fn) })) })),
    };
  return b;
}

/**
 * The search for a find/replace or format. `wholeWord` (literal finds only): an end that is a Latin
 * letter or digit must not continue a longer word, so "AI" doesn't hit "email" nor "Word" "password".
 */
export function makeRegex(find: string, regex = false, caseSensitive = false, wholeWord = false): RegExp {
  let source = regex ? find : find.replace(/[.*+?^${}()|[\]\\]/g, "\\$&");
  if (wholeWord && !regex) {
    if (/^[A-Za-z0-9]/.test(find)) source = `(?<![A-Za-z0-9])${source}`;
    if (/[A-Za-z0-9]$/.test(find)) source = `${source}(?![A-Za-z0-9])`;
  }
  const re = compileSafeRegex(source, caseSensitive ? "g" : "gi");
  // A pattern that matches nothing (x*, \d?…) would insert the replacement between every character.
  if (new RegExp(re.source, re.flags.replace("g", "")).test("")) throw new Error(`正则表达式「${find}」能匹配空字符串，请改成至少匹配一个字符的写法`);
  return re;
}

/**
 * Replace in paragraph text, leaving ⟦…⟧ object placeholders alone (a hit inside one would break
 * the object). A literal replacement is inserted as is ($& / $$ only mean something with regex).
 * Also the matches' [start, end) offsets in `text`.
 */
function replaceOutsidePlaceholders(
  text: string,
  re: RegExp,
  replacement: string,
  regex: boolean,
): { text: string; hits: number; ranges: [number, number][] } {
  let hits = 0;
  const ranges: [number, number][] = [];
  if (regex) assertRegexInput(text);
  let offset = 0;
  const out = text
    .split(/(⟦[^⟧]*⟧)/)
    .map((part) => {
      const at = offset;
      offset += part.length;
      if (part.startsWith("⟦") && part.endsWith("⟧")) return part;
      const matches = [...part.matchAll(re)].filter((m) => m[0] !== "");
      if (!matches.length) return part;
      hits += matches.length;
      for (const m of matches) ranges.push([at + m.index!, at + m.index! + m[0].length]);
      return regex ? part.replace(re, replacement) : part.replace(re, () => replacement);
    })
    .join("");
  return { text: out, hits, ranges };
}

/** Indices into a paragraph's characters and objects (as rewritePara sees them) covered by text offsets. */
function contentIndices(p: Para, ranges: [number, number][]): Set<number> {
  const out = new Set<number>();
  let off = 0;
  let i = 0;
  for (const r of p.runs) {
    if (isText(r)) {
      for (const ch of Array.from(r.t)) {
        if (ranges.some(([s, e]) => off < e && off + ch.length > s)) out.add(i);
        off += ch.length;
        i++;
      }
    } else if (isInline(r)) {
      off += r.inline.length;
      i++;
    }
  }
  return out;
}

const isLocked = (b: Block | undefined) => b?.type === "p" && !!b.locked;

function anchorIndex(state: WordState, op: { after?: string; before?: string }, what: string): number {
  if (op.after && op.before) throw new Error(`${what}时 after 和 before 只能给一个。`);
  const at = op.after ? indexOfBlock(state, op.after) + 1 : op.before ? indexOfBlock(state, op.before) : state.length;
  // Between two paragraphs of a field that spans paragraphs (e.g. a table of contents).
  if (isLocked(state[at - 1]) && isLocked(state[at])) throw new Error(`不能${what}到目录等只读内容的中间，请换一个位置。`);
  return at;
}

/**
 * Tracked-change marks a copy must not inherit: paragraph-mark insertions/deletions/moves (in the
 * pPr's rPr) and tracked formatting changes. A copy would be shown as inserted or deleted and
 * duplicate the original's revision ids.
 */
export function stripRevisionMarks(xml: string): string {
  return xml
    .replace(/<w:(?:ins|del|moveFrom|moveTo|rPrChange|pPrChange)\b[^>]*\/>/g, "")
    .replace(/<w:(ins|del|moveFrom|moveTo|rPrChange|pPrChange)\b[^>]*>[\s\S]*?<\/w:\1>/g, "");
}

/** Paragraph properties a copy must not inherit: section breaks, page breaks before, frames, tracked changes. */
export function stripParagraphBreaks(pPr: string): string {
  return stripRevisionMarks(pPr)
    .replace(/<w:sectPr\b[^>]*\/>|<w:sectPr\b[\s\S]*?<\/w:sectPr>/g, "")
    .replace(/<w:(?:pageBreakBefore|framePr)\b[^>]*\/>/g, "")
    // A paragraph-mark rPr left empty by the above.
    .replace(/<w:rPr\s*\/>|<w:rPr>\s*<\/w:rPr>/g, "");
}

function stripRunEmphasis(rPr: string, bold: boolean, italic: boolean): string {
  let out = rPr;
  if (bold) out = out.replace(/<w:(?:b|bCs)(?:\s[^>]*)?\/>/g, "");
  if (italic) out = out.replace(/<w:(?:i|iCs)(?:\s[^>]*)?\/>/g, "");
  return out;
}

/** New paragraphs take the paragraph and character properties of the nearest similar paragraph. */
function matchNeighbors(state: WordState, start: number, count: number) {
  const similar = (a: Para, b: Para) => a.role === b.role && !!a.list === !!b.list;
  for (let k = start; k < start + count; k++) {
    const p = state[k];
    if (p?.type !== "p") continue;
    let model: Para | undefined;
    let at = -1;
    for (let d = 1; d < state.length && !model; d++) {
      for (const j of [start - d, start + count - 1 + d]) {
        const q = state[j];
        if (q?.type === "p" && q.o !== undefined && !q.locked && similar(p, q) && (q.pPr || q.runs.some(isText))) {
          model = q;
          at = j;
          break;
        }
      }
    }
    if (!model) continue;
    const texts = model.runs.filter(isText);
    // The paragraph's main text (its longest run), not e.g. a bold lead-in like "注意：".
    const main = texts.reduce<TextRun | undefined>((a, r) => (!a || r.t.length > a.t.length ? r : a), undefined);
    // Bold/italic carry over only when the whole neighbour has them (e.g. a directly bolded heading).
    const keepBold = texts.length > 0 && texts.every((r) => r.m.bold);
    const keepItalic = texts.length > 0 && texts.every((r) => r.m.italic);
    const rPr = main?.rPr ? stripRevisionMarks(stripRunEmphasis(main.rPr, !keepBold, !keepItalic)) : undefined;
    const base: Marks = { ...main?.m };
    if (!keepBold) delete base.bold;
    if (!keepItalic) delete base.italic;
    const runs = p.runs.map((r) => {
      if (!isText(r) || !main || rPr === undefined) return r;
      const set: Marks = { ...r.set };
      if (keepBold && !r.m.bold) delete set.bold;
      if (keepItalic && !r.m.italic) delete set.italic;
      return { t: r.t, rPr, m: { ...base, ...r.m, ...(keepBold ? { bold: true } : {}), ...(keepItalic ? { italic: true } : {}) }, ...(Object.keys(set).length ? { set } : {}) };
    });
    // A list continues the neighbour's numbering only when nothing but list items lies between them: one inserted
    // after a heading or body text far from an old list starts again at 1.
    const between = state.slice(Math.min(k, at) + 1, Math.max(k, at));
    const joins = between.every((b) => b.type === "p" && b.list?.ordered === p.list?.ordered);
    const list = p.list && model.list && model.list.ordered === p.list.ordered && model.list.numId && joins ? { ...p.list, numId: model.list.numId } : p.list;
    const pPr = model.pPr ? stripParagraphBreaks(model.pPr) : undefined;
    // An empty paragraph (inserted by hand): text typed into it takes the neighbour's formatting.
    const mark: TextRun | undefined =
      main && !textRuns(p).length ? { t: "", m: { ...base, ...(keepBold ? { bold: true } : {}), ...(keepItalic ? { italic: true } : {}) }, ...(rPr ? { rPr } : {}) } : undefined;
    state[k] = { ...p, ...(pPr ? { pPr } : {}), ...(list ? { list } : {}), runs, ...(mark ? { mark } : {}) };
  }
}

// ---- ops ----

/** The marker word_read shows before a list item (`1.`, `-`); Word numbers the item itself. */
const NUMBER_MARKER = /^\s*\d{1,3}[.、．)）](?!\d)\s*/;
const BULLET_MARKER = /^\s*(?:[-•·]|\*(?=\s))\s+/;

/**
 * A list item's new text without the marker the model copied from word_read: Word adds the number or
 * bullet, so a written one shows twice ("1. 1. …"). Kept when the paragraph's own text starts with one.
 */
function withoutListMarker(p: Para, text: string): string {
  if (!p.list) return text;
  const marker = p.list.ordered ? NUMBER_MARKER : BULLET_MARKER;
  return marker.test(paraText(p)) ? text : text.replace(marker, "");
}

/**
 * `⟦…⟧` and `↵` typed in the paragraph itself are text, not objects or breaks. Only then are placeholders
 * limited to the paragraph's objects: otherwise an unknown one stays an error, so the model hears about it.
 */
function ownMarkup(p: Para): { placeholders?: ReadonlySet<string>; literalBreak?: boolean } {
  const own = p.runs.filter(isText).map((r) => r.t).join("");
  return {
    placeholders: /⟦[^⟧]*⟧/.test(own) ? new Set(p.runs.filter(isInline).map((r) => r.inline)) : undefined,
    literalBreak: own.includes("↵"),
  };
}

export function applyWordOps(state: WordState, ops: WordOp[]): string[] {
  return ops.map((op) => applyOp(state, op));
}

function applyOp(state: WordState, op: WordOp): string {
  switch (op.kind) {
    case "rewrite": {
      const { i, p } = findPara(state, op.id, "改写");
      state[i] = rewritePara(p, parseInlineMarkup(withoutListMarker(p, op.text), true, ownMarkup(p)), op.dropInline);
      return `改写 ${op.id}`;
    }
    case "replace": {
      const re = makeRegex(op.find, op.regex, op.caseSensitive, op.wholeWord);
      let count = 0;
      for (const id of op.ids) {
        const i = indexOfBlock(state, id);
        state[i] = mapParas(state[i]!, (p) => {
          const text = paraText(p);
          const { text: next, hits, ranges } = replaceOutsidePlaceholders(text, re, op.replace, Boolean(op.regex));
          if (!hits || next === text) return p;
          count += hits;
          // The paragraph's own text: a ⟦…⟧ or ↵ typed in the document is text, not an object or a break.
          const placeholders = new Set(p.runs.filter(isInline).map((r) => r.inline));
          const units = parseInlineMarkup(next, false, { placeholders, literalBreak: text.includes("↵") });
          return rewritePara(p, units, false, contentIndices(p, ranges));
        });
      }
      if (!count) throw new Error(`在 ${op.ids.join("、")} 中没有找到「${op.find}」。`);
      return `把「${op.find}」替换为「${op.replace}」，共 ${count} 处`;
    }
    case "insert": {
      const at = anchorIndex(state, op, "插入");
      // An empty string inserts one empty paragraph (the preview's "insert paragraph below").
      const blocks: Block[] = op.markdown === "" ? [{ type: "p", id: `${op.prefix}0`, role: "p", runs: [] }] : markdownToBlocks(op.markdown, op.prefix);
      if (!blocks.length) throw new Error("没有要插入的内容。");
      state.splice(at, 0, ...blocks);
      matchNeighbors(state, at, blocks.length);
      const where = op.after ? `${op.after} 之后` : op.before ? `${op.before} 之前` : "文末";
      return `在${where}插入 ${blocks.length} 个块`;
    }
    case "delete": {
      for (const id of op.ids) {
        const i = indexOfBlock(state, id);
        const b = state[i]!;
        if (b.type === "p" && b.locked) throw new Error(`${id} ${b.locked}。`);
        state.splice(i, 1);
      }
      return `删除 ${op.ids.join("、")}`;
    }
    case "move": {
      for (const ref of [op.after, op.before]) if (ref && op.ids.includes(ref)) throw new Error("不能把块移动到它自己旁边。");
      for (const id of op.ids) {
        const b = state[indexOfBlock(state, id)]!;
        if (b.type === "p" && b.locked) throw new Error(`${id} ${b.locked}。`);
      }
      const moved = op.ids.map((id) => state.splice(indexOfBlock(state, id), 1)[0]!);
      state.splice(anchorIndex(state, op, "移动"), 0, ...moved);
      return `移动 ${op.ids.join("、")} 到 ${op.after ? `${op.after} 之后` : op.before ? `${op.before} 之前` : "文末"}`;
    }
    case "style": {
      for (const id of op.ids) {
        const { i, p } = findPara(state, id, "设置段落样式");
        const next: Para = { ...p, propsChanged: true };
        if (op.role) next.role = op.role;
        if (op.align) next.align = op.align;
        // Numbering its old style gave it (a numbered heading) goes with that style: the new one decides.
        if (op.role && op.role !== p.role && p.list?.fromStyle && !op.list && op.level === undefined) delete next.list;
        const own = (l: NonNullable<Para["list"]>) => {
          const { fromStyle: _style, ...rest } = l;
          return rest;
        };
        if (op.list === "none") delete next.list;
        else if (op.list) {
          const ordered = op.list === "number";
          const level = op.level ?? p.list?.level ?? 0;
          // A paragraph made a list item next to a list of that kind joins it (as Word does): on its
          // own it would be a new list, numbered from 1 again.
          const beside = [state[i - 1], state[i + 1]].find((b): b is Para => b?.type === "p" && !!b.list?.numId && b.list.ordered === ordered);
          next.list = p.list && p.list.ordered === ordered ? { ...own(p.list), level } : { ordered, level, ...(beside ? { numId: beside.list!.numId } : {}) };
        } else if (op.level !== undefined) {
          if (!p.list) throw new Error(`${id} 不是列表项，不能设置列表级别。`);
          next.list = { ...own(p.list), level: op.level };
        }
        state[i] = next;
      }
      const what = [
        op.role && `设为${roleName(op.role)}`,
        op.list && { bullet: "项目符号列表", number: "编号列表", none: "取消列表" }[op.list],
        op.level !== undefined && `列表 ${op.level + 1} 级`,
        op.align && { left: "左对齐", center: "居中", right: "右对齐", justify: "两端对齐" }[op.align],
      ].filter(Boolean);
      return `${op.ids.join("、")}：${what.join("，") || "无变化"}`;
    }
    case "format": {
      const re = op.find ? makeRegex(op.find, false, op.caseSensitive, op.wholeWord) : undefined;
      let hits = 0;
      for (const id of op.ids) {
        const i = indexOfBlock(state, id);
        if (state[i]!.type === "p" && (state[i] as Para).locked) throw new Error(`${id} ${(state[i] as Para).locked}。`);
        state[i] = mapParas(state[i]!, (p) => {
          const items = explode(p);
          let ranges: [number, number][] | null = null;
          if (re) {
            const text = paraText(p);
            ranges = [...text.matchAll(re)].filter((m) => m[0]).map((m) => [m.index, m.index + m[0].length]);
            if (!ranges.length) return p;
          }
          let offset = 0;
          let changed = false;
          const out = items.map((it) => {
            if (it.k === "m") return it;
            const len = it.k === "c" ? it.s.length : it.run.inline.length;
            const start = offset;
            offset += len;
            if (it.k !== "c") return it;
            if (ranges && !ranges.some(([s, e]) => start >= s && start < e)) return it;
            const run = withMarks(it.run, op.marks);
            if (run !== it.run) changed = true;
            return { ...it, run };
          });
          hits += ranges?.length ?? 1;
          return changed ? { ...p, runs: implode(out) } : p;
        });
      }
      if (re && !hits) throw new Error(`在 ${op.ids.join("、")} 中没有找到「${op.find}」。`);
      return `${op.find ? `「${op.find}」` : op.ids.join("、")}：${describeMarks(op.marks)}`;
    }
    case "cell": {
      const { i, t } = findTable(state, op.id);
      const row = t.rows[op.r];
      const cell = row?.cells[op.c];
      if (!row || !cell) throw new Error(`${op.id} 没有第 ${op.r + 1} 行第 ${op.c + 1} 列（表格 ${t.rows.length} 行）。`);
      if (cell.locked) throw new Error(`${op.id} 第 ${op.r + 1} 行第 ${op.c + 1} 列${cell.locked}，不能修改。`);
      // `¶` separates the cell's paragraphs, as word_read shows them (`\¶` is a literal one).
      const parts = splitCellParas(op.text);
      const old = cell.paras;
      const dropped = old.slice(parts.length).flatMap((x) => x.runs.filter(isInline).map((r) => r.inline));
      if (dropped.length && !op.dropInline)
        throw new Error(`修改 ${op.id} 第 ${op.r + 1} 行第 ${op.c + 1} 列时漏掉了 ${dropped.join("、")}。请保留单元格中的各段（用 ¶ 分隔）和占位符；确实要删除时传 dropInline: true。`);
      const paras = parts.map((part, k): Para => {
        const prev = old[k];
        // A paragraph written back as it reads stays untouched (formatting, revisions and all).
        if (prev && (part === cellParaMarkup(prev) || part === inlineMarkup(prev))) return prev;
        if (prev) return rewritePara(prev, parseInlineMarkup(part, true, ownMarkup(prev)), op.dropInline);
        const last = old.at(-1);
        const fresh = cellPara(part, `${op.id}.${op.r}.${op.c}.${k}`);
        return last?.pPr ? { ...fresh, pPr: stripParagraphBreaks(last.pPr) } : fresh;
      });
      const cells = row.cells.map((c, k): TableCell => (k === op.c ? { ...c, paras } : c));
      state[i] = { ...t, rows: t.rows.map((r, k) => (k === op.r ? { ...r, cells } : r)) };
      return `修改 ${op.id} 第 ${op.r + 1} 行第 ${op.c + 1} 列`;
    }
    case "edit":
      return applyEdit(state, op);
    case "addRows": {
      const { i, t } = findTable(state, op.id);
      if (op.at > t.rows.length) throw new Error(`${op.id} 只有 ${t.rows.length} 行，不能在第 ${op.at + 1} 行插入。`);
      // Template: the nearest row above (else below) that has the table's full set of cells, so merged rows like 合计 aren't copied.
      const full = Math.max(0, ...t.rows.map((r) => r.cells.length));
      const order = [...t.rows.slice(0, op.at).reverse(), ...t.rows.slice(op.at)];
      const tplRow = order.find((r) => r.cells.length === full) ?? order[0];
      const cols = Math.max(1, tplRow?.cells.length ?? 0, ...op.rows.map((r) => r.length));
      // The writer keeps the template's column spans only when the new row has as many cells.
      const keepSpans = !!tplRow && tplRow.cells.length === cols;
      const rows: TableRow[] = op.rows.map((texts, k) => ({
        ...(tplRow?.o !== undefined ? { tpl: tplRow.o } : {}),
        ...(keepSpans && tplRow?.gridBefore ? { gridBefore: tplRow.gridBefore } : {}),
        cells: Array.from({ length: cols }, (_, c): TableCell => {
          const span = keepSpans ? tplRow?.cells[c]?.span : undefined;
          return { ...(span ? { span } : {}), paras: [cellLike(tplRow?.cells[c], texts[c] ?? "", `${op.id}.${op.prefix}${k}.${c}.0`)] };
        }),
      }));
      const next = [...t.rows];
      next.splice(op.at, 0, ...rows);
      extendMerges(next, op.at, rows.length);
      state[i] = { ...t, rows: next };
      return `在 ${op.id} 第 ${op.at + 1} 行插入 ${rows.length} 行`;
    }
    case "deleteRows": {
      const { i, t } = findTable(state, op.id);
      const drop = new Set(op.rows);
      for (const r of drop) if (r >= t.rows.length) throw new Error(`${op.id} 没有第 ${r + 1} 行。`);
      if (drop.size >= t.rows.length) throw new Error("不能删除表格的所有行；要删除整个表格请用 delete。");
      const rows = [...t.rows];
      for (const r of [...drop].sort((a, b) => a - b)) handOverMerges(rows, r, drop, op.id);
      state[i] = { ...t, rows: rows.filter((_, k) => !drop.has(k)) };
      return `删除 ${op.id} 的 ${drop.size} 行`;
    }
    case "addCols": {
      const { i, t } = findTable(state, op.id);
      const n = gridCount(t);
      if (op.at > n) throw new Error(`${op.id} 只有 ${n} 列，不能在第 ${op.at + 1} 列插入。`);
      const rows = t.rows.map((row, r): TableRow => {
        const before = row.gridBefore ?? 0;
        if (op.at < before) return { ...row, gridBefore: before + op.count };
        const starts = gridStarts(row);
        const k = starts.findIndex((s, j) => op.at < s + (row.cells[j]!.span ?? 1));
        // Inside a merged cell: it spans the new columns too.
        if (k >= 0 && starts[k]! < op.at) return { ...row, cells: row.cells.map((c, j) => (j === k ? { ...c, span: (c.span ?? 1) + op.count } : c)) };
        // Past the row's last cell (a row shorter than the grid): nothing there to put cells next to.
        const at = k >= 0 ? k : starts.length && op.at === starts.at(-1)! + (row.cells.at(-1)!.span ?? 1) ? row.cells.length : -1;
        if (at < 0) return row;
        // New cells take the formatting of the cell on their left (else on their right).
        const tpl = row.cells[at - 1] ?? row.cells[at];
        const fresh = Array.from({ length: op.count }, (_, x): TableCell => ({ paras: [cellLike(tpl, "", `${op.id}.${op.prefix}${r}.${x}.0`)] }));
        return { ...row, cells: [...row.cells.slice(0, at), ...fresh, ...row.cells.slice(at)] };
      });
      const grid = t.o !== undefined ? [...(t.grid ?? Array.from({ length: n }, (_, k) => k))] : undefined;
      grid?.splice(op.at, 0, ...Array<null>(op.count).fill(null));
      state[i] = { ...t, rows, ...(grid ? { grid } : {}) };
      return `在 ${op.id} 第 ${op.at + 1} 列插入 ${op.count} 列`;
    }
    case "deleteCols": {
      const { i, t } = findTable(state, op.id);
      const n = gridCount(t);
      const drop = new Set(op.cols);
      for (const c of drop) if (c >= n) throw new Error(`${op.id} 没有第 ${c + 1} 列（表格 ${n} 列）。`);
      if (drop.size >= n) throw new Error("不能删除表格的所有列；要删除整个表格请用 delete。");
      const gone = (from: number, to: number) => [...drop].filter((c) => c >= from && c < to).length;
      const rows = t.rows.map((row, r): TableRow => {
        const before = row.gridBefore ?? 0;
        const starts = gridStarts(row);
        const cells = row.cells.flatMap((c, j): TableCell[] => {
          const span = c.span ?? 1;
          const lost = gone(starts[j]!, starts[j]! + span);
          if (!lost) return [c];
          if (c.locked) throw new Error(`${op.id} 第 ${r + 1} 行第 ${j + 1} 列${c.locked}，不能删除。`);
          if (lost === span) return [];
          const { span: _s, ...rest } = c;
          return [span - lost > 1 ? { ...rest, span: span - lost } : rest];
        });
        if (!cells.length) throw new Error(`删除这些列后 ${op.id} 第 ${r + 1} 行就没有单元格了；请改为删除这一行。`);
        const { gridBefore: _g, ...rest } = row;
        const gb = before - gone(0, before);
        return { ...rest, ...(gb > 0 ? { gridBefore: gb } : {}), cells };
      });
      const grid = t.o !== undefined ? (t.grid ?? Array.from({ length: n }, (_, k) => k)).filter((_, k) => !drop.has(k)) : undefined;
      state[i] = { ...t, rows, ...(grid ? { grid } : {}) };
      return `删除 ${op.id} 的 ${drop.size} 列`;
    }
  }
}

function applyEdit(state: WordState, op: Extract<WordOp, { kind: "edit" }>): string {
  if (op.cell) {
    const { r, c } = op.cell;
    const { i, t } = findTable(state, op.id);
    const row = t.rows[r];
    const cell = row?.cells[c];
    if (!row || !cell) throw new Error(`${op.id} 没有第 ${r + 1} 行第 ${c + 1} 列。`);
    if (cell.locked) throw new Error(`${op.id} 第 ${r + 1} 行第 ${c + 1} 列${cell.locked}，不能修改。`);
    const old = cell.paras;
    const last = old.at(-1)!;
    // Which old paragraph each new one is: by position when their number is the same; after Enter or a
    // merge, the untouched ones before and after the change are matched by their text first, so the
    // paragraphs after it keep their own alignment, list and style instead of their neighbour's.
    const news = splitEdit(old, op.paras, op.links);
    const textOf = (runs: Run[]) => runs.map((x) => (isText(x) ? x.t : isInline(x) ? x.inline : "")).join("");
    const least = Math.min(old.length, news.length);
    let head = 0;
    let tail = 0;
    if (old.length !== news.length) {
      while (head < least && textOf(old[head]!.runs) === textOf(news[head]!)) head++;
      while (tail < least - head && textOf(old[old.length - 1 - tail]!.runs) === textOf(news[news.length - 1 - tail]!)) tail++;
    }
    const paras = keepMarks(
      news.map((runs, k): Para => {
        const fromEnd = news.length - k;
        const at = old.length === news.length || k < head ? k : fromEnd <= tail ? old.length - fromEnd : k < old.length - tail ? k : -1;
        const prev = old[at];
        if (prev) return sameRuns(prev.runs, runs) ? prev : { ...withoutRevisions(prev), runs };
        // A new paragraph: like the one before it (the one Enter was pressed in).
        return splitOff(old[Math.min(k, old.length - tail) - 1] ?? last, `${op.prefix}${k}`, runs);
      }),
      old,
    );
    if (paras.length === old.length && paras.every((p, k) => p === old[k])) return `${op.id} 没有变化`;
    const cells = row.cells.map((x, k): TableCell => (k === c ? { ...x, paras } : x));
    state[i] = { ...t, rows: t.rows.map((x, k) => (k === r ? { ...x, cells } : x)) };
    return `修改 ${op.id} 第 ${r + 1} 行第 ${c + 1} 列`;
  }
  const { i, p } = findPara(state, op.id, "编辑");
  const merged = (op.merge ?? []).map((id, k): Para => {
    const q = state[i + 1 + k];
    if (q?.id !== id) throw new Error(`${id} 不在 ${op.id} 之后，不能合并。`);
    if (q.type !== "p") throw new Error(`${id} 不是段落，不能合并。`);
    if (q.locked) throw new Error(`${id} ${q.locked}。`);
    return q;
  });
  // The last paragraph of the joined ones carries their section break, if any (moved to the last piece).
  const tail = merged.at(-1) ?? p;
  const section = hasSection(tail);
  if (merged.length && [p, ...merged.slice(0, -1)].some(hasSection)) throw new Error("分节符处的两段不能合并。");
  const pieces = splitEdit([p, ...merged], op.paras, op.links);
  const n = pieces.length;
  // Enter at the end of a heading starts body text, as in Word.
  const toBody = n > 1 && !pieces[n - 1]!.length && p.role !== "p" && p.role !== "quote";
  const made = pieces.map((runs, k): Para => {
    if (k === 0) {
      // A section break ends the last of the pieces (checked first: an unchanged first piece still loses it).
      if (n > 1 && section) {
        const base = sameRuns(p.runs, runs) ? p : withoutRevisions(p);
        return tail === p ? { ...base, runs, pPr: stripSection(p.pPr!) } : { ...base, runs };
      }
      if (!merged.length && sameRuns(p.runs, runs)) return p;
      const first = { ...withoutRevisions(p), runs };
      return section && tail !== p ? { ...first, pPr: withSection(p.pPr, tail.pPr!) } : first;
    }
    const next = splitOff(p, `${op.prefix}${k}`, runs, section && k === n - 1 ? tail.pPr : undefined);
    if (k === n - 1 && toBody) {
      next.role = "p";
      next.propsChanged = true;
      delete next.list;
    }
    return next;
  });
  // The body paragraph after a heading takes its formatting from body text nearby, not from the heading.
  const paras = keepMarks(made, [p, ...merged], toBody ? n - 1 : -1);
  if (n === 1 && !merged.length && paras[0] === p) return `${op.id} 没有变化`;
  state.splice(i, 1 + merged.length, ...paras);
  if (toBody) {
    const j = i + n - 1;
    matchNeighbors(state, j, 1);
    const q = state[j] as Para;
    if (section) state[j] = { ...q, pPr: withSection(q.pPr, tail.pPr!) };
  }
  if (merged.length) return `编辑 ${op.id}，合并 ${merged.join("、")}`;
  return n > 1 ? `编辑 ${op.id}，分为 ${n} 段` : `编辑 ${op.id}`;
}

/** `pPr` with its own section break (if any) replaced by the one in `from`. */
function withSection(pPr: string | undefined, from: string): string {
  const section = from.match(SECTION)![0];
  const base = stripSection(pPr ?? "");
  if (!base.endsWith("</w:pPr>")) return `<w:pPr>${section}</w:pPr>`; // none, or an empty <w:pPr/>
  // sectPr comes before a tracked property change, if any (schema order).
  const at = base.search(/<w:pPrChange\b/);
  return at >= 0 ? base.slice(0, at) + section + base.slice(at) : base.replace(/<\/w:pPr>$/, `${section}</w:pPr>`);
}

// ---- vertical merges ----

/** Grid column where each cell of a row starts. */
/** A new cell paragraph with `text`, formatted as the first paragraph of `tpl` (a neighbouring cell). */
function cellLike(tpl: TableCell | undefined, text: string, id: string): Para {
  const tplPara = tpl?.paras[0];
  const tplRun = tplPara?.runs.find(isText);
  const para = cellPara(text, id);
  return {
    ...para,
    ...(tplPara?.pPr ? { pPr: stripParagraphBreaks(tplPara.pPr) } : {}),
    ...(tplPara?.align ? { align: tplPara.align } : {}),
    runs: para.runs.map((r) => (isText(r) && tplRun?.rPr ? { ...r, rPr: stripRevisionMarks(tplRun.rPr), m: { ...tplRun.m, ...r.m } } : r)),
  };
}

const cellAtGrid = (row: TableRow | undefined, g: number): number => (row ? gridStarts(row).indexOf(g) : -1);

const isEmptyPara = (p: Para) => !paraText(p).trim();

/**
 * Row `r` is being deleted: a merged cell that starts in it passes the start (and its content)
 * to the first surviving row below that continues the merge, so the merge neither loses its text
 * nor attaches to the row above.
 */
function handOverMerges(rows: TableRow[], r: number, drop: Set<number>, id: string) {
  const row = rows[r]!;
  const starts = gridStarts(row);
  row.cells.forEach((cell, ci) => {
    if (cell.vMerge !== "restart") return;
    for (let k = r + 1; k < rows.length; k++) {
      const below = rows[k]!;
      const ni = cellAtGrid(below, starts[ci]!);
      const next = below.cells[ni];
      if (!next || next.vMerge !== "continue") return;
      if (drop.has(k)) continue;
      if (cell.locked) throw new Error(`${id} 第 ${r + 1} 行第 ${ci + 1} 列是合并单元格的起始格，且${cell.locked}，不能单独删除这一行。`);
      // Paragraphs move to another cell: they no longer match the original cell's XML.
      const moved = cell.paras.map(({ o: _o, ...p }): Para => p);
      const own = next.paras.some((p) => !isEmptyPara(p)) ? next.paras.map(({ o: _o, ...p }): Para => p) : [];
      const paras = next.locked ? next.paras : [...moved, ...own];
      rows[k] = { ...below, cells: below.cells.map((c, j): TableCell => (j === ni ? { ...next, vMerge: "restart", paras } : c)) };
      return;
    }
  });
}

/**
 * Rows inserted at `at` inside a vertical merge extend it (their empty cells continue the merge);
 * a cell given text there splits the merge instead, the row below starting a new one.
 */
function extendMerges(rows: TableRow[], at: number, count: number) {
  const above = rows[at - 1];
  const below = rows[at + count];
  if (!above || !below) return;
  const belowStarts = gridStarts(below);
  below.cells.forEach((cell, bi) => {
    if (cell.vMerge !== "continue") return;
    const g = belowStarts[bi]!;
    const ai = cellAtGrid(above, g);
    if (ai < 0 || !above.cells[ai]!.vMerge) return;
    let split = false;
    for (let k = at; k < at + count; k++) {
      const row = rows[k]!;
      const ni = cellAtGrid(row, g);
      const c = row.cells[ni];
      if (!c) {
        split = true;
        continue;
      }
      if (split || c.paras.some((p) => !isEmptyPara(p))) {
        split = true;
        continue;
      }
      rows[k] = { ...row, cells: row.cells.map((x, j): TableCell => (j === ni ? { ...x, vMerge: "continue" } : x)) };
    }
    if (split) {
      const b = rows[at + count]!;
      rows[at + count] = { ...b, cells: b.cells.map((x, j): TableCell => (j === bi ? { ...x, vMerge: "restart" } : x)) };
    }
  });
}

function describeMarks(m: Marks): string {
  const parts: string[] = [];
  const flag = (v: boolean | undefined, on: string, off: string) => v !== undefined && parts.push(v ? on : off);
  flag(m.bold, "加粗", "取消加粗");
  flag(m.italic, "斜体", "取消斜体");
  flag(m.underline, "下划线", "取消下划线");
  flag(m.strike, "删除线", "取消删除线");
  if (m.color !== undefined) parts.push(m.color ? `文字颜色 #${m.color.replace(/^#/, "")}` : "默认颜色");
  if (m.highlight !== undefined) parts.push(m.highlight ? `突出显示 ${m.highlight}` : "去掉突出显示");
  if (m.size !== undefined) parts.push(m.size ? `字号 ${m.size} 磅` : "默认字号");
  if (m.font !== undefined) parts.push(m.font ? `字体 ${m.font}` : "默认字体");
  return parts.join("，") || "无变化";
}

// ---- diff ----

export type WordDiff = {
  /** Blocks present before and after with different content: their content before. */
  changed: { id: string; before: Block; textChanged: boolean }[];
  inserted: string[];
  /** Removed blocks, with the id of the block they followed in the new order (null: at the top). */
  deleted: { after: string | null; block: Block }[];
  moved: string[];
};

export type WordChangeSummary = { rewritten: number; formatted: number; inserted: number; deleted: number; moved: number };

function textOf(b: Block): string {
  if (b.type === "p") return paraText(b);
  if (b.type === "opaque") return b.text;
  return b.rows.map((r) => r.cells.map(cellText).join("\t")).join("\n");
}

export function diffBlocks(before: Block[], after: Block[]): WordDiff {
  const beforeById = new Map(before.map((b) => [b.id, b]));
  const afterIds = new Set(after.map((b) => b.id));
  const inserted = after.filter((b) => !beforeById.has(b.id)).map((b) => b.id);
  const changed: WordDiff["changed"] = [];
  for (const b of after) {
    const old = beforeById.get(b.id);
    if (old && old !== b && JSON.stringify(old) !== JSON.stringify(b)) changed.push({ id: b.id, before: old, textChanged: textOf(old) !== textOf(b) });
  }
  // Moved: common blocks outside the longest common subsequence of their order.
  const a = before.filter((b) => afterIds.has(b.id)).map((b) => b.id);
  const c = after.filter((b) => beforeById.has(b.id)).map((b) => b.id);
  const moved = diffSeq(a, c)
    .filter((s) => s.op === "ins")
    .map((s) => c[(s as { b: number }).b]!);
  const deleted: WordDiff["deleted"] = [];
  let lastKept: string | null = null;
  // A deletion is shown after the nearest earlier block that stayed in place.
  const movedSet = new Set(moved);
  for (const b of before) {
    if (!afterIds.has(b.id)) deleted.push({ after: lastKept, block: b });
    else if (!movedSet.has(b.id)) lastKept = b.id;
  }
  return { changed, inserted, deleted, moved };
}

export function summarizeWordDiff(d: WordDiff): WordChangeSummary {
  return {
    rewritten: d.changed.filter((c) => c.textChanged).length,
    formatted: d.changed.filter((c) => !c.textChanged).length,
    inserted: d.inserted.length,
    deleted: d.deleted.filter((x) => !(x.block.type === "opaque" && x.block.hidden)).length,
    moved: d.moved.length,
  };
}

export function describeWordChanges(s: WordChangeSummary, logs: string[] = []): string {
  const parts = [
    s.rewritten && `改写 ${s.rewritten} 处`,
    s.inserted && `新增 ${s.inserted} 个块`,
    s.deleted && `删除 ${s.deleted} 个块`,
    s.moved && `移动 ${s.moved} 个块`,
    s.formatted && `调整格式 ${s.formatted} 处`,
  ].filter(Boolean);
  if (parts.length) return parts.join("，");
  return logs.length ? logs.join("；") : "没有实际变化";
}
