/**
 * Selections in the preview as context for the chat: the live one (whatever is selected now, in the
 * open document) and the ones the user added to the conversation. An added selection is written into
 * the message as a reference token (`[汇总!A7:B10]`) at the caret, among the words, like `@文件名`;
 * it may come from any document or sheet.
 */
import type { PreviewSelection } from "../components/preview/PreviewPanel";
import { rangeLabel } from "../components/preview/rangeLabel";

export type ContextSelection = {
  /** Identity for de-duplication: the document and what is selected in it. */
  key: string;
  docId: string;
  docName: string;
  format: "excel" | "word";
  /** What the agent gets: `销售!B2:D120`, or `b12–b14：「选中的文字」`. */
  ref: string;
  /** Short text for the chip. */
  label: string;
  /** Full selected text (Word), shown on hover. */
  title?: string;
  /** Where it is in the preview (to go back to it when its reference is clicked). */
  at: PreviewSelection;
};

/** Sheet name as written in a reference: quoted when it has spaces or punctuation. */
export function sheetRef(name: string) {
  return /^[\p{L}\p{N}_]+$/u.test(name) ? name : `'${name.replace(/'/g, "''")}'`;
}

export function clip(text: string, max: number): string {
  const t = text.replace(/\s+/g, " ");
  return t.length > max ? `${t.slice(0, max)}…` : t;
}

export function toContextSelection(sel: PreviewSelection, doc: { id: string; name: string }): ContextSelection {
  if ("word" in sel) {
    const { from, to, text } = sel.word;
    const span = from === to ? from : `${from}–${to}`;
    const ref = `${span}：「${clip(text, 2000)}」`;
    return { key: `${doc.id}|${ref}`, docId: doc.id, docName: doc.name, format: "word", ref, label: `${span} 「${clip(text, 16)}」`, title: text, at: sel };
  }
  const ref = `${sheetRef(sel.sheet)}!${rangeLabel(sel.sel)}`;
  return { key: `${doc.id}|${ref}`, docId: doc.id, docName: doc.name, format: "excel", ref, label: ref, at: sel };
}

/**
 * A selection added to the conversation: its reference `token` sits in the chat input, among the words.
 * `aliases`: tokens it was written as before (with or without the file name), still recognized in a draft.
 */
export type PinnedSelection = ContextSelection & { token: string; aliases?: string[] };

const spellings = (p: PinnedSelection) => [p.token, ...(p.aliases ?? [])];
const withAlias = (p: PinnedSelection, token: string): PinnedSelection =>
  token === p.token ? p : { ...p, token, aliases: [...new Set([...(p.aliases ?? []), p.token])].filter((t) => t !== token) };

/** A file name short enough for a reference: a long stem is cut (`陕西和泰惠健科技控股….xlsx`), the extension kept. */
export function shortDocName(name: string, max = 10): string {
  const dot = name.lastIndexOf(".");
  const stem = dot > 0 ? name.slice(0, dot) : name;
  const ext = dot > 0 ? name.slice(dot) : "";
  const chars = [...stem];
  return chars.length > max ? `${chars.slice(0, max).join("")}…${ext}` : name;
}

/**
 * The reference written into the message: `[汇总!A7:B10]`, `[b3–b5「开头几个字…」]` for a selection in the
 * document open now (`activeDocId`), with the (shortened) file name before it for any other document:
 * `[销售.xlsx 汇总!A7:B10]`. If another added selection already has that token, the full name tells them apart
 * (numbered when two documents share it).
 */
/**
 * Tokens written this run, and the selection each stands for: a click on one in a sent message goes back
 * to it. A token is never reused for another selection (two documents' `[Sheet1!A1:B2]`), so it stays
 * unambiguous for the messages already sent.
 */
export const writtenTokens = new Map<string, ContextSelection>();

export function selectionToken(sel: ContextSelection, others: readonly PinnedSelection[], activeDocId: string | null | undefined): string {
  // 「」 in the excerpt would end the reference early: shown as 『』.
  const excerpt = clip(sel.title ?? "", 8).replace(/「/g, "『").replace(/」/g, "』");
  const short = sel.format === "word" ? `${sel.label.split(" ")[0]}「${excerpt}」` : sel.ref;
  const taken = (t: string) => others.some((p) => p.key !== sel.key && p.token === t) || (writtenTokens.get(t)?.key ?? sel.key) !== sel.key;
  const token = sel.docId === activeDocId ? `[${short}]` : `[${shortDocName(sel.docName)} ${short}]`;
  if (!taken(token)) return token;
  const full = `[${sel.docName} ${short}]`;
  if (!taken(full)) return full;
  // Two documents with the same name: number them.
  for (let n = 2; ; n++) {
    const numbered = `[${sel.docName}(${n}) ${short}]`;
    if (!taken(numbered)) return numbered;
  }
}

export function pinSelection(
  pinned: readonly PinnedSelection[],
  sel: ContextSelection,
  activeDocId: string | null | undefined,
): { pinned: PinnedSelection[]; token: string } {
  const token = selectionToken(sel, pinned, activeDocId);
  const has = pinned.some((p) => p.key === sel.key);
  return { pinned: has ? pinned.map((p) => (p.key === sel.key ? withAlias(p, token) : p)) : [...pinned, { ...sel, token }], token };
}

/**
 * Rewrite the tokens in the chat input for the document open now (file names on or off), keeping the
 * caret where it was relative to the text. null when every token already reads right.
 */
export function retoken(
  text: string,
  caret: number,
  pinned: readonly PinnedSelection[],
  activeDocId: string | null | undefined,
): { text: string; caret: number; pinned: PinnedSelection[] } | null {
  // A draft carried from another panel may still spell a token the way it was before the last rewrite.
  const used = pinned.filter((p) => spellings(p).some((t) => text.includes(t)));
  if (!used.length) return null;
  const next: PinnedSelection[] = [];
  const renamed = new Map<string, string>();
  for (const p of pinned) {
    if (!used.includes(p)) {
      next.push(p);
      continue;
    }
    // Unique among the tokens decided so far and the ones left as they are.
    const token = selectionToken(p, [...next, ...pinned.filter((q) => !used.includes(q))], activeDocId);
    for (const t of spellings(p)) if (t !== token && text.includes(t)) renamed.set(t, token);
    next.push(withAlias(p, token));
  }
  if (!renamed.size) return null;
  let out = "";
  let oldAt = 0;
  let newCaret = caret;
  for (const seg of tokenSegments(text, used.flatMap(spellings))) {
    const repl = seg.token ? (renamed.get(seg.text) ?? seg.text) : seg.text;
    const end = oldAt + seg.text.length;
    if (caret >= end) newCaret += repl.length - seg.text.length;
    else if (caret > oldAt && seg.token) newCaret = out.length + repl.length; // inside a token: after it
    out += repl;
    oldAt = end;
  }
  return { text: out, caret: newCaret, pinned: next };
}

/** Insert `token` at the caret, with a space on each side unless there is one already. */
export function insertToken(text: string, caret: number, token: string): { text: string; caret: number } {
  const before = text.slice(0, caret);
  const after = text.slice(caret);
  const lead = before === "" || /\s$/.test(before) ? "" : " ";
  const trail = /^\s/.test(after) ? "" : " ";
  const ins = lead + token + trail;
  return { text: before + ins + after, caret: caret + ins.length };
}

/**
 * What a message carries: the added selections whose token is still in its text, in the order they
 * appear, then the live selection unless it is one of them.
 */
export function sentSelections(pinned: readonly PinnedSelection[], text: string, live: ContextSelection | null): (ContextSelection & { token?: string })[] {
  const used = pinned
    .map((p) => ({ p, at: text.indexOf(p.token) }))
    .filter((x) => x.at >= 0)
    .sort((a, b) => a.at - b.at)
    .map((x) => x.p);
  return live && !used.some((s) => s.key === live.key) ? [...used, live] : used;
}

/** Selection references in a sent message, for showing them as chips: `[…!A1:B2]`, `[b3–b5「…」]`. */
// Block ids: b12 for paragraphs of the file, n1a2b_0 for ones typed and not saved yet.
export const TOKEN_PATTERN = /\[(?:[^[\]\n]+ )?(?:(?:'[^'\n]+'|[^[\]\n' ]+)![A-Z]{1,3}\d+(?::[A-Z]{1,3}\d+)?|[bn]\w*(?:–[bn]\w*)?「[^」\n]*」)\]/gu;

/** Split `text` around occurrences of `tokens` (for highlighting them in the chat input). */
export function tokenSegments(text: string, tokens: readonly string[]): { text: string; token: boolean }[] {
  const list = [...new Set(tokens)].filter(Boolean).sort((a, b) => b.length - a.length);
  const out: { text: string; token: boolean }[] = [];
  let plain = "";
  for (let i = 0; i < text.length; ) {
    const t = text[i] === "[" ? list.find((tok) => text.startsWith(tok, i)) : undefined;
    if (!t) {
      plain += text[i++];
      continue;
    }
    if (plain) out.push({ text: plain, token: false });
    plain = "";
    out.push({ text: t, token: true });
    i += t.length;
  }
  if (plain) out.push({ text: plain, token: false });
  return out;
}

/** `text` without `tokens`: what was typed around the references, once they have been sent. */
export function withoutTokens(text: string, tokens: readonly string[]): string {
  return tokenSegments(text, tokens)
    .filter((seg) => !seg.token)
    .map((seg) => seg.text)
    .join("")
    .replace(/[ \t]{2,}/g, " ")
    .trim();
}

/** The token the caret is inside of (not at its edges), e.g. to go to that selection on a click. */
export function tokenAt(text: string, caret: number, tokens: readonly string[]): string | undefined {
  let at = 0;
  for (const seg of tokenSegments(text, tokens)) {
    const end = at + seg.text.length;
    if (seg.token && caret > at && caret < end) return seg.text;
    if (end >= caret) return undefined;
    at = end;
  }
  return undefined;
}

/** [start, end) of the token the caret is inside of (not at its edges). */
export function tokenRangeAt(text: string, caret: number, tokens: readonly string[]): [number, number] | undefined {
  return tokenRanges(text, tokens).find(([s, e]) => caret > s && caret < e);
}

/** [start, end) of each token occurrence in `text`. */
function tokenRanges(text: string, tokens: readonly string[]): [number, number][] {
  const out: [number, number][] = [];
  let at = 0;
  for (const seg of tokenSegments(text, tokens)) {
    if (seg.token) out.push([at, at + seg.text.length]);
    at += seg.text.length;
  }
  return out;
}

/**
 * Tokens move as one character: the caret position after an arrow key from `pos`, or undefined when no
 * token is in the way (the textarea moves the caret itself).
 */
export function tokenStep(text: string, tokens: readonly string[], pos: number, dir: -1 | 1): number | undefined {
  for (const [s, e] of tokenRanges(text, tokens)) {
    if (dir < 0 && pos > s && pos <= e) return s;
    if (dir > 0 && pos >= s && pos < e) return e;
  }
  return undefined;
}

/** Backspace (dir -1) / Delete (dir 1) at the caret removes a whole token; undefined when none is there. */
export function tokenDelete(text: string, tokens: readonly string[], caret: number, dir: -1 | 1): { text: string; caret: number } | undefined {
  for (const [s, e] of tokenRanges(text, tokens)) {
    if ((dir < 0 && caret > s && caret <= e) || (dir > 0 && caret >= s && caret < e)) return { text: text.slice(0, s) + text.slice(e), caret: s };
  }
  return undefined;
}
