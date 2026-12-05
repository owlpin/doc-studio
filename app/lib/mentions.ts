/**
 * `@文件名` references in the chat input. They are plain text (so they read naturally in the
 * message and in the transcript); which document each one means is resolved when sending.
 */

/** Drag payload of a document row (dropped on the chat input, it becomes an @ reference). */
export const DOC_DRAG_TYPE = "application/x-doc-studio-doc";

export type MentionDoc = { id: string; name: string; format: string; createdAt?: string; external?: boolean };
/**
 * `external`: picked from the computer for this message, not in the workspace (read-only to the
 * agent); `token` is how the message refers to it: `[文件名]`, or `[<its path>]` for one from the computer.
 */
export type MentionRef = { docId: string; name: string; format: string; external?: true; token?: string };

/**
 * A file referenced in the chat input by `token`: a workspace document as `[文件名]`, a file picked
 * from the computer as `[<its path>]`.
 */
export type FileRef<D = { id: string; name: string; format: string }> = { token: string; doc: D };

/** A file reference in a message: a name or path with an extension, in brackets (`[销售.xlsx]`, `[/Users/…/a.csv]`). */
export const FILE_TOKEN_PATTERN = /\[[^[\]\n]+\.[A-Za-z0-9]{1,5}\]/gu;

/** The input token for a file: its name, or its path for one from the computer. */
export const fileToken = (nameOrPath: string) => `[${nameOrPath}]`;

/** A file token for `doc`: the path it was picked from when it is from the computer, else its name. */
export function docToken(doc: { name: string; external?: boolean; source: { kind: string; originalPath?: string } }): string {
  return fileToken(doc.external && doc.source.originalPath ? doc.source.originalPath : doc.name);
}

export type Segment = { text: string } | { doc: MentionDoc; text: string };

const startsMention = (text: string, at: number) => text[at] === "@" && (at === 0 || /\s/.test(text[at - 1]!));

/** The `@query` being typed just before the caret, if any (an "@" at a line start or after whitespace, no whitespace since). */
export function mentionQuery(text: string, caret: number): { start: number; query: string } | null {
  for (let i = caret - 1; i >= 0; i--) {
    const ch = text[i]!;
    if (/\s/.test(ch)) return null;
    if (ch === "@") return startsMention(text, i) ? { start: i, query: text.slice(i + 1, caret) } : null;
  }
  return null;
}

/** Replace the `@query` at [start, caret) with `@name `. */
export function insertMention(text: string, start: number, caret: number, name: string): { text: string; caret: number } {
  const token = `@${name} `;
  const rest = text.slice(caret).replace(/^ /, "");
  return { text: text.slice(0, start) + token + rest, caret: start + token.length };
}

/** Insert `@` at the caret (with a space before it when needed) to start a mention. */
export function startMention(text: string, caret: number): { text: string; caret: number } {
  const before = text.slice(0, caret);
  const lead = before === "" || /\s$/.test(before) ? "@" : " @";
  return { text: before + lead + text.slice(caret), caret: caret + lead.length };
}

export type MentionRow<T> = { doc: T; child: boolean };

/**
 * The picker's rows, grouped like the document panel: each original, then its derived files indented.
 * A group shows when any of its documents matches (its original always heads it, for context);
 * the open document's group first, then the newest originals. Derived files are always listed
 * (with a query, only the ones that match).
 */
export function groupDocs<T extends MentionDoc & { rootId?: string }>(
  docs: T[],
  query: string,
  activeId?: string | null,
): MentionRow<T>[] {
  const q = query.toLowerCase();
  const hit = (d: T) => d.name.toLowerCase().includes(q);
  const ids = new Set(docs.map((d) => d.id));
  const rootOf = (d: T) => (d.rootId && ids.has(d.rootId) ? d.rootId : d.id);
  const members = new Map<string, T[]>();
  for (const d of docs) members.set(rootOf(d), [...(members.get(rootOf(d)) ?? []), d]);
  const active = docs.find((d) => d.id === activeId);
  const activeRoot = active ? rootOf(active) : undefined;
  return [...members.entries()]
    .map(([id, all]) => ({ root: all.find((d) => d.id === id)!, children: all.filter((d) => d.id !== id) }))
    .filter((g) => hit(g.root) || g.children.some(hit))
    .sort(
      (a, b) =>
        Number(b.root.id === activeRoot) - Number(a.root.id === activeRoot) || (b.root.createdAt ?? "").localeCompare(a.root.createdAt ?? ""),
    )
    .flatMap((g) => [{ doc: g.root, child: false }, ...g.children.filter((d) => !q || hit(d)).map((doc) => ({ doc, child: true }))]);
}

/**
 * Split text into plain parts and mentions. A mention is "@" + the longest document name that
 * follows it; `picked` (name -> docId, from the picker) decides between documents of the same name.
 */
export function splitMentions(text: string, docs: MentionDoc[], picked?: ReadonlyMap<string, string>): Segment[] {
  const byName = new Map<string, MentionDoc[]>();
  for (const d of docs) byName.set(d.name, [...(byName.get(d.name) ?? []), d]);
  const names = [...byName.keys()].sort((a, b) => b.length - a.length);
  const out: Segment[] = [];
  let plain = "";
  for (let i = 0; i < text.length; i++) {
    const name = startsMention(text, i) ? names.find((n) => text.startsWith(n, i + 1)) : undefined;
    if (!name) {
      plain += text[i];
      continue;
    }
    const same = byName.get(name)!;
    const id = picked?.get(name);
    const doc = same.find((d) => d.id === id) ?? [...same].sort((a, b) => (b.createdAt ?? "").localeCompare(a.createdAt ?? ""))[0]!;
    if (plain) out.push({ text: plain });
    plain = "";
    out.push({ doc, text: `@${name}` });
    i += name.length;
  }
  if (plain) out.push({ text: plain });
  return out;
}

/**
 * `[文件名]` tokens typed by hand (not inserted by the picker) that name a workspace document, in the order they
 * appear: they look like references in the message, so they are sent as ones. Of several documents with the
 * name, the newest.
 */
export function resolveTypedTokens(text: string, docs: MentionDoc[]): (MentionRef & { at: number })[] {
  const refs: (MentionRef & { at: number })[] = [];
  for (const m of text.matchAll(FILE_TOKEN_PATTERN)) {
    const name = m[0].slice(1, -1);
    const doc = docs
      .filter((d) => d.name === name && !d.external)
      .sort((a, b) => (b.createdAt ?? "").localeCompare(a.createdAt ?? ""))[0];
    if (doc) refs.push({ docId: doc.id, name: doc.name, format: doc.format, token: m[0], at: m.index });
  }
  return refs;
}

/** The documents a message refers to, in order, without duplicates. */
export function resolveMentions(text: string, docs: MentionDoc[], picked?: ReadonlyMap<string, string>): MentionRef[] {
  const seen = new Set<string>();
  const refs: MentionRef[] = [];
  for (const s of splitMentions(text, docs, picked)) {
    if (!("doc" in s) || seen.has(s.doc.id)) continue;
    seen.add(s.doc.id);
    refs.push({ docId: s.doc.id, name: s.doc.name, format: s.doc.format, ...(s.doc.external ? { external: true as const } : {}) });
  }
  return refs;
}
