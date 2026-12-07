import { z } from "zod";

/**
 * Word draft operations. They address top-level blocks by id (`b12` from the file, `n…` for
 * blocks the draft inserted) and are stored in the draft file, so they must replay identically:
 * anything random (ids of new blocks) is fixed when the op is created.
 */

export const marksSchema = z
  .object({
    bold: z.boolean(),
    italic: z.boolean(),
    underline: z.boolean(),
    strike: z.boolean(),
    color: z.string().regex(/^(#?[0-9A-Fa-f]{6})?$/).describe("十六进制颜色如 FF0000；空字符串=恢复默认"),
    highlight: z.string().describe("突出显示：yellow/green/cyan/magenta/red/blue/lightGray，或十六进制底色；空字符串=去掉"),
    size: z.number().min(0).max(400).describe("字号（磅），如 10.5、12、16；0=恢复默认"),
    font: z.string().describe("字体名，如 宋体、微软雅黑、Times New Roman；空字符串=恢复默认"),
  })
  .partial();

/** A piece of a manually edited paragraph: text with its formatting, or an object kept by its placeholder. */
export const editUnitSchema = z.union([
  z.object({ t: z.string(), m: marksSchema.optional(), l: z.string().optional() }),
  z.object({ inline: z.string() }),
]);

const anchor = { after: z.string().optional(), before: z.string().optional() };

export const wordOpSchema = z.discriminatedUnion("kind", [
  /** Rewrite a paragraph; `text` is in inline markup. */
  z.object({ kind: z.literal("rewrite"), id: z.string(), text: z.string(), dropInline: z.boolean().optional() }),
  /** Plain-text find/replace in the listed paragraphs (resolved when the op is created). */
  z.object({
    kind: z.literal("replace"),
    ids: z.array(z.string()).min(1),
    find: z.string().min(1),
    replace: z.string(),
    regex: z.boolean().optional(),
    caseSensitive: z.boolean().optional(),
    /** A literal find starting / ending with a Latin letter or digit doesn't match inside a longer word. */
    wholeWord: z.boolean().optional(),
  }),
  z.object({ kind: z.literal("insert"), ...anchor, markdown: z.string(), prefix: z.string() }),
  z.object({ kind: z.literal("delete"), ids: z.array(z.string()).min(1) }),
  z.object({ kind: z.literal("move"), ids: z.array(z.string()).min(1), ...anchor }),
  z.object({
    kind: z.literal("style"),
    ids: z.array(z.string()).min(1),
    role: z.enum(["p", "title", "h1", "h2", "h3", "h4", "h5", "h6", "quote"]).optional(),
    list: z.enum(["bullet", "number", "none"]).optional(),
    level: z.number().int().min(0).max(8).optional(),
    align: z.enum(["left", "center", "right", "justify"]).optional(),
  }),
  /** Character formatting of whole paragraphs (tables: every cell), or only of `find` matches. */
  z.object({
    kind: z.literal("format"),
    ids: z.array(z.string()).min(1),
    find: z.string().optional(),
    caseSensitive: z.boolean().optional(),
    wholeWord: z.boolean().optional(),
    marks: marksSchema,
  }),
  z.object({
    kind: z.literal("cell"),
    id: z.string(),
    r: z.number().int().min(0),
    c: z.number().int().min(0),
    text: z.string(),
    dropInline: z.boolean().optional(),
  }),
  z.object({ kind: z.literal("addRows"), id: z.string(), at: z.number().int().min(0), rows: z.array(z.array(z.string())).min(1), prefix: z.string() }),
  z.object({ kind: z.literal("deleteRows"), id: z.string(), rows: z.array(z.number().int().min(0)).min(1) }),
  /** `count` empty columns before grid column `at` (= the column count: after the last). */
  z.object({ kind: z.literal("addCols"), id: z.string(), at: z.number().int().min(0), count: z.number().int().min(1).max(50), prefix: z.string() }),
  /** Grid columns (0-based); a merged cell loses the columns it spans that go. */
  z.object({ kind: z.literal("deleteCols"), id: z.string(), cols: z.array(z.number().int().min(0)).min(1) }),
  /**
   * A manual edit from the preview (not offered to the agent): the new content of a paragraph, or of
   * a table cell, as one list of units per resulting paragraph. Extra paragraphs (the user pressed
   * Enter) get ids `prefix + k`. `merge`: the paragraphs right after `id` that were joined into it
   * (Backspace at the start of the next one / Delete at the end of this one); they are removed.
   */
  z.object({
    kind: z.literal("edit"),
    id: z.string(),
    cell: z.object({ r: z.number().int().min(0), c: z.number().int().min(0) }).optional(),
    paras: z.array(z.array(editUnitSchema)).min(1),
    merge: z.array(z.string()).optional(),
    prefix: z.string(),
    /** The units carry their hyperlinks (`l`): text without one ends up in none. */
    links: z.boolean().optional(),
  }),
]);

export type WordOp = z.infer<typeof wordOpSchema>;

/** Block renames of one save of manual edits (old id -> new id), or null when they aren't known. */
export type WordRenames = Record<string, string> | null;

/** `id` after the renames in `maps`; undefined when one of them isn't known. */
export function renameBlockId(id: string, maps: WordRenames[]): string | undefined {
  let cur = id;
  for (const m of maps) {
    if (!m) return undefined;
    cur = m[cur] ?? cur;
    // Deleted in that save: its id, if seen again, is another block's.
    if (cur === GONE) return undefined;
  }
  return cur;
}

/** In a rename map: the block was deleted (its old id may since be another block's). */
export const GONE = "";

/** `op` with its block ids renamed by `maps`; null when a rename isn't known. */
export function renameWordOp(op: WordOp, maps: WordRenames[]): WordOp | null {
  if (!maps.length) return op;
  if (maps.includes(null)) return null;
  let gone = false;
  const to = (id: string) => {
    const next = renameBlockId(id, maps);
    if (next === undefined) gone = true;
    return next ?? id;
  };
  const o = { ...op } as Record<string, unknown>;
  for (const k of ["id", "after", "before"]) if (typeof o[k] === "string") o[k] = to(o[k] as string);
  for (const k of ["ids", "merge"]) if (Array.isArray(o[k])) o[k] = (o[k] as string[]).map(to);
  // A block it names was deleted: it must not land on the block that has its id now.
  return gone ? null : (o as WordOp);
}

/**
 * The renames a save made: `before` are the block ids of the draft, `after` those of the file read
 * back (numbered by position). Undefined when no id changed, null when the blocks don't line up.
 */
export function blockRenames(before: string[], after: string[], saved: string[] = []): WordRenames | undefined {
  if (after.length !== before.length) return null;
  const changed = before.map((id, i) => [id, after[i]!] as const).filter(([a, b]) => a !== b);
  if (!changed.length) return undefined;
  // `saved`: the ids of the file before the save. Those the draft deleted are marked, so an edit made
  // on one of them isn't taken for an edit of the block that has that id after the save.
  const kept = new Set(before);
  return Object.fromEntries([...saved.filter((id) => !kept.has(id)).map((id) => [id, GONE] as const), ...changed]);
}

/**
 * Renames as text for the model, runs of numbered blocks moved by the same amount as one range
 * (`b3–b40 → b4–b41`). Null when there are too many pieces to list.
 */
export function describeRenames(renames: Record<string, string>, max = 12): string | null {
  const num = (id: string) => (/^b\d+$/.test(id) ? Number(id.slice(1)) : null);
  const groups: { from: [string, string]; to: [string, string] }[] = [];
  let prev: { a: number; b: number } | null = null;
  for (const [from, to] of Object.entries(renames)) {
    const a = num(from);
    const b = num(to);
    const g = groups.at(-1);
    if (g && prev && a !== null && b !== null && a === prev.a + 1 && b === prev.b + 1) {
      g.from[1] = from;
      g.to[1] = to;
    } else groups.push({ from: [from, from], to: [to, to] });
    prev = a !== null && b !== null ? { a, b } : null;
  }
  if (groups.length > max) return null;
  const span = ([x, y]: [string, string]) => (x === y ? x : `${x}–${y}`);
  return groups.map((g) => `${span(g.from)} → ${span(g.to)}`).join("，");
}
