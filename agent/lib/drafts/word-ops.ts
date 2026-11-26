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

/** A piece of a manually edited paragraph: text with bold/italic, or an object kept by its placeholder. */
export const editUnitSchema = z.union([
  z.object({ t: z.string(), b: z.boolean().optional(), i: z.boolean().optional() }),
  z.object({ inline: z.string() }),
]);
export type EditUnit = z.infer<typeof editUnitSchema>;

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
  z.object({ kind: z.literal("format"), ids: z.array(z.string()).min(1), find: z.string().optional(), marks: marksSchema }),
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
  /**
   * A manual edit from the preview (not offered to the agent): the new content of a paragraph,
   * or of a table cell, as one list of units per resulting paragraph. Extra paragraphs (the
   * user pressed Enter) get ids `prefix + k`.
   */
  z.object({
    kind: z.literal("edit"),
    id: z.string(),
    cell: z.object({ r: z.number().int().min(0), c: z.number().int().min(0) }).optional(),
    paras: z.array(z.array(editUnitSchema)).min(1),
    prefix: z.string(),
  }),
]);

export type WordOp = z.infer<typeof wordOpSchema>;

/** Block ids an op touches (for rejecting one change in review). */
export function opTargets(op: WordOp): string[] {
  switch (op.kind) {
    case "rewrite":
    case "cell":
    case "addRows":
    case "deleteRows":
      return [op.id];
    case "insert":
      return [`${op.prefix}*`];
    case "edit":
      return [op.id, `${op.prefix}*`];
    default:
      return op.ids;
  }
}

export function touches(op: WordOp, id: string): boolean {
  return opTargets(op).some((t) => (t.endsWith("*") ? id.startsWith(t.slice(0, -1)) : t === id));
}

/** The op without block `id`, or null if nothing is left of it. */
export function withoutBlock(op: WordOp, id: string): WordOp | null {
  if (!touches(op, id)) return op;
  if (!("ids" in op)) return null;
  const ids = op.ids.filter((x) => x !== id);
  return ids.length ? { ...op, ids } : null;
}
