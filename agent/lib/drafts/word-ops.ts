import { z } from "zod";
import { markdownToBlocks } from "../formats/word/markdown";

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
  /** `skip`: indices (the number after `prefix` in their ids) of inserted blocks rejected in review. */
  z.object({ kind: z.literal("insert"), ...anchor, markdown: z.string(), prefix: z.string(), skip: z.array(z.number().int().min(0)).optional() }),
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
    default:
      return op.ids;
  }
}

/** Index of an inserted block (`<prefix><n>`, or a paragraph inside it) within its insert op. */
function insertedIndex(op: Extract<WordOp, { kind: "insert" }>, id: string): number | undefined {
  if (!id.startsWith(op.prefix)) return undefined;
  const m = /^\d+/.exec(id.slice(op.prefix.length));
  return m ? Number(m[0]) : undefined;
}

export function touches(op: WordOp, id: string): boolean {
  if (op.kind === "insert") {
    const k = insertedIndex(op, id);
    return k !== undefined && !op.skip?.includes(k);
  }
  return opTargets(op).some((t) => (t.endsWith("*") ? id.startsWith(t.slice(0, -1)) : t === id));
}

/** The op without block `id`, or null if nothing is left of it. */
export function withoutBlock(op: WordOp, id: string): WordOp | null {
  if (!touches(op, id)) return op;
  if (op.kind === "insert") {
    // Only that block of a multi-block insert goes.
    const skip = [...(op.skip ?? []), insertedIndex(op, id)!].sort((a, b) => a - b);
    const left = markdownToBlocks(op.markdown, op.prefix).filter((b) => !skip.includes(Number(b.id.slice(op.prefix.length))));
    return left.length ? { ...op, skip } : null;
  }
  if (!("ids" in op)) return null;
  const ids = op.ids.filter((x) => x !== id);
  return ids.length ? { ...op, ids } : null;
}
