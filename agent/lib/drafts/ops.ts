import { z } from "zod";
import { transformOpSchema } from "../formats/excel/schemas";

/**
 * Primitive draft operations. Manual edits in the preview and agent tools produce the same
 * ops, so undo, change highlighting and saving work identically for both. Coordinates are
 * 0-based and A1-aligned (r 0 = Excel row 1, c 0 = column A) in the state the op applies to.
 */
const cellValue = z.union([z.string(), z.number(), z.boolean(), z.null()]);

export const draftOpSchema = z.discriminatedUnion("kind", [
  z.object({
    kind: z.literal("setCells"),
    sheet: z.string(),
    /** f: formula without the leading "=" (the value is then only a cached result). */
    cells: z.array(z.object({ r: z.number().int().min(0), c: z.number().int().min(0), v: cellValue, f: z.string().optional() })),
  }),
  /** Clear values and formulas in a rectangle (inclusive), without listing every cell. */
  z.object({
    kind: z.literal("clearRange"),
    sheet: z.string(),
    r0: z.number().int().min(0),
    r1: z.number().int().min(0),
    c0: z.number().int().min(0),
    c1: z.number().int().min(0),
  }),
  z.object({ kind: z.literal("insertRows"), sheet: z.string(), at: z.number().int().min(0), count: z.number().int().min(1) }),
  z.object({ kind: z.literal("deleteRows"), sheet: z.string(), at: z.number().int().min(0), count: z.number().int().min(1) }),
  z.object({ kind: z.literal("insertCols"), sheet: z.string(), at: z.number().int().min(0), count: z.number().int().min(1) }),
  z.object({ kind: z.literal("deleteCols"), sheet: z.string(), at: z.number().int().min(0), count: z.number().int().min(1) }),
  /**
   * Sort the data rows below the header by one column (stable; blanks last). The header row is
   * detected at apply time; rows above it (titles) stay in place and formulas move with rows.
   */
  z.object({ kind: z.literal("sortRows"), sheet: z.string(), col: z.number().int().min(0), desc: z.boolean().default(false) }),
  // Sheet management. `sheet` is the sheet acted on (for addSheet: the new sheet's name).
  z.object({ kind: z.literal("addSheet"), sheet: z.string(), at: z.number().int().min(0).optional() }),
  z.object({ kind: z.literal("renameSheet"), sheet: z.string(), name: z.string() }),
  z.object({ kind: z.literal("deleteSheet"), sheet: z.string() }),
  z.object({ kind: z.literal("duplicateSheet"), sheet: z.string(), name: z.string() }),
  z.object({ kind: z.literal("moveSheet"), sheet: z.string(), to: z.number().int().min(0) }),
  z.object({
    kind: z.literal("transform"),
    sheet: z.string(),
    /** 0-based header row, fixed when the op is created so replays stay deterministic. */
    headerRow: z.number().int().min(0),
    ops: z.array(transformOpSchema).min(1),
  }),
]);

export type DraftOp = z.infer<typeof draftOpSchema>;

export type DraftEntry = {
  id: string;
  author: "user" | "agent";
  /** Short human label, e.g. "编辑 B5" or "去重、去空格". */
  label: string;
  ops: DraftOp[];
  /** pending = proposed by the agent, waiting for the user to accept or reject. */
  status: "applied" | "pending";
  at: string;
};

export type DraftFile = {
  baseDocId: string;
  /** Bumped on every change (cache key). */
  version: number;
  entries: DraftEntry[];
  /** Undone entries, most recent last. Cleared by any new change. */
  redo: DraftEntry[];
};
