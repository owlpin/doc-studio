import { z } from "zod";
import { transformOpSchema } from "../formats/excel/schemas";

/**
 * Primitive draft operations. Manual edits in the preview and agent tools produce the same
 * ops, so undo, change highlighting and saving work identically for both. Coordinates are
 * 0-based and A1-aligned (r 0 = Excel row 1, c 0 = column A) in the state the op applies to.
 */
const cellValue = z.union([z.string(), z.number(), z.boolean(), z.null()]);

const hex = z.string().regex(/^[0-9A-Fa-f]{6}$/, "颜色用 6 位十六进制，如 FF0000");
/** One side of a cell's border: a line, or "none" for no line there. */
export const borderSideSchema = z.union([
  z.literal("none"),
  z.object({ style: z.enum(["thin", "medium", "thick", "dashed", "dotted", "double"]), color: hex.optional() }),
]);
export type BorderSide = z.infer<typeof borderSideSchema>;
/** Border sides set on a cell; sides left out keep what they have. */
export const borderSchema = z.object({
  top: borderSideSchema.optional(),
  right: borderSideSchema.optional(),
  bottom: borderSideSchema.optional(),
  left: borderSideSchema.optional(),
});
export type Border = z.infer<typeof borderSchema>;

/**
 * Formatting applied on top of the file's own style. `null` removes that override (back to the
 * file's style); `clear: true` resets the cell to no formatting at all, like Excel's 清除格式.
 */
export const cellStyleSchema = z.object({
  clear: z.literal(true).optional(),
  bold: z.boolean().nullable().optional(),
  italic: z.boolean().nullable().optional(),
  color: z.union([hex, z.literal("auto")]).nullable().optional().describe("文字颜色；auto 表示去掉文字颜色（自动）"),
  fill: z.union([hex, z.literal("none")]).nullable().optional().describe("填充色；none 表示无填充"),
  align: z.enum(["left", "center", "right", "general"]).nullable().optional().describe("水平对齐；general 表示常规（去掉对齐，数字靠右、文字靠左）"),
  numFmt: z.string().max(64).nullable().optional().describe("数字格式，如 #,##0.00、0.0%、yyyy-mm-dd；General 表示常规（去掉数字格式）"),
  fontSize: z.number().min(1).max(409).nullable().optional().describe("字号（磅），如 11、14"),
  fontName: z.string().trim().min(1).max(31).nullable().optional().describe("字体，如 宋体、微软雅黑、Arial"),
  underline: z.boolean().nullable().optional().describe("下划线"),
  wrap: z.boolean().nullable().optional().describe("自动换行"),
  valign: z.enum(["top", "middle", "bottom"]).nullable().optional().describe("垂直对齐"),
  border: borderSchema.nullable().optional().describe("边框：各边 {style: thin|medium|thick|dashed|dotted|double, color?} 或 none（去掉该边）；没给的边不变"),
});
export type CellStyle = Omit<z.infer<typeof cellStyleSchema>, "clear"> & { clear?: true };

/** A conditional-format rule: when the condition holds, the cell is shown with `style`. */
export const conditionalRuleSchema = z.object({
  when: z.discriminatedUnion("type", [
    z.object({
      type: z.literal("compare"),
      op: z.enum(["gt", "gte", "lt", "lte", "eq", "ne"]),
      value: z.union([z.number(), z.string()]),
    }),
    z.object({ type: z.literal("between"), min: z.number(), max: z.number() }),
    z.object({ type: z.literal("contains"), text: z.string().min(1) }),
  ]),
  style: z.object({ fill: hex.optional(), color: hex.optional(), bold: z.boolean().optional() }),
});
export type ConditionalRule = z.infer<typeof conditionalRuleSchema>;

/** Data validation: what a cell may contain (a dropdown list, or a number range). */
export const validationRuleSchema = z.discriminatedUnion("type", [
  z.object({
    type: z.literal("list"),
    // Saved inline as "a,b,c": Excel can't escape commas there and caps the text at 255 characters.
    values: z
      .array(z.string().trim().min(1).refine((v) => !v.includes(","), "下拉选项不能包含英文逗号"))
      .min(1)
      .max(200)
      .refine((vs) => vs.join(",").length <= 255, "下拉选项合计不能超过 255 个字符（Excel 的限制）")
      .describe("允许的选项（下拉列表）；不能含英文逗号，合计不超过 255 个字符"),
  }),
  z.object({
    type: z.literal("number"),
    min: z.number().optional(),
    max: z.number().optional(),
    integer: z.boolean().default(false).describe("只允许整数"),
  }),
]);
export type ValidationRule = z.infer<typeof validationRuleSchema>;
/**
 * An AutoFilter: the range (header row r0 and the rows below it to r1, columns c0..c1) and, by column,
 * the texts a row may show there ("" stands for blank). Rows failing a criterion are hidden.
 * `kept`: by column, criteria of other kinds read from the file (custom, date groups, top 10, colors)
 * as their <filterColumn> inner XML: written back as they were, never evaluated here.
 */
export type SheetFilter = {
  r0: number;
  r1: number;
  c0: number;
  c1: number;
  criteria: Record<number, string[]>;
  kept?: Record<number, string>;
};
export type DataValidation = { r0: number; r1: number; c0: number; c1: number; rule: ValidationRule };
export type ConditionalFormat = ConditionalRule & { r0: number; r1: number; c0: number; c1: number };

export const draftOpSchema = z.discriminatedUnion("kind", [
  z.object({
    kind: z.literal("setCells"),
    sheet: z.string(),
    /** f: formula without the leading "=" (the value is then only a cached result). */
    cells: z.array(
      z.object({
        r: z.number().int().min(0),
        c: z.number().int().min(0),
        v: cellValue,
        f: z.string().optional(),
        /** `f` was copied from this cell (the fill handle): its relative references move with it, as in Excel. */
        from: z.object({ r: z.number().int().min(0), c: z.number().int().min(0) }).optional(),
      }),
    ),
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
  z.object({
    kind: z.literal("format"),
    sheet: z.string(),
    r0: z.number().int().min(0),
    r1: z.number().int().min(0),
    c0: z.number().int().min(0),
    c1: z.number().int().min(0),
    style: cellStyleSchema,
    /** Also format empty cells past the data (the sheet grows to cover the range), as a manual selection does. */
    grow: z.boolean().optional(),
  }),
  z.object({
    kind: z.literal("addConditional"),
    sheet: z.string(),
    r0: z.number().int().min(0),
    r1: z.number().int().min(0),
    c0: z.number().int().min(0),
    c1: z.number().int().min(0),
    rule: conditionalRuleSchema,
  }),
  /** Remove conditional formats overlapping the range. */
  z.object({
    kind: z.literal("clearConditional"),
    sheet: z.string(),
    r0: z.number().int().min(0),
    r1: z.number().int().min(0),
    c0: z.number().int().min(0),
    c1: z.number().int().min(0),
  }),
  z.object({
    kind: z.literal("addValidation"),
    sheet: z.string(),
    r0: z.number().int().min(0),
    r1: z.number().int().min(0),
    c0: z.number().int().min(0),
    c1: z.number().int().min(0),
    rule: validationRuleSchema,
  }),
  z.object({
    kind: z.literal("clearValidation"),
    sheet: z.string(),
    r0: z.number().int().min(0),
    r1: z.number().int().min(0),
    c0: z.number().int().min(0),
    c1: z.number().int().min(0),
  }),
  /** Merge the range into one cell (only the top-left value is kept, as in Excel); merges it overlaps are undone first. */
  z.object({
    kind: z.literal("merge"),
    sheet: z.string(),
    r0: z.number().int().min(0),
    r1: z.number().int().min(0),
    c0: z.number().int().min(0),
    c1: z.number().int().min(0),
  }),
  /** Undo the merges overlapping the range. */
  z.object({
    kind: z.literal("unmerge"),
    sheet: z.string(),
    r0: z.number().int().min(0),
    r1: z.number().int().min(0),
    c0: z.number().int().min(0),
    c1: z.number().int().min(0),
  }),
  /**
   * Replace text in the sheet's values (formula cells are left alone). `cells`: only these (a 替换 of
   * the current match); without it, every match (全部替换).
   */
  z.object({
    kind: z.literal("replace"),
    sheet: z.string(),
    find: z.string().min(1),
    with: z.string(),
    matchCase: z.boolean().optional(),
    whole: z.boolean().optional(),
    cells: z.array(z.object({ r: z.number().int().min(0), c: z.number().int().min(0) })).optional(),
  }),
  /**
   * Filter by column `col`: show only rows whose text there is one of `values` ("" = blank); null
   * removes that column's criterion. Turns the AutoFilter on (over the table below the detected
   * header) when the sheet has none. Rows are hidden / shown again by all criteria, as Excel's 重新应用.
   */
  z.object({ kind: z.literal("filter"), sheet: z.string(), col: z.number().int().min(0), values: z.array(z.string()).max(100_000).nullable() }),
  /** Turn the AutoFilter off: the rows it hid are shown again. */
  z.object({ kind: z.literal("clearFilter"), sheet: z.string() }),
  /** Hide (or show again) rows at..at+count-1 / columns. */
  z.object({ kind: z.literal("hideRows"), sheet: z.string(), at: z.number().int().min(0), count: z.number().int().min(1), hidden: z.boolean() }),
  z.object({ kind: z.literal("hideCols"), sheet: z.string(), at: z.number().int().min(0), count: z.number().int().min(1), hidden: z.boolean() }),
  /** Column width of columns c0..c1, in Excel's units (characters, as in the file). */
  z.object({
    kind: z.literal("colWidth"),
    sheet: z.string(),
    c0: z.number().int().min(0),
    c1: z.number().int().min(0),
    width: z.number().min(0.5).max(255),
  }),
  /** Freeze the top `rows` rows and left `cols` columns (0/0 unfreezes). */
  z.object({ kind: z.literal("freeze"), sheet: z.string(), rows: z.number().int().min(0).max(1000), cols: z.number().int().min(0).max(100) }),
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

export type DraftEntry<Op = DraftOp> = {
  id: string;
  author: "user" | "agent";
  /** Short human label, e.g. "编辑 B5" or "去重、去空格". */
  label: string;
  ops: Op[];
  at: string;
};

/** One document's working copy. `Op` is the format's operation type (Excel by default). */
export type DraftFile<Op = DraftOp> = {
  baseDocId: string;
  /** Bumped on every change (cache key). */
  version: number;
  entries: DraftEntry<Op>[];
  /** Undone entries, most recent last. Cleared by any new change. */
  redo: DraftEntry<Op>[];
  /** The changes 放弃 set aside: the next undo with no entries left brings them back. */
  discarded?: DraftEntry<Op>[];
  /** An undone discard: redo (once `redo` is empty) discards again. */
  redoDiscard?: boolean;
};
