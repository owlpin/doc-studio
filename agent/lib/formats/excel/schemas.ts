import { z } from "zod";
import { compileSafeRegex } from "../../safe-regex";

/** Shared Zod schemas for Excel tools (input validation + model-facing JSON Schema). */

export { docIdSchema } from "../../schemas";
export const sheetSchema = z
  .string()
  .optional()
  .describe("工作表名称；省略时使用第一个可见工作表");

export const scalarSchema = z.union([z.string(), z.number(), z.boolean(), z.null()]);

export const filterSchema = z.object({
  column: z.string().describe("列名（表头文本）"),
  op: z.enum([
    "eq", "ne", "gt", "gte", "lt", "lte",
    "contains", "notContains", "startsWith", "endsWith",
    "in", "notIn", "isNull", "notNull",
  ]),
  value: z.union([scalarSchema, z.array(scalarSchema)]).optional().describe("比较值；in/notIn 传数组；isNull/notNull 不需要"),
});

export const aggregateSchema = z.object({
  fn: z.enum(["count", "countDistinct", "sum", "avg", "min", "max", "median"]),
  column: z.string().optional().describe("count 可省略"),
  as: z.string().optional().describe("结果列名，默认如 sum(销量)"),
});

export const sortSchema = z.object({
  column: z.string(),
  dir: z.enum(["asc", "desc"]).default("asc"),
});

export const querySchema = z.object({
  filters: z.array(filterSchema).max(50).optional().describe("多个条件之间为 AND"),
  groupBy: z.array(z.string()).max(20).optional(),
  aggregates: z.array(aggregateSchema).max(50).optional(),
  select: z.array(z.string()).optional().describe("不分组时要返回的列"),
  sort: z.array(sortSchema).max(20).optional(),
  limit: z.number().int().min(1).max(1000).optional(),
});

export const transformOpSchema = z.discriminatedUnion("op", [
  z.object({ op: z.literal("trim"), columns: z.array(z.string()).optional().describe("省略=所有文本列") }),
  z.object({
    op: z.literal("dedupe"),
    columns: z.array(z.string()).optional().describe("按这些列判重；省略=整行"),
    keep: z.enum(["first", "last"]).default("first"),
  }),
  z.object({
    op: z.literal("fillNull"),
    column: z.string(),
    method: z.enum(["value", "previous", "zero"]).default("value"),
    value: scalarSchema.optional(),
  }),
  z.object({ op: z.literal("cast"), column: z.string(), to: z.enum(["number", "string", "date", "boolean"]) }),
  z.object({ op: z.literal("rename"), from: z.string(), to: z.string() }),
  z.object({ op: z.literal("dropColumns"), columns: z.array(z.string()) }),
  z.object({ op: z.literal("reorderColumns"), columns: z.array(z.string()).describe("新的列顺序；未列出的列追加在后") }),
  z.object({
    op: z.literal("splitColumn"),
    column: z.string(),
    separator: z.string(),
    into: z.array(z.string()).min(2),
    keepOriginal: z.boolean().default(false),
  }),
  z.object({
    op: z.literal("mergeColumns"),
    columns: z.array(z.string()).min(2),
    into: z.string(),
    separator: z.string().default(""),
    keepOriginal: z.boolean().default(false),
  }),
  z.object({
    op: z.literal("addColumn"),
    name: z.string(),
    expr: z.string().describe("算术表达式，列名用方括号，如 [销量] * [单价] - 10"),
    asFormula: z.boolean().default(true).describe("写入 Excel 公式（同时保存计算结果）"),
  }),
  z.object({ op: z.literal("deleteRows"), where: z.array(filterSchema).min(1).max(50).describe("满足全部条件的行被删除") }),
  z.object({ op: z.literal("keepRows"), where: z.array(filterSchema).min(1).max(50).describe("只保留满足全部条件的行") }),
  z.object({ op: z.literal("sort"), by: z.array(sortSchema).min(1).max(20) }),
  z.object({
    op: z.literal("replace"),
    column: z.string().optional().describe("省略=所有文本列"),
    find: z.string().min(1).describe("要查找的文本（不能为空；清空单元格请用 deleteRows / fillNull）"),
    replaceWith: z.string(),
    regex: z.boolean().default(false),
  }).superRefine((op, ctx) => {
    if (!op.regex) return;
    try {
      // A pattern that matches "" would insert replaceWith between every character.
      if (compileSafeRegex(op.find).test("")) ctx.addIssue({ code: "custom", path: ["find"], message: "正则不能匹配空字符串" });
    } catch (e) {
      ctx.addIssue({ code: "custom", path: ["find"], message: (e as Error).message });
    }
  }),
]);

export type Filter = z.infer<typeof filterSchema>;
export type Aggregate = z.infer<typeof aggregateSchema>;
export type QuerySpec = z.infer<typeof querySchema>;
export type TransformOp = z.infer<typeof transformOpSchema>;
