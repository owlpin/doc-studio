import { defineTool } from "eve/tools";
import { z } from "zod";
import { drafts, loadExcelDoc } from "../lib/excel-context";
import { draftOutcome, summarizeDiffs } from "../lib/drafts/describe";
import type { DraftOp } from "../lib/drafts/ops";
import { colIndex, colLetter, parseRange } from "../lib/formats/excel/a1";
import { dynamicArrayFunctions } from "../lib/formats/excel/formula-compat";
import { findSheet, type Cell } from "../lib/formats/excel/read";
import { docIdSchema, scalarSchema, sheetSchema } from "../lib/formats/excel/schemas";
import { store } from "../lib/context";
import { reviewFor } from "../lib/edit-scope";

const range = z.string().describe("A1 范围，如 B5 或 B2:D10");
const colRef = z.string().regex(/^[A-Za-z]{1,3}$/).describe("列字母，如 C");

const actionSchema = z.discriminatedUnion("type", [
  z.object({
    type: z.literal("set"),
    range,
    values: z
      .union([scalarSchema, z.array(z.array(scalarSchema))])
      .describe("单个值（填满整个范围）或二维数组（按行）。以 = 开头的字符串作为公式写入"),
  }),
  z.object({
    type: z.literal("formula"),
    range,
    formula: z.string().describe("Excel 公式，{row} 会替换为每一行的行号，如 =C{row}*D{row}"),
  }),
  z.object({ type: z.literal("clear"), range }),
  z.object({ type: z.literal("insertRows"), before: z.number().int().min(1).describe("在这一行（1 起）之前插入"), count: z.number().int().min(1).max(10_000).default(1) }),
  z.object({ type: z.literal("deleteRows"), from: z.number().int().min(1), count: z.number().int().min(1).max(100_000).default(1) }),
  z.object({ type: z.literal("insertColumns"), before: colRef, count: z.number().int().min(1).max(200).default(1) }),
  z.object({ type: z.literal("deleteColumns"), from: colRef, count: z.number().int().min(1).max(200).default(1) }),
  z.object({
    type: z.literal("sort"),
    column: colRef,
    desc: z.boolean().default(false),
  }).describe("按某一列排序表头以下的数据行（自动识别表头，标题行不动，空值排最后，公式随行移动）"),
]);

type Action = z.infer<typeof actionSchema>;

const MAX_CELLS = 200_000;
/** Actions per call. */
export const MAX_ACTIONS = 100;
/** Cells shifted into existing rows/columns by insertRows / insertColumns, summed over one call. */
export const MAX_INSERTED_CELLS = 2_000_000;

export function toOps(sheet: string, actions: Action[], dims: { rows: number; cols: number }): DraftOp[] {
  const ops: DraftOp[] = [];
  let cellsTotal = 0;
  let inserted = 0;
  const countInserted = (n: number) => {
    inserted += n;
    if (inserted > MAX_INSERTED_CELLS)
      throw new Error(`插入的行列太多（单次最多新增 ${MAX_INSERTED_CELLS} 个单元格，即插入行数 × 列数 + 插入列数 × 行数）；请分几次插入，或减少插入的行列数`);
  };
  for (const a of actions) {
    switch (a.type) {
      case "set":
      case "formula":
      case "clear": {
        const r = parseRange(a.range, Math.max(dims.rows, 1), Math.max(dims.cols, 1));
        if (a.type === "set" && Array.isArray(a.values)) {
          const height = a.values.length;
          const width = Math.max(0, ...a.values.map((line) => line.length));
          // One cell given: it's the top-left corner of the matrix.
          if (r.r0 === r.r1 && r.c0 === r.c1) {
            r.r1 = r.r0 + Math.max(height, 1) - 1;
            r.c1 = r.c0 + Math.max(width, 1) - 1;
          } else if (height > r.r1 - r.r0 + 1 || width > r.c1 - r.c0 + 1)
            throw new Error(`范围 ${a.range} 是 ${r.r1 - r.r0 + 1} 行 × ${r.c1 - r.c0 + 1} 列，放不下 ${height} 行 × ${width} 列的数据；请扩大范围或只写左上角单元格`);
        }
        const n = (r.r1 - r.r0 + 1) * (r.c1 - r.c0 + 1);
        cellsTotal += n;
        if (n <= 0 || cellsTotal > MAX_CELLS) throw new Error(`范围 ${a.range} 过大或无效（单次最多 ${MAX_CELLS} 个单元格）`);
        const cells: Extract<DraftOp, { kind: "setCells" }>["cells"] = [];
        for (let row = r.r0; row <= r.r1; row++)
          for (let col = r.c0; col <= r.c1; col++) {
            let v: Cell = null;
            let f: string | undefined;
            if (a.type === "set") {
              if (Array.isArray(a.values)) {
                const line = a.values[row - r.r0];
                if (!line || col - r.c0 >= line.length) continue; // shorter matrix: leave the rest untouched
                v = line[col - r.c0] ?? null;
              } else v = a.values;
              if (typeof v === "string" && v.startsWith("=") && v.length > 1) {
                f = v.slice(1);
                v = null;
              }
            } else if (a.type === "formula") {
              f = a.formula.replace(/^=/, "").replaceAll("{row}", String(row + 1));
            }
            if (f) {
              const dynamic = dynamicArrayFunctions(f);
              if (dynamic.length)
                throw new Error(`公式 =${f} 用了动态数组函数 ${dynamic.join("、")}，写入文件后只会显示左上角一个值、旧版 Excel 会显示 #NAME?；请改用 INDEX/MATCH、SUMIFS 等普通函数，排序、筛选、去重用 excel_edit 的 sort 或 excel_transform`);
            }
            cells.push(f ? { r: row, c: col, v, f } : { r: row, c: col, v });
          }
        ops.push({ kind: "setCells", sheet, cells });
        dims.rows = Math.max(dims.rows, r.r1 + 1);
        dims.cols = Math.max(dims.cols, r.c1 + 1);
        break;
      }
      case "insertRows":
        countInserted(a.count * Math.max(dims.cols, 1));
        ops.push({ kind: "insertRows", sheet, at: a.before - 1, count: a.count });
        dims.rows += a.count;
        break;
      case "deleteRows":
        ops.push({ kind: "deleteRows", sheet, at: a.from - 1, count: a.count });
        dims.rows = Math.max(0, dims.rows - a.count);
        break;
      case "insertColumns":
        countInserted(a.count * Math.max(dims.rows, 1));
        ops.push({ kind: "insertCols", sheet, at: colIndex(a.before), count: a.count });
        dims.cols += a.count;
        break;
      case "deleteColumns":
        ops.push({ kind: "deleteCols", sheet, at: colIndex(a.from), count: a.count });
        dims.cols = Math.max(0, dims.cols - a.count);
        break;
      case "sort":
        ops.push({ kind: "sortRows", sheet, col: colIndex(a.column), desc: a.desc });
        break;
    }
  }
  return ops;
}

function labelFor(actions: Action[]): string {
  const names = actions.map((a) => {
    switch (a.type) {
      case "set":
        return `编辑 ${a.range.toUpperCase()}`;
      case "formula":
        return `公式 ${a.range.toUpperCase()}`;
      case "clear":
        return `清除 ${a.range.toUpperCase()}`;
      case "insertRows":
        return `插入 ${a.count} 行`;
      case "deleteRows":
        return `删除第 ${a.from}${a.count > 1 ? `-${a.from + a.count - 1}` : ""} 行`;
      case "insertColumns":
        return `插入 ${a.count} 列`;
      case "deleteColumns":
        return `删除 ${a.from.toUpperCase()}${a.count > 1 ? `-${colLetter(colIndex(a.from) + a.count - 1)}` : ""} 列`;
      case "sort":
        return `按 ${a.column.toUpperCase()} 列${a.desc ? "降序" : "升序"}排序`;
    }
  });
  const label = names.slice(0, 3).join("、");
  return names.length > 3 ? `${label} 等 ${names.length} 项` : label;
}

export default defineTool({
  label: { start: ({ actions }) => `编辑单元格（${actions.length} 项）` },
  description:
    "按单元格位置编辑表格，结果写入草稿（原文件不变），用户在预览中看到高亮并确认。适合：改具体单元格的值、写入或填充公式、清空区域、" +
    "插入/删除行列、按某列排序。格式用 excel_format，工作表增删改名用 excel_sheets。按列批量清洗（去重、去空白、替换等）用 excel_transform。actions 按顺序执行，后面的行号/列号基于前面执行后的表格。" +
    "插入删除行列时，公式中的引用会像 Excel 一样自动调整。",
  inputSchema: z.object({
    docId: docIdSchema,
    sheet: sheetSchema,
    actions: z.array(actionSchema).min(1).max(MAX_ACTIONS),
  }),
  async execute({ docId, sheet, actions }, ctx) {
    const { meta, wb } = await loadExcelDoc(docId);
    const grid = findSheet(wb, sheet);
    const ops = toOps(grid.name, actions, { rows: grid.rowCount, cols: grid.colCount });
    const { entry, logs, diffs } = await drafts().addEntry(docId, { author: "agent", review: await reviewFor(ctx, meta, (id) => store().get(id)), label: labelFor(actions), ops });
    return {
      docId,
      name: meta.name,
      sheet: grid.name,
      entryId: entry.id,
      status: entry.status,
      label: entry.label,
      log: logs,
      changes: summarizeDiffs(diffs),
    };
  },
  toModelOutput(out) {
    return { type: "text", value: [draftOutcome(out), ...out.log.map((l) => `- ${l}`)].join("\n") };
  },
});
