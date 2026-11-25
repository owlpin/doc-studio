import { defineTool } from "eve/tools";
import type { ApprovalStatus } from "eve/tools/approval";
import { z } from "zod";
import { derivedName } from "../lib/document-store";
import { clipRows, loadSheet, store, toMarkdownTable } from "../lib/excel-context";
import { docIdSchema, sheetSchema, transformOpSchema } from "../lib/formats/excel/schemas";
import { applyTransforms } from "../lib/formats/excel/table";
import { writeNewWorkbook, writeReplacingSheet } from "../lib/formats/excel/write";

const inputSchema = z.object({
  docId: docIdSchema,
  sheet: sheetSchema,
  headerRow: z.number().int().min(1).optional().describe("表头所在行号（1 起），仅在自动识别错误时指定"),
  ops: z.array(transformOpSchema).min(1).describe("按顺序执行的变换步骤"),
  name: z.string().optional().describe("新文件名（含 .xlsx）；默认「原名（修改）.xlsx」"),
});

/** Rows removed beyond which a person must approve (relative and absolute). */
const APPROVAL_MIN_ROWS = 100;
const APPROVAL_RATIO = 0.3;

async function rowsRemoved(input: z.infer<typeof inputSchema>) {
  const { table } = await loadSheet(input.docId, input.sheet, input.headerRow);
  const { table: out } = applyTransforms(table, input.ops);
  return { before: table.rows.length, removed: table.rows.length - out.rows.length };
}

export default defineTool({
  label: { start: ({ ops }) => `变换表格（${ops.length} 步）` },
  description:
    "对一个工作表执行一组清洗/改写操作并生成新版本文档（原文件不变）：trim 去空白、dedupe 去重、fillNull 填空、cast 类型转换、" +
    "rename/dropColumns/reorderColumns 列操作、splitColumn/mergeColumns 拆分合并、addColumn 计算列（写入 Excel 公式）、" +
    "deleteRows/keepRows 按条件删/留行、sort 排序、replace 替换。同一次请求的多个步骤放在一次调用里。",
  inputSchema,
  approval: {
    // Large deletions pause for the user; everything else runs (originals are never modified).
    request: async ({ toolInput }): Promise<ApprovalStatus> => {
      if (!toolInput) return "user-approval";
      const input = inputSchema.safeParse(toolInput);
      if (!input.success) return "not-applicable"; // execute() will report the validation error
      if (!input.data.ops.some((o) => o.op === "deleteRows" || o.op === "keepRows" || o.op === "dedupe"))
        return "not-applicable";
      try {
        const { before, removed } = await rowsRemoved(input.data);
        return removed >= APPROVAL_MIN_ROWS || (before > 0 && removed / before >= APPROVAL_RATIO)
          ? "user-approval"
          : "not-applicable";
      } catch {
        return "not-applicable";
      }
    },
    prompt: ({ input }) =>
      `此次变换会删除较多行（${input.ops.map((o) => o.op).join(" → ")}），将生成新版本，原文件不变。确认执行？`,
  },
  async execute({ docId, sheet, headerRow, ops, name }) {
    const s = store();
    const loaded = await loadSheet(docId, sheet, headerRow);
    const { table, log } = applyTransforms(loaded.table, ops);

    const warnings: string[] = [];
    if (loaded.grid.formulaCount > 0)
      warnings.push(`原工作表中的 ${loaded.grid.formulaCount} 个公式已转为计算结果值（新增计算列除外）`);
    if (loaded.headerRow > 1) warnings.push(`表头上方的 ${loaded.headerRow - 1} 行（如标题行）未保留`);
    if (loaded.grid.merges.length) warnings.push(`该工作表的 ${loaded.grid.merges.length} 处合并单元格未保留`);
    if (loaded.meta.ext === "xlsm") warnings.push("宏（VBA）不会保留，输出为 .xlsx");
    // Other sheets keep their formulas/names, which address cells by position. The rebuilt
    // sheet starts at row 1 with different rows, so those references may now point elsewhere.
    const target = loaded.grid.name.toLowerCase();
    const dependents = loaded.wb.sheets
      .filter((g) => g.referencedSheets.some((r) => r.toLowerCase() === target))
      .map((g) => g.name);
    const names = loaded.wb.definedNames.filter((n) => n.ref.toLowerCase().includes(`${target}!`) || n.ref.toLowerCase().includes(`'${target}'!`));
    if (dependents.length)
      warnings.push(
        `工作表「${dependents.join("」「")}」中有公式引用了「${loaded.grid.name}」。该表的行位置已变化，这些公式可能指向错误的单元格，请在 Excel 中核对`,
      );
    if (names.length)
      warnings.push(`命名区域 ${names.map((n) => n.name).join("、")} 指向「${loaded.grid.name}」，行位置变化后可能不再准确`);

    const meta = await s.create({
      name: name ? ensureXlsx(name) : derivedName(loaded.meta.name, "修改"),
      ext: "xlsx",
      parentIds: [docId],
      tool: "excel_transform",
      summary: log.join("；").slice(0, 300),
      write: async (out) => {
        if (loaded.meta.ext === "xlsx" || loaded.meta.ext === "xlsm") {
          await writeReplacingSheet(loaded.path, out, loaded.grid.name, table);
        } else {
          await writeNewWorkbook(
            out,
            loaded.wb.sheets.map((g) => (g.name === loaded.grid.name ? { name: g.name, table } : { name: g.name, grid: g })),
          );
        }
      },
    });

    return {
      newDocId: meta.id,
      name: meta.name,
      parentId: docId,
      sheet: loaded.grid.name,
      log,
      warnings,
      rowsBefore: loaded.table.rows.length,
      rowsAfter: table.rows.length,
      columns: table.columns,
      preview: clipRows(table.rows, 20, 80),
    };
  },
  toModelOutput(out) {
    return {
      type: "text",
      value: [
        `已生成新版本「${out.name}」（docId ${out.newDocId}，来自 ${out.parentId}）。行数 ${out.rowsBefore} → ${out.rowsAfter}。`,
        "步骤：",
        ...out.log.map((l) => `- ${l}`),
        ...(out.warnings.length ? ["注意：", ...out.warnings.map((w) => `- ${w}`)] : []),
        "前 5 行：",
        toMarkdownTable(out.columns, out.preview.slice(0, 5)),
      ].join("\n"),
    };
  },
});

function ensureXlsx(name: string) {
  return /\.xlsx$/i.test(name) ? name : `${name.replace(/\.[^.]+$/, "")}.xlsx`;
}
