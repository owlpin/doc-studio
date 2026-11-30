import { defineTool } from "eve/tools";
import { z } from "zod";
import { clipRows, drafts, loadSheet, toMarkdownTable } from "../lib/excel-context";
import { draftOutcome, summarizeDiffs } from "../lib/drafts/describe";
import { docIdSchema, sheetSchema, transformOpSchema, type TransformOp } from "../lib/formats/excel/schemas";
import { tableFromGrid } from "../lib/formats/excel/table";
import { store } from "../lib/context";
import { reviewFor } from "../lib/edit-scope";

const OP_LABEL: Record<TransformOp["op"], string> = {
  trim: "去空白",
  dedupe: "去重",
  fillNull: "填充空值",
  cast: "类型转换",
  rename: "重命名列",
  dropColumns: "删除列",
  reorderColumns: "调整列顺序",
  splitColumn: "拆分列",
  mergeColumns: "合并列",
  addColumn: "新增计算列",
  deleteRows: "删除行",
  keepRows: "筛选行",
  sort: "排序",
  replace: "替换",
};

export default defineTool({
  label: { start: ({ ops }) => `变换表格（${ops.length} 步）` },
  description:
    "对一个工作表执行一组清洗/改写操作，结果写入该文档的草稿（原文件不变），用户在预览中看到高亮的改动并确认：" +
    "trim 去空白、dedupe 去重、fillNull 填空、cast 类型转换、rename/dropColumns/reorderColumns 列操作、" +
    "splitColumn/mergeColumns 拆分合并、addColumn 计算列（写入 Excel 公式）、deleteRows/keepRows 按条件删/留行、sort 排序、replace 替换。" +
    "同一次请求的多个步骤放在一次调用里。表头上方的标题行和原有格式会保留。",
  inputSchema: z.object({
    docId: docIdSchema,
    sheet: sheetSchema,
    headerRow: z.number().int().min(1).optional().describe("表头所在行号（1 起），仅在自动识别错误时指定"),
    ops: z.array(transformOpSchema).min(1).max(50).describe("按顺序执行的变换步骤"),
  }),
  async execute({ docId, sheet, headerRow, ops }, ctx) {
    const loaded = await loadSheet(docId, sheet, headerRow);
    const h = loaded.headerRow - 1;
    const label = [...new Set(ops.map((o) => OP_LABEL[o.op]))].join("、");
    const { entry, logs, diffs, after } = await drafts().addEntry(docId, {
      author: "agent",
      review: await reviewFor(ctx, loaded.meta, (id) => store().get(id)),
      label,
      ops: [{ kind: "transform", sheet: loaded.grid.name, headerRow: h, ops }],
    });
    const table = tableFromGrid(after.sheets.find((s) => s.name === loaded.grid.name)!, h);

    const warnings: string[] = [];
    const moved = diffs.some((d) => d.removedRowCount || d.addedRows.length || d.addedCols.length || d.removedColCount);
    const target = loaded.grid.name.toLowerCase();
    const dependents = loaded.wb.sheets
      .filter((g) => g.referencedSheets.some((r) => r.toLowerCase() === target))
      .map((g) => g.name);
    if (moved && dependents.length)
      warnings.push(
        `工作表「${dependents.join("」「")}」中有公式引用了「${loaded.grid.name}」。行位置变化后这些公式可能指向错误的单元格，请在 Excel 中核对`,
      );
    const names = loaded.wb.definedNames.filter(
      (n) => n.ref.toLowerCase().includes(`${target}!`) || n.ref.toLowerCase().includes(`'${target}'!`),
    );
    if (moved && names.length)
      warnings.push(`命名区域 ${names.map((n) => n.name).join("、")} 指向「${loaded.grid.name}」，行位置变化后可能不再准确`);

    return {
      docId,
      name: loaded.meta.name,
      sheet: loaded.grid.name,
      entryId: entry.id,
      status: entry.status,
      log: logs.flatMap((l) => l.split("；")).filter(Boolean),
      changes: summarizeDiffs(diffs),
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
        draftOutcome(out),
        `数据行数 ${out.rowsBefore} → ${out.rowsAfter}。`,
        "步骤：",
        ...out.log.map((l) => `- ${l}`),
        ...(out.warnings.length ? ["注意：", ...out.warnings.map((w) => `- ${w}`)] : []),
        "修改后前 5 行：",
        toMarkdownTable(out.columns, out.preview.slice(0, 5)),
      ].join("\n"),
    };
  },
});
