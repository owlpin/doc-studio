import { defineTool } from "eve/tools";
import { z } from "zod";
import { loadSheet, store } from "../lib/excel-context";
import type { Cell } from "../lib/formats/excel/read";
import { docIdSchema, querySchema, sheetSchema } from "../lib/formats/excel/schemas";
import { queryTable, resolveColumn, valueKey, type Table } from "../lib/formats/excel/table";
import { safeSheetName, writeNewWorkbook } from "../lib/formats/excel/write";

const sourceSchema = z.object({
  docId: docIdSchema,
  sheet: sheetSchema,
  headerRow: z.number().int().min(1).optional(),
  query: querySchema.optional().describe("可选：先筛选/聚合再写入（不传 limit 时写入全部行）"),
});

const MAX_SPLIT_SHEETS = 50;

export default defineTool({
  label: { start: ({ name }) => `生成工作簿：${name}` },
  description:
    "生成一个新的 xlsx 工作簿：\n" +
    "- sheets：每个输出工作表由一个或多个来源组成，多个来源按列名纵向追加（合并多个表/多个文件）；来源可附带 query 写入查询或汇总结果。\n" +
    "- split：按某列的不同取值把一个工作表拆分成多个工作表。\n二者选其一。",
  inputSchema: z
    .object({
      name: z.string().describe("新文件名，如「华东汇总.xlsx」"),
      sheets: z.array(z.object({ name: z.string(), sources: z.array(sourceSchema).min(1) })).optional(),
      split: z
        .object({ docId: docIdSchema, sheet: sheetSchema, headerRow: z.number().int().min(1).optional(), column: z.string() })
        .optional(),
    })
    .refine((v) => Boolean(v.sheets?.length) !== Boolean(v.split), { message: "sheets 与 split 必须且只能提供一个" }),
  async execute({ name, sheets, split }) {
    const outSheets: { name: string; table: Table }[] = [];
    const parents = new Set<string>();
    const notes: string[] = [];

    if (sheets) {
      for (const sh of sheets) {
        const tables: Table[] = [];
        for (const src of sh.sources) {
          parents.add(src.docId);
          const { table } = await loadSheet(src.docId, src.sheet, src.headerRow);
          tables.push(src.query ? queryTable(table, src.query, Number.MAX_SAFE_INTEGER) : table);
        }
        const merged = appendTables(tables);
        outSheets.push({ name: sh.name, table: merged });
        notes.push(`「${sh.name}」${merged.rows.length} 行 × ${merged.columns.length} 列（${sh.sources.length} 个来源）`);
      }
    } else if (split) {
      parents.add(split.docId);
      const { table } = await loadSheet(split.docId, split.sheet, split.headerRow);
      const c = resolveColumn(table, split.column);
      // Group in one pass by the same normalized key filters use, so 1 / "1" or
      // "华东" / "华东 " land in one sheet and every row lands in exactly one sheet.
      const groups = new Map<string, { label: string; rows: Cell[][] }>();
      for (const r of table.rows) {
        const key = valueKey(r[c]);
        const k = JSON.stringify(key);
        let g = groups.get(k);
        if (!g) groups.set(k, (g = { label: key === null ? "(空)" : String(key), rows: [] }));
        g.rows.push(r);
      }
      if (groups.size > MAX_SPLIT_SHEETS)
        throw new Error(`「${split.column}」有 ${groups.size} 个不同取值，超过 ${MAX_SPLIT_SHEETS} 个工作表上限`);
      for (const g of groups.values()) {
        outSheets.push({ name: g.label, table: { columns: table.columns, rows: g.rows } });
        notes.push(`「${g.label}」${g.rows.length} 行`);
      }
    }

    // Unique, Excel-safe sheet names.
    const used = new Set<string>();
    for (const s of outSheets) {
      let n = safeSheetName(s.name);
      for (let i = 2; used.has(n.toLowerCase()); i++) n = safeSheetName(`${s.name.slice(0, 27)} ${i}`);
      used.add(n.toLowerCase());
      s.name = n;
    }

    const meta = await store().create({
      name: /\.xlsx$/i.test(name) ? name : `${name.replace(/\.[^.]+$/, "")}.xlsx`,
      ext: "xlsx",
      parentIds: [...parents],
      tool: "excel_write",
      summary: notes.join("；").slice(0, 300),
      write: (out) => writeNewWorkbook(out, outSheets),
    });
    return { newDocId: meta.id, name: meta.name, parentIds: [...parents], sheets: notes };
  },
  toModelOutput(out) {
    return {
      type: "text",
      value: `已生成「${out.name}」（docId ${out.newDocId}）：\n${out.sheets.map((s) => `- ${s}`).join("\n")}`,
    };
  },
});

/** Stack tables by column name (union of columns, first-seen order). */
function appendTables(tables: Table[]): Table {
  if (tables.length === 1) return tables[0]!;
  const columns: string[] = [];
  for (const t of tables) for (const c of t.columns) if (!columns.includes(c)) columns.push(c);
  const rows: Cell[][] = [];
  for (const t of tables) {
    const map = columns.map((c) => t.columns.indexOf(c));
    for (const r of t.rows) rows.push(map.map((i) => (i < 0 ? null : (r[i] ?? null))));
  }
  return { columns, rows };
}
