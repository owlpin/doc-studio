import { defineTool } from "eve/tools";
import { z } from "zod";
import { drafts, loadSheet } from "../lib/excel-context";
import { draftOutcome, summarizeDiffs } from "../lib/drafts/describe";
import { quoteSheet } from "../lib/drafts/engine";
import type { DraftOp } from "../lib/drafts/ops";
import { colLetter } from "../lib/formats/excel/a1";
import type { Cell } from "../lib/formats/excel/read";
import { resolveColumn } from "../lib/formats/excel/table";
import { docIdSchema, sheetSchema } from "../lib/formats/excel/schemas";
import { store } from "../lib/context";

const SAMPLE = 20;

/** Lookup key: values that look the same match (trimmed, case-insensitive, 1 == "1"). */
const norm = (v: Cell) => (v === null ? "" : String(v).trim().toLowerCase());

export default defineTool({
  // Low-frequency: kept out of the tool list sent on every call; found via eve__search, called via eve__tool.
  deferred: true,
  label: { start: ({ columns }) => `匹配数据（${columns.length} 列）` },
  description:
    "类似 VLOOKUP：按关键列把另一张表（同一文件的其他工作表，或另一个文档）里的列匹配过来，追加到当前表的右侧，写入草稿等待确认。" +
    "匹配时忽略首尾空格和大小写。结果会列出找不到的行和源表里重复的键（重复时取第一条）。" +
    "同一文件内匹配可设 asFormula=true 写成 INDEX/MATCH 公式，源数据变化后会自动更新。",
  inputSchema: z.object({
    docId: docIdSchema.describe("要补充数据的文档"),
    sheet: sheetSchema,
    key: z.string().describe("当前表中用于匹配的列名，如 客户名"),
    from: z.object({
      docId: docIdSchema.optional().describe("源文档；省略=同一文档"),
      sheet: z.string().optional().describe("源工作表"),
      key: z.string().optional().describe("源表中的关键列名；省略=与 key 同名"),
    }),
    columns: z.array(z.string()).min(1).max(20).describe("要从源表带过来的列名"),
    rename: z.record(z.string(), z.string()).optional().describe("新列的列名，如 { 电话: 客户电话 }；默认与源列同名"),
    asFormula: z.boolean().default(false).describe("同一文档内匹配时写成 INDEX/MATCH 公式"),
  }),
  async execute({ docId, sheet, key, from, columns, rename, asFormula }, ctx) {
    const target = await loadSheet(docId, sheet);
    const srcDocId = from.docId ?? docId;
    const source = await loadSheet(srcDocId, from.sheet);
    const sameDoc = srcDocId === docId;
    if (sameDoc && source.grid.name === target.grid.name) throw new Error("源表和目标表是同一张工作表");
    const tk = resolveColumn(target.table, key);
    const sk = resolveColumn(source.table, from.key ?? key);
    const picks = columns.map((c) => resolveColumn(source.table, c));

    // Source index: first row per key; remember duplicates.
    const index = new Map<string, Cell[]>();
    // What Excel's MATCH(key, col, 0) finds: first row equal ignoring case only (no trimming,
    // numbers and text never equal). Formulas are written only where it finds the same row.
    const matchKey = (v: Cell) => `${typeof v}:${String(v).toLowerCase()}`;
    const excelIndex = new Map<string, Cell[]>();
    const dupes = new Set<string>();
    for (const row of source.table.rows) {
      const raw = row[sk] ?? null;
      const k = norm(raw);
      if (!k) continue;
      if (!excelIndex.has(matchKey(raw))) excelIndex.set(matchKey(raw), row);
      if (index.has(k)) dupes.add(String(raw).trim());
      else index.set(k, row);
    }

    // Target data rows with their sheet row numbers (tableFromGrid skips blank rows).
    const h = target.headerRow - 1;
    const width = target.table.columns.length;
    const rowsAt: number[] = [];
    // Stop above a 合计 / 备注 footer: those rows have nothing to look up.
    for (let r = h + 1; r < target.view.dataEnd; r++) {
      if ((target.grid.rows[r] ?? []).slice(0, width).some((v) => v !== null && v !== "")) rowsAt.push(r);
    }

    // New columns go right after the table.
    const start = width;
    const cells: Extract<DraftOp, { kind: "setCells" }>["cells"] = [];
    const names = columns.map((c, i) => rename?.[c] ?? source.table.columns[picks[i]!]!);
    names.forEach((n, i) => cells.push({ r: h, c: start + i, v: n }));
    const formula = asFormula && sameDoc;
    const srcSheet = quoteSheet(source.grid.name);
    const srcCol = (c: number) => `${srcSheet}!$${colLetter(c)}:$${colLetter(c)}`;
    let matched = 0;
    let valueOnly = 0;
    const missing: string[] = [];
    let missingCount = 0;
    rowsAt.forEach((r) => {
      const keyVal = target.grid.rows[r]![tk] ?? null;
      const hit = norm(keyVal) ? index.get(norm(keyVal)) : undefined;
      if (hit) matched++;
      else if (norm(keyVal)) {
        missingCount++;
        if (missing.length < SAMPLE) missing.push(`第 ${r + 1} 行：${String(keyVal)}`);
      }
      // MATCH treats * ? ~ in text as wildcards, so such keys get values too.
      const exact =
        formula && (!hit || (excelIndex.get(matchKey(keyVal)) === hit && !(typeof keyVal === "string" && /[*?~]/.test(keyVal))));
      if (formula && hit && !exact) valueOnly++;
      picks.forEach((sc, i) => {
        const v = hit ? (hit[sc] ?? null) : null;
        const f = exact ? `IFERROR(INDEX(${srcCol(sc)},MATCH(${colLetter(tk)}${r + 1},${srcCol(sk)},0)),"")` : undefined;
        if (v !== null || f) cells.push(f ? { r, c: start + i, v, f } : { r, c: start + i, v });
      });
    });

    const label = `匹配 ${names.join("、")}（来自「${source.grid.name}」）`;
    const { entry, logs, diffs } = await drafts().addEntry(docId, {
      author: "agent",
     
      label: label.slice(0, 80),
      ops: [{ kind: "setCells", sheet: target.grid.name, cells }],
    });
    return {
      docId,
      name: target.meta.name,
      sheet: target.grid.name,
      entryId: entry.id,
      status: entry.status,
      label: entry.label,
      log: logs,
      changes: summarizeDiffs(diffs),
      newColumns: names.map((n, i) => `${colLetter(start + i)} ${n}`),
      rows: rowsAt.length,
      matched,
      missingCount,
      missing,
      duplicateKeys: [...dupes].slice(0, SAMPLE),
      duplicateCount: dupes.size,
      source: `${sameDoc ? "" : `${source.meta.name} / `}${source.grid.name}`,
      formula,
      valueOnly,
    };
  },
  toModelOutput(out) {
    return {
      type: "text",
      value: [
        draftOutcome(out),
        `从「${out.source}」匹配到 ${out.matched}/${out.rows} 行，新增列：${out.newColumns.join("、")}${out.formula ? "（INDEX/MATCH 公式）" : ""}。`,
        ...(out.missingCount ? [`找不到 ${out.missingCount} 行${out.missingCount > out.missing.length ? `（列出前 ${out.missing.length} 个）` : ""}：`, ...out.missing.map((m) => `- ${m}`)] : []),
        ...(out.valueOnly
          ? [`其中 ${out.valueOnly} 行的键与源表只在空格、数字/文本或通配符上有差别，Excel 的 MATCH 找不到，这些行写入的是数值而不是公式。`]
          : []),
        ...(out.duplicateCount ? [`源表中有 ${out.duplicateCount} 个重复的键，已取第一条：${out.duplicateKeys.join("、")}`] : []),
      ].join("\n"),
    };
  },
});
