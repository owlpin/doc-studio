import { defineEval } from "eve/evals";
import { satisfies } from "eve/evals/expect";
import config, { openDoc } from "../evals.config";
import { readWorkbook } from "../../agent/lib/formats/excel/read";

export default defineEval<typeof config>({
  description: "合并多表: stacks three monthly sheets into one table with a 月份 column.",
  async test(t) {
    const { store } = t.context;
    const months = await t.context.fresh("months");
    await t.send("把 1 月到 3 月三个工作表合并成一张总表，加一列标明是哪个月的。", openDoc(months));
    t.succeeded();
    t.noFailedCalls();
    // The merged table may be a new sheet in this workbook or a new file under it.
    const candidates = (await store.list()).filter(
      (d) => !d.backupOf && (d.id === months.docId || (d.source.kind === "derived" && d.source.parentIds.includes(months.docId))),
    );
    const sheets = (await Promise.all(candidates.map(async (d) => (await readWorkbook(store.filePath(d))).sheets))).flat();
    const merged = sheets.find((s) => !["1月", "2月", "3月"].includes(s.name) && s.rows.filter((r) => r.some((v) => v !== null)).length >= 10);
    t.check(merged?.name ?? "", satisfies((n: string) => n !== "", "a merged sheet"));
    if (!merged) return;
    const text = JSON.stringify(merged.rows);
    t.check(merged.rows.filter((r) => r.some((v) => v !== null)).length, satisfies((n: number) => n === 10, "header + 9 rows"));
    t.check(text, satisfies((s: string) => ["1月", "2月", "3月"].every((m) => s.includes(m)), "month of each row"));
    t.check(text, satisfies((s: string) => s.includes("壬") && s.includes("甲"), "rows from every month"));
  },
});
