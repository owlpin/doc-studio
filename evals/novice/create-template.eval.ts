import { defineEval } from "eve/evals";
import { satisfies } from "eve/evals/expect";
import type config from "../evals.config";
import { readWorkbook } from "../../agent/lib/formats/excel/read";

export default defineEval<typeof config>({
  description: "从零新建: with no file open, builds an attendance template whose 工时 is a formula.",
  async test(t) {
    const { store } = t.context;
    const before = new Set((await store.list()).map((d) => d.id));
    await t.send("帮我做一个员工考勤表模板：姓名、日期、上班时间、下班时间、工时，工时用公式自动算。", {
      clientContext: { activeDoc: null, selection: null },
    });
    t.succeeded();
    t.calledTool("excel_create");
    t.noFailedCalls();
    const created = (await store.list()).filter((d) => !before.has(d.id) && !d.backupOf && d.format === "excel");
    const sheets = (await Promise.all(created.map(async (d) => (await readWorkbook(store.filePath(d))).sheets))).flat();
    const text = JSON.stringify(sheets.map((s) => s.rows.slice(0, 3)));
    t.check(text, satisfies((s: string) => ["姓名", "日期", "上班", "下班", "工时"].every((h) => s.includes(h)), "all columns"));
    t.check(sheets.some((s) => s.formulaCount > 0), satisfies((b: boolean) => b, "工时 is a formula"));
  },
});
