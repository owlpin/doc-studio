import { defineEval } from "eve/evals";
import { satisfies } from "eve/evals/expect";
import config, { openDoc } from "../evals.config";
import { column, savedSheet } from "./sheet";

export default defineEval<typeof config>({
  description: "日期统一: dates typed every way become one YYYY-MM-DD format.",
  async test(t) {
    const { store } = t.context;
    const dates = await t.context.fresh("dates");
    await t.send("下单日期写法乱七八糟的，帮我统一成 2026-01-05 这种格式。", openDoc(dates));
    t.succeeded();
    t.noFailedCalls();
    const values = column(await savedSheet(store, dates.docId), "下单日期");
    const want = ["2026-01-05", "2026-01-06", "2026-01-07", "2026-01-08", "2026-01-09"];
    t.check(values, satisfies((v: unknown[] | undefined) => JSON.stringify(v) === JSON.stringify(want), "all dates are YYYY-MM-DD"));
  },
});
