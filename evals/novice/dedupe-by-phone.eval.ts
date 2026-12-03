import { defineEval } from "eve/evals";
import { satisfies } from "eve/evals/expect";
import config, { openDoc } from "../evals.config";
import { column, savedSheet } from "./sheet";

export default defineEval<typeof config>({
  description: "去重: removes customers repeated under the same phone number, keeping the first record.",
  async test(t) {
    const { store } = t.context;
    const customers = await t.context.fresh("customers");
    await t.send("手机号重复的客户只保留最早登记的那条，直接改。", openDoc(customers));
    t.succeeded();
    t.calledTool("excel_transform");
    t.noFailedCalls();
    const sheet = await savedSheet(store, customers.docId);
    t.check(column(sheet, "手机号"), satisfies((v: unknown[] | undefined) => v?.length === 4 && new Set(v).size === 4, "4 unique phone numbers left"));
    t.check(column(sheet, "登记日期"), satisfies((v: unknown[] | undefined) => JSON.stringify(v) === JSON.stringify(["2026-01-03", "2026-01-04", "2026-02-11", "2026-03-02"]), "earliest record kept"));
  },
});
