import { defineEval } from "eve/evals";
import { includes, satisfies } from "eve/evals/expect";
import config, { openDoc } from "../evals.config";
import { plain } from "./sheet";

export default defineEval<typeof config>({
  description: "按部门汇总: merged 部门 cells and a 合计 row don't throw the per-department totals off.",
  async test(t) {
    const { payroll } = t.context.docs;
    const turn = await t.send("每个部门的工资加起来是多少？", openDoc(payroll));
    t.succeeded();
    t.calledTool("excel_query");
    t.noFailedCalls();
    const reply = plain(turn.reply);
    t.check(reply, includes("18000")); // 销售部: 5000 + 6000 + 7000
    t.check(reply, includes("17000")); // 技术部: 9000 + 8000
    // Counting the 合计 row (35000) as data would double the total to 70000.
    t.check(reply, satisfies((r: string) => !r.includes("70000"), "合计 row not counted as data"));
  },
});
