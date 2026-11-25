import { defineEval } from "eve/evals";
import { includes } from "eve/evals/expect";
import type config from "../evals.config";

export default defineEval<typeof config>({
  description: "Answers a numeric question by inspecting then querying, and gets the number right.",
  async test(t) {
    const turn = await t.send(`docId 为 ${t.context.salesDocId} 的「销售明细.xlsx」里，各区域的销量合计分别是多少？哪个区域最高？`);
    t.succeeded();
    t.calledTool("excel_inspect");
    t.calledTool("excel_query");
    t.noFailedCalls();
    t.check(turn.reply, includes(/1,?200/)); // 华北 has the "1,200" text-number row
    t.check(turn.reply, includes("华北"));
  },
});
