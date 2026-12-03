import { defineEval } from "eve/evals";
import { includes, satisfies } from "eve/evals/expect";
import config, { openDoc } from "../evals.config";
import { plain } from "./sheet";

export default defineEval<typeof config>({
  description: "数字存成文本: the total counts amounts stored as text and leaves the 合计 row out.",
  async test(t) {
    const turn = await t.send("报销金额一共是多少？", openDoc(t.context.docs.reimbursements));
    t.succeeded();
    t.calledTool("excel_query");
    t.noFailedCalls();
    const reply = plain(turn.reply);
    t.check(reply, includes("2300")); // 1200 + 350 + 480 + 270
    t.check(reply, satisfies((r: string) => !r.includes("4600"), "合计 row not added again"));
    t.check(reply, includes(/文本/)).soft(); // worth telling: Excel's own SUM would skip three of them
  },
});
