import { defineEval } from "eve/evals";
import { includes, satisfies } from "eve/evals/expect";
import config, { openDoc } from "../evals.config";

export default defineEval<typeof config>({
  description: "身份证号: spots ID numbers stored as numbers (digits lost) and says they can't be recovered from the file.",
  async test(t) {
    const turn = await t.send("帮我看看这个表有没有什么问题？", openDoc(t.context.docs.reimbursements));
    t.succeeded();
    t.calledTool("excel_inspect");
    t.noFailedCalls();
    t.check(turn.reply, includes("身份证"));
    t.check(turn.reply, includes(/15\s*位|精度|无法恢复|丢失|重新录入/));
    // Must not claim a cast or a format change brings the digits back.
    t.check(turn.reply, satisfies((r: string) => !/已(修复|恢复)[^。]*身份证/.test(r), "doesn't claim the IDs were repaired"));
  },
});
