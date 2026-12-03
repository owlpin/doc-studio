import { defineEval } from "eve/evals";
import { includes, satisfies } from "eve/evals/expect";
import config, { openDoc } from "../evals.config";
import { column, savedSheet } from "./sheet";

export default defineEval<typeof config>({
  description: "VLOOKUP: fills each person's salary in from another file and says who wasn't found.",
  async test(t) {
    const { store, docs } = t.context;
    const roster = await t.context.fresh("roster");
    const { salaries } = docs;
    const turn = await t.send(`把 [${salaries.name}] 里的工资按姓名填到这个名单里，直接改。`, openDoc(roster, [salaries]));
    t.succeeded();
    t.calledTool("excel_lookup");
    t.noFailedCalls();
    const pay = column(await savedSheet(store, roster.docId), "工资");
    // 张三 5000, 李四 (trailing space in the name) 6000, 赵六 9000, 周八 not in 工资明细.
    t.check(pay?.slice(0, 3), satisfies((v: unknown[] | undefined) => JSON.stringify(v) === "[5000,6000,9000]", "salaries matched by name"));
    t.check(pay?.[3] ?? null, satisfies((v: unknown) => v === null || v === "", "no salary invented for 周八"));
    t.check(turn.reply, includes("周八"));
  },
});
