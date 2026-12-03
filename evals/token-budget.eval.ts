import { runs, usage } from "eve/events";
import { defineEval } from "eve/evals";
import { satisfies } from "eve/evals/expect";
import type config from "./evals.config";
import { openDoc } from "./evals.config";

// The fixed prompt (instructions + tool schemas + eve's harness) is what the first model call of a
// greeting costs: 17,977 tokens before the 2026-12 trim, 17,148 after. The ceiling keeps it from
// silently growing back (token counts vary a little by model).
const FIXED_PROMPT_CEILING = Number(process.env.EVAL_FIXED_PROMPT_CEILING ?? 18_500);

export default defineEval<typeof config>({
  description: "Reports the fixed prompt size and a typical spreadsheet task's total input tokens.",
  async test(t) {
    const hello = await t.send("你好");
    t.succeeded();
    const first = runs(hello.view)[0]?.usage;
    console.log("[tokens] fixed prompt (first call input):", first?.inputTokens);
    t.check(first?.inputTokens ?? 0, satisfies((n: number) => n > 0 && n <= FIXED_PROMPT_CEILING, "fixed prompt within ceiling"));

    const sales = { docId: t.context.salesDocId, name: "销售明细.xlsx" };
    const task = await t.send("按区域汇总销售额，告诉我哪个区域最高", openDoc(sales));
    t.succeeded();
    const total = usage(task.view).total;
    console.log(
      "[tokens] session total:",
      JSON.stringify({ input: total.inputTokens, cached: total.cacheReadTokens, output: total.outputTokens, calls: runs(task.view).length }),
    );
  },
});
