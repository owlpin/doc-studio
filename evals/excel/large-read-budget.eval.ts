import { calls } from "eve/events";
import { defineEval } from "eve/evals";
import { satisfies } from "eve/evals/expect";
import readRange from "../../agent/tools/excel_read_range";
import query from "../../agent/tools/excel_query";
import type config from "../evals.config";

const BUDGET = 12_000;
const HEADROOM = 2_000; // title line, formulas and other notes around the table

export default defineEval<typeof config>({
  description: "Reading a large sheet gives the model at most ~12,000 characters per call, and the agent still answers.",
  async test(t) {
    const turn = await t.send(
      `用 excel_read_range 读取 docId ${t.context.bigDocId} 的 A1:H500 原始单元格（maxRows 设为 500），` +
        `再用 excel_query 列出全部订单（不加筛选，limit 100），然后告诉我第 2 行的订单号和读到的最后一行行号。`,
    );
    t.succeeded();
    t.calledTool("excel_read_range");
    t.noFailedCalls();

    const shown: { tool: string; chars: number; raw: number }[] = [];
    for (const c of calls(turn.view, { kind: "tool" })) {
      const def = c.name === "excel_read_range" ? readRange : c.name === "excel_query" ? query : undefined;
      if (!def || c.output === undefined) continue;
      const out = (def as any).toModelOutput(c.output);
      shown.push({ tool: c.name, chars: String(out.value).length, raw: JSON.stringify(c.output).length });
    }
    console.log("[budget]", JSON.stringify(shown));
    t.check(shown, satisfies((s: typeof shown) => s.length > 0 && s.every((x) => x.chars <= BUDGET + HEADROOM), "every table result within budget"));
    t.check(turn.reply, satisfies((r: string) => r.includes("SO-00001"), "reports the first order id"));
  },
});
