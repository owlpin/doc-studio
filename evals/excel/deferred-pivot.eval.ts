import { defineEval } from "eve/evals";
import type config from "../evals.config";

export default defineEval<typeof config>({
  description: "Finds the deferred excel_pivot tool through the tool catalog and builds a pivot sheet.",
  async test(t) {
    await t.send(`给 docId ${t.context.salesDocId} 做一张透视表：按区域汇总销量。直接执行，不用再确认。`);
    t.succeeded();
    t.calledTool("excel_pivot");
    t.noFailedCalls();
  },
});
