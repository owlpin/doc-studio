import { defineEval } from "eve/evals";
import type config from "../evals.config";

export default defineEval<typeof config>({
  description: "Produces a chart and a saved report when asked for a report.",
  async test(t) {
    await t.send(`基于 docId ${t.context.salesDocId} 生成一份简短的销售分析报告，包含各区域销量对比图。`);
    t.succeeded();
    t.calledSkill("report-writing").soft();
    t.calledTool("excel_query");
    t.calledTool("report_generate");
    t.noFailedCalls();
  },
});
