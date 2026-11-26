import { defineTool } from "eve/tools";
import { z } from "zod";
import { recipes } from "../lib/excel-context";

export default defineTool({
  label: { start: () => "查看配方" },
  description: "列出已保存的配方（名称、来源、步骤），用于套用前确认用哪一个。",
  inputSchema: z.object({}),
  async execute() {
    return { recipes: await recipes().list() };
  },
  toModelOutput(out) {
    if (!out.recipes.length) return { type: "text", value: "还没有保存任何配方。" };
    return {
      type: "text",
      value: out.recipes
        .map((r) => `- 「${r.name}」（${r.id}，来自 ${r.source}）${r.description ? `：${r.description}` : ""}\n  步骤：${r.steps.join("；")}`)
        .join("\n"),
    };
  },
});
