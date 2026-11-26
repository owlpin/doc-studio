import { defineTool } from "eve/tools";
import { z } from "zod";
import { recipes } from "../lib/excel-context";

export default defineTool({
  label: { start: ({ recipe }) => `删除配方「${recipe}」` },
  description: "删除一个已保存的配方（名称或 ID）。只在用户明确要求删除时调用。",
  inputSchema: z.object({ recipe: z.string().describe("配方名称或 ID") }),
  async execute({ recipe }) {
    const r = await recipes().get(recipe);
    await recipes().remove(r.id);
    return { name: r.name, id: r.id };
  },
  toModelOutput(out) {
    return { type: "text", value: `已删除配方「${out.name}」（${out.id}）。` };
  },
});
