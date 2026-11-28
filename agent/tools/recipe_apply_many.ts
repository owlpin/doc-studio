import { defineTool } from "eve/tools";
import { z } from "zod";
import { drafts, recipes } from "../lib/excel-context";
import { applyRecipeToMany } from "../lib/drafts/recipes";
import { docIdSchema } from "../lib/formats/excel/schemas";

export default defineTool({
  label: { start: ({ recipe, docIds }) => `套用配方「${recipe}」到 ${docIds.length} 个表格` },
  description:
    "把一个配方套用到多个表格（如每月的报表），每个文档各自写入草稿，自动选用表头吻合的工作表；" +
    "表头不吻合、或有待确认修改的文档会跳过并说明原因。单个文档用 recipe_apply。",
  inputSchema: z.object({
    recipe: z.string().describe("配方名称或 ID"),
    docIds: z.array(docIdSchema).min(1).max(100),
  }),
  async execute({ recipe, docIds }) {
    return applyRecipeToMany(drafts(), recipes(), recipe, docIds);
  },
  toModelOutput(out) {
    const ok = out.results.filter((r) => r.ok);
    const lines = out.results.map((r) =>
      r.ok
        ? `- 「${r.name}」（${r.docId}）：${r.status === "pending" ? "已写入草稿，等待用户确认" : "已应用到草稿"}${r.notes.length ? `；${r.notes.join("；")}` : ""}`
        : `- 「${r.name}」（${r.docId}）：${r.error}`,
    );
    return {
      type: "text",
      value:
        `配方「${out.recipe}」：${ok.length}/${out.results.length} 个文档已套用。\n${lines.join("\n")}\n` +
        "不要替用户保存。告诉用户在左侧逐个查看确认，或在工具栏「配方」里用「套用到多个表格」并勾选直接保存。",
    };
  },
});
