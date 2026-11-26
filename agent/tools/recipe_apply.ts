import { defineTool } from "eve/tools";
import { z } from "zod";
import { drafts, recipes } from "../lib/excel-context";
import { draftOutcome, summarizeDiffs } from "../lib/drafts/describe";
import { recipeOps } from "../lib/drafts/recipes";
import { docIdSchema } from "../lib/formats/excel/schemas";

export default defineTool({
  label: { start: ({ recipe }) => `套用配方「${recipe}」` },
  description:
    "把一个已保存的配方套用到文档上，结果写入草稿等待用户确认。recipe 可以是配方名称或 ID（用 recipe_list 查看）。" +
    "配方只涉及一张工作表时，可用 sheet 指定套用到哪张表（默认第一张）。",
  inputSchema: z.object({
    docId: docIdSchema,
    recipe: z.string().describe("配方名称或 ID"),
    sheet: z.string().optional(),
  }),
  async execute({ docId, recipe, sheet }) {
    const r = await recipes().get(recipe);
    const m = await drafts().load(docId);
    const { ops, notes } = recipeOps(r, m.current, sheet);
    const { entry, logs, diffs } = await drafts().addEntry(docId, { author: "agent", label: `套用配方「${r.name}」`, ops });
    return {
      docId,
      name: m.meta.name,
      recipe: r.name,
      entryId: entry.id,
      status: entry.status,
      label: entry.label,
      log: logs.flatMap((l) => l.split("；")).filter(Boolean),
      changes: summarizeDiffs(diffs),
      notes,
    };
  },
  toModelOutput(out) {
    return {
      type: "text",
      value: [draftOutcome(out), ...out.log.map((l) => `- ${l}`), ...out.notes.map((n) => `注意：${n}`)].join("\n"),
    };
  },
});
