import { defineTool } from "eve/tools";
import { z } from "zod";
import { drafts, recipes } from "../lib/excel-context";
import { describeStep, recipeFromDraft } from "../lib/drafts/recipes";
import { docIdSchema } from "../lib/formats/excel/schemas";

export default defineTool({
  label: { start: ({ name }) => `存为配方「${name}」` },
  description:
    "把文档草稿里已接受的清洗、排序、格式、条件格式、数据验证、冻结等步骤存成可复用的「配方」，以后对同样结构的表一键套用（不需要再调用模型）。" +
    "改具体单元格的值、增删行、工作表操作这类与数据绑定的步骤不会存入。同名配方会被覆盖。在用户要求保存流程/配方时调用。",
  inputSchema: z.object({
    docId: docIdSchema,
    name: z.string().min(1).max(40).describe("配方名称，如「月度销售清洗」"),
    description: z.string().max(200).optional(),
  }),
  async execute({ docId, name, description }) {
    const { steps, skipped, source } = await recipeFromDraft(drafts(), docId);
    const r = await recipes().save({ name: name.trim(), description, source, steps });
    return { id: r.id, name: r.name, steps: r.steps.map(describeStep), skipped, source };
  },
  toModelOutput(out) {
    return {
      type: "text",
      value: [
        `已保存配方「${out.name}」（${out.id}），来自「${out.source}」，共 ${out.steps.length} 步：`,
        ...out.steps.map((s) => `- ${s}`),
        ...(out.skipped ? [`另有 ${out.skipped} 步与具体数据绑定（改单元格值、增删行等），未存入。`] : []),
      ].join("\n"),
    };
  },
});
