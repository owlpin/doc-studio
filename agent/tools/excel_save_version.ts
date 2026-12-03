import { defineTool } from "eve/tools";
import { z } from "zod";
import { drafts } from "../lib/excel-context";
import { docIdSchema } from "../lib/formats/excel/schemas";

export default defineTool({
  // Low-frequency: kept out of the tool list sent on every call; found via eve__search, called via eve__tool.
  deferred: true,
  label: { start: () => "存为版本" },
  description:
    "把文档当前的内容存为一个独立的版本（新文档，挂在原文档下面，之后可以分别修改、互相对比；原文档不变）。" +
    "修改本来就会自动保存，只在用户明确要求「存为版本」「留一份」「另存一个版本」时调用。",
  inputSchema: z.object({
    docId: docIdSchema,
    name: z.string().optional().describe("版本名，如「初稿」；默认「原名（版本 N）」"),
  }),
  async execute({ docId, name }) {
    const { meta, warnings } = await drafts().saveVersion(docId, name);
    return { newDocId: meta.id, name: meta.name, parentId: docId, warnings };
  },
  toModelOutput(out) {
    return {
      type: "text",
      value: [
        `已存为版本「${out.name}」（docId ${out.newDocId}，来自 ${out.parentId}）。`,
        ...(out.warnings.length ? ["注意：", ...out.warnings.map((w) => `- ${w}`)] : []),
      ].join("\n"),
    };
  },
});
