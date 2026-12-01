import { defineTool } from "eve/tools";
import { z } from "zod";
import { docIdSchema } from "../lib/schemas";
import { wordDrafts } from "../lib/word-context";

export default defineTool({
  // Low-frequency: kept out of the tool list sent on every call; found via eve__search, called via eve__tool.
  deferred: true,
  label: { start: () => "保存为新版本" },
  description:
    "把 Word 文档草稿中已接受的修改保存为一个新版本 .docx（原文件不变，草稿随之清空）。只在用户明确要求保存时调用；" +
    "如果还有待用户确认的修改会失败，此时请用户先在预览中接受或拒绝。",
  inputSchema: z.object({
    docId: docIdSchema,
    name: z.string().optional().describe("新文件名；默认「原名（编辑）.docx」"),
  }),
  async execute({ docId, name }) {
    const service = wordDrafts();
    const labels = ((await service.drafts.read(docId))?.entries ?? []).map((e) => e.label);
    const { meta, warnings } = await service.commit(docId, name);
    return { newDocId: meta.id, name: meta.name, parentId: docId, changes: labels, warnings };
  },
  toModelOutput(out) {
    return {
      type: "text",
      value: [
        `已保存为新版本「${out.name}」（docId ${out.newDocId}，来自 ${out.parentId}），包含 ${out.changes.length} 项修改。`,
        ...(out.warnings.length ? ["注意：", ...out.warnings.map((w) => `- ${w}`)] : []),
      ].join("\n"),
    };
  },
});
