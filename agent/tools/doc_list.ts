import { defineTool } from "eve/tools";
import { z } from "zod";
import { store } from "../lib/context";

export default defineTool({
  label: { start: () => "查看工作区文档" },
  description:
    "列出工作区中的所有文档（用户导入的原件和工具生成的新版本），包含 docId、文件名、格式和来源。不确定用户指的是哪个文件时先调用。",
  inputSchema: z.object({}),
  async execute() {
    const docs = (await store().list()).filter((d) => !d.backupOf && !d.external);
    return {
      docs: docs.map((d) => ({
        docId: d.id,
        name: d.name,
        format: d.format,
        createdAt: d.createdAt,
        origin: d.source.kind === "import" ? "导入" : `由 ${d.source.tool} 生成：${d.source.summary}`,
        parentIds: d.source.kind === "derived" ? d.source.parentIds : [],
      })),
    };
  },
});
