import { defineTool } from "eve/tools";
import { z } from "zod";
import { store } from "../lib/context";
import { docIdSchema } from "../lib/schemas";

export default defineTool({
  // Low-frequency: kept out of the tool list sent on every call; found via eve__search, called via eve__tool.
  deferred: true,
  label: { start: () => "查看衍生文件" },
  description:
    "列出某个文档及其衍生文件（导入的原件和由它生成的新文件），包含 docId、文件名、格式和来源。只能查询用户已打开、选中或引用的文档；不会列出工作区里的其他文件。",
  inputSchema: z.object({ docId: docIdSchema }),
  async execute({ docId }) {
    const meta = await store().get(docId);
    // Only the document's own lineage: the agent never sees files the user didn't choose.
    const docs = (await store().list()).filter((d) => d.rootId === meta.rootId && !d.backupOf && !d.external);
    const family = new Set(docs.map((d) => d.id));
    return {
      docs: docs.map((d) => ({
        docId: d.id,
        name: d.name,
        format: d.format,
        createdAt: d.createdAt,
        origin: d.source.kind === "import" ? "导入" : `由 ${d.source.tool} 生成：${d.source.summary}`,
        // A merge's other parents belong to other files: leave their ids out.
        parentIds: d.source.kind === "derived" ? d.source.parentIds.filter((p) => family.has(p)) : [],
      })),
    };
  },
});
