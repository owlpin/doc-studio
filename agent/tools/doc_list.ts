import { defineTool } from "eve/tools";
import { z } from "zod";
import { store } from "../lib/context";
import { docIdSchema } from "../lib/schemas";

export default defineTool({
  // Low-frequency: kept out of the tool list sent on every call; found via eve__search, called via eve__tool.
  deferred: true,
  label: { start: () => "查看相关文件" },
  description:
    "列出与某个文档直接相关的文件：它本身、它是由哪些文件生成的、以及由它生成的文件（报告、拆分或合并结果等），包含 docId、文件名、格式和来源。" +
    "只能查询用户已打开、选中或引用的文档；不会列出工作区里的其他文件。",
  inputSchema: z.object({ docId: docIdSchema }),
  async execute({ docId }) {
    const meta = await store().get(docId);
    const all = (await store().list()).filter((d) => !d.backupOf && !d.external);
    const parentsOf = (d: typeof meta) => (d.source.kind === "derived" ? d.source.parentIds : []);
    // Only the document's direct relations: the agent never sees files the user didn't choose.
    const related = new Set([docId, ...parentsOf(meta)]);
    const docs = all.filter((d) => related.has(d.id) || parentsOf(d).includes(docId));
    const shown = new Set(docs.map((d) => d.id));
    return {
      docs: docs.map((d) => ({
        docId: d.id,
        name: d.name,
        format: d.format,
        createdAt: d.createdAt,
        relation: d.id === docId ? "本文档" : related.has(d.id) ? "来源" : "由它生成",
        origin: d.source.kind === "import" ? "用户打开的文件" : `由 ${d.source.tool} 生成：${d.source.summary}`,
        // Other parents of a merge belong to files not listed here: leave their ids out.
        parentIds: parentsOf(d).filter((p) => shown.has(p)),
      })),
    };
  },
});
