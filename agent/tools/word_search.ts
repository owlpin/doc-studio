import { defineTool } from "eve/tools";
import { z } from "zod";
import { type Para, paraText } from "../lib/formats/word/model";
import { docIdSchema } from "../lib/schemas";
import { assertRegexInput, compileSafeRegex } from "../lib/safe-regex";
import { loadWordDoc } from "../lib/word-context";

const CONTEXT = 30;

export default defineTool({
  label: { start: (i) => `查找「${String((i as { query?: string })?.query ?? "").slice(0, 20)}」` },
  description: "在 Word 文档正文和表格中查找文字（或正则表达式），返回所在块 id 和上下文片段。用于定位要修改的段落、统计某个词出现的位置。",
  inputSchema: z.object({
    docId: docIdSchema,
    query: z.string().min(1),
    regex: z.boolean().default(false).describe("把 query 当作 JavaScript 正则表达式"),
    caseSensitive: z.boolean().default(false),
    limit: z.number().int().min(1).max(200).default(50),
  }),
  async execute({ docId, query, regex, caseSensitive, limit }) {
    const { meta, doc } = await loadWordDoc(docId);
    const re = compileSafeRegex(regex ? query : query.replace(/[.*+?^${}()|[\]\\]/g, "\\$&"), caseSensitive ? "g" : "gi");
    const matches: { id: string; cell?: string; snippet: string }[] = [];
    let total = 0;
    const scan = (p: Para, id: string, cell?: string) => {
      const text = paraText(p);
      if (regex) assertRegexInput(text);
      for (const m of text.matchAll(re)) {
        if (!m[0]) continue; // empty match (e.g. \d*): matchAll moves on by itself
        total++;
        if (matches.length >= limit) continue;
        const s = Math.max(0, m.index - CONTEXT);
        const e = Math.min(text.length, m.index + m[0].length + CONTEXT);
        matches.push({
          id,
          ...(cell ? { cell } : {}),
          snippet: `${s > 0 ? "…" : ""}${text.slice(s, m.index)}【${m[0]}】${text.slice(m.index + m[0].length, e)}${e < text.length ? "…" : ""}`.replace(/\n/g, "↵"),
        });
      }
    };
    for (const b of doc.blocks) {
      if (b.type === "p") scan(b, b.id);
      else if (b.type === "table")
        b.rows.forEach((r, ri) => r.cells.forEach((c, ci) => c.paras.forEach((p) => scan(p, b.id, `第${ri + 1}行第${ci + 1}列`))));
    }
    return { docId, name: meta.name, query, total, matches };
  },
  toModelOutput(out) {
    if (!out.total) return { type: "text", value: `「${out.name}」中没有找到「${out.query}」。` };
    const lines = out.matches.map((m) => `- [${m.id}${m.cell ? ` · ${m.cell}` : ""}] ${m.snippet}`);
    const more = out.total > out.matches.length ? `\n（共 ${out.total} 处，只列出前 ${out.matches.length} 处）` : "";
    return { type: "text", value: `「${out.name}」中找到 ${out.total} 处：\n${lines.join("\n")}${more}` };
  },
});
