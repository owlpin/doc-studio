import { defineTool } from "eve/tools";
import { z } from "zod";
import { recipes } from "../lib/excel-context";

export default defineTool({
  label: { start: () => "查看配方" },
  description: "列出已保存的配方（名称、来源、保存时间、步骤），按保存时间从新到旧，用于套用前确认用哪一个。",
  inputSchema: z.object({}),
  async execute() {
    return { recipes: await recipes().list() };
  },
  toModelOutput(out) {
    if (!out.recipes.length) return { type: "text", value: "还没有保存任何配方。" };
    const when = (iso: string) => {
      const d = new Date(iso);
      const p = (n: number) => String(n).padStart(2, "0");
      return `${d.getFullYear()}-${p(d.getMonth() + 1)}-${p(d.getDate())} ${p(d.getHours())}:${p(d.getMinutes())}`;
    };
    return {
      type: "text",
      value:
        "按保存时间从新到旧：\n" +
        out.recipes
          .map(
            (r, i) =>
              `- 「${r.name}」（${r.id}，${when(r.createdAt)} 保存${i === 0 ? "，最新" : ""}，来自 ${r.source}）${r.description ? `：${r.description}` : ""}\n  步骤：${r.steps.join("；")}`,
          )
          .join("\n"),
    };
  },
});
