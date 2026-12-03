import { defineEval } from "eve/evals";
import { includes, satisfies } from "eve/evals/expect";
import config, { openDoc } from "../evals.config";
import { paraText } from "../../agent/lib/formats/word/model";
import { readDocx } from "../../agent/lib/formats/word/read";

export default defineEval<typeof config>({
  description: "Adding a section inserts a heading at the same level as the others, at the end, without touching existing text.",
  async test(t) {
    const { store } = t.context;
    const report = await t.context.fresh("report");
    const before = await readDocx(store.filePath(await store.get(report.docId)));
    await t.send("在文档末尾补一个「三、风险」章节，列 2-3 条风险点。", openDoc(report));
    t.succeeded();
    t.calledTool("word_edit");
    t.noFailedCalls();
    // Edits are written to the file as they are made.
    const after = (await readDocx(store.filePath(await store.get(report.docId)))).blocks;
    const text = (b: (typeof after)[number] | undefined) => (b?.type === "p" ? paraText(b) : (b?.type ?? ""));
    const at = after.findIndex((b) => b.type === "p" && b.role === "h1" && paraText(b).includes("风险"));
    t.check(text(after[at]), includes("风险"));
    t.check(after.slice(at + 1).filter((b) => b.type === "p" && b.list).length, satisfies((n: number) => n >= 2, "2+ list items under it"));
    // Everything before the new section reads as before.
    t.check(
      after.slice(0, before.blocks.length).filter((b) => b.type === "p").map(text).join("\n"),
      satisfies((s: string) => before.blocks.filter((b) => b.type === "p").every((b) => s.includes(text(b))), "existing text untouched"),
    );
  },
});
