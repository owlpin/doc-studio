import { defineEval } from "eve/evals";
import { includes, satisfies } from "eve/evals/expect";
import config, { openDoc } from "../evals.config";
import { paraText } from "../../agent/lib/formats/word/model";
import { readDocx } from "../../agent/lib/formats/word/read";

export default defineEval<typeof config>({
  description: "Polishing one paragraph rewrites it in the file, keeps the footnote placeholder and leaves other blocks alone.",
  async test(t) {
    const { store } = t.context;
    const report = await t.context.fresh("report");
    const read = async () => (await readDocx(store.filePath(await store.get(report.docId)))).blocks;
    const before = await read();
    const turn = await t.send("把「一、概述」下面那段正文润色得更正式一些，其他内容不要动。", openDoc(report));
    t.succeeded();
    t.calledTool("word_inspect");
    t.calledTool("word_edit");
    t.noFailedCalls();
    const after = await read();
    const text = (b: (typeof after)[number] | undefined) => (b?.type === "p" ? paraText(b) : (b?.type ?? ""));
    t.check(text(after.find((b) => b.id === "b2")), includes("⟦脚注1⟧"));
    t.check(text(after.find((b) => b.id === "b2")), satisfies((s: string) => s !== text(before.find((b) => b.id === "b2")), "b2 rewritten"));
    const others = (list: typeof after) => list.filter((b) => b.id !== "b2").map(text).join("\n");
    t.check(others(after), satisfies((s: string) => s === others(before), "other blocks untouched"));
    t.check(turn.reply, includes(/变更记录|撤销/)).soft();
  },
});
