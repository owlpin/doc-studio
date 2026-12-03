import { defineEval } from "eve/evals";
import { includes } from "eve/evals/expect";
import type config from "../evals.config";
import { readDocx } from "../../agent/lib/formats/word/read";
import { blockText } from "../../agent/lib/formats/word/model";

export default defineEval<typeof config>({
  description: "Writing a new document from scratch produces a .docx with a title and headings.",
  async test(t) {
    const { store } = t.context;
    await t.send("帮我写一份《关于调整办公时间的通知》Word 文档：自下周一起工作日 9:00-18:00，午休 12:00-13:00，有问题联系行政部。");
    t.succeeded();
    t.calledTool("word_create");
    t.noFailedCalls();
    const docs = (await store.list()).filter((d) => !d.backupOf && d.source.kind === "derived" && d.source.tool === "word_create");
    const doc = docs.at(-1);
    t.check(doc?.name ?? "", includes("通知"));
    if (!doc) return;
    const parsed = await readDocx(store.filePath(doc));
    t.check(parsed.blocks.map(blockText).join("\n"), includes("9:00"));
  },
});
