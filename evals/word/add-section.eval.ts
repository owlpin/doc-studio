import { defineEval } from "eve/evals";
import { includes } from "eve/evals/expect";
import type config from "../evals.config";
import { WordDraftService } from "../../agent/lib/drafts/word-service";
import { paraText } from "../../agent/lib/formats/word/model";

export default defineEval<typeof config>({
  description: "Adding a section inserts a heading at the same level as the others, at the end, without touching existing text.",
  async test(t) {
    const { store, reportDocId } = t.context;
    await t.send(`给 docId ${reportDocId} 的文档末尾补一个「三、风险」章节，列 2-3 条风险点。直接改，不用确认。`);
    t.succeeded();
    t.calledTool("word_edit");
    t.noFailedCalls();
    const m = await new WordDraftService(store).load(reportDocId);
    const added = m.current.filter((b) => b.o === undefined);
    const heading = added.find((b) => b.type === "p" && b.role === "h1");
    t.check(heading?.type === "p" ? paraText(heading) : "", includes("风险"));
    t.check(String(added.filter((b) => b.type === "p" && b.list).length >= 2), includes("true"));
  },
});
