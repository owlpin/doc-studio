import { defineEval } from "eve/evals";
import { includes } from "eve/evals/expect";
import type config from "../evals.config";
import { WordDraftService } from "../../agent/lib/drafts/word-service";
import { paraText } from "../../agent/lib/formats/word/model";

export default defineEval<typeof config>({
  description: "Polishing one paragraph rewrites it in the draft, keeps the footnote placeholder and leaves other blocks alone.",
  async test(t) {
    const { store, reportDocId } = t.context;
    const turn = await t.send(`docId ${reportDocId}「季度报告.docx」：把「一、概述」下面那段正文润色得更正式一些，其他内容不要动。`);
    t.succeeded();
    t.calledTool("word_inspect");
    t.calledTool("word_edit");
    t.noFailedCalls();
    const m = await new WordDraftService(store).load(reportDocId);
    const body = m.current.find((b) => b.id === "b2");
    t.check(body?.type === "p" ? paraText(body) : "", includes("⟦脚注1⟧"));
    t.check(m.current.filter((b, i) => b !== m.initial.blocks[i]).map((b) => b.id).join(","), includes("b2"));
    t.check(turn.reply, includes(/确认|接受|保存/));
  },
});
