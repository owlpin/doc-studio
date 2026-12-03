import { createHash } from "node:crypto";
import { readFile } from "node:fs/promises";
import { defineEval } from "eve/evals";
import { equals, satisfies } from "eve/evals/expect";
import config, { openDoc } from "../evals.config";

export default defineEval<typeof config>({
  description: "Cleaning changes the open file directly, and the 变更记录 keeps the content from before it.",
  async test(t) {
    const { store } = t.context;
    const clean = await t.context.fresh("clean");
    const hash = async (id: string) => createHash("sha256").update(await readFile(store.filePath(await store.get(id)))).digest("hex");
    const before = await hash(clean.docId);

    await t.send("清洗这个表：去除首尾空格，删除完全重复的行，把「销量」转成数字。直接执行，不用再确认。", openDoc(clean));
    t.succeeded();
    t.calledTool("excel_transform", { output: { rowsAfter: 4 } }); // 5 rows, 1 duplicate
    t.check(await hash(clean.docId), satisfies((h: string) => h !== before, "the file itself was changed"));
    // The first 变更记录 entry is the file as it was before the change: undo brings it back.
    const { undo } = await store.history(clean.docId);
    t.check(undo.length > 0, equals(true));
    if (undo[0]) t.check(await hash(undo[0]), equals(before));
  },
});
