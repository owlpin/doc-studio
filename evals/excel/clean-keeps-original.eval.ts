import { createHash } from "node:crypto";
import { readFile } from "node:fs/promises";
import { defineEval } from "eve/evals";
import { equals } from "eve/evals/expect";
import type config from "../evals.config";

export default defineEval<typeof config>({
  description: "Cleaning creates a new version with duplicates removed and leaves the original file untouched.",
  async test(t) {
    const { store, salesDocId } = t.context;
    const original = store.filePath(await store.get(salesDocId));
    const hash = async () => createHash("sha256").update(await readFile(original)).digest("hex");
    const before = await hash();

    await t.send(
      `清洗 docId ${salesDocId}：去除首尾空格，删除完全重复的行，把「销量」转成数字。直接执行，不用再确认。`,
    );
    t.succeeded();
    t.calledTool("excel_transform", { output: { rowsAfter: 4 } }); // 5 rows, 1 duplicate
    t.check(await hash(), equals(before));
  },
});
