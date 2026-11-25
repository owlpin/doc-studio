import { defineEval } from "eve/evals";

export default defineEval({
  description: "Small talk doesn't touch documents.",
  async test(t) {
    await t.send("你好，你能做什么？");
    t.succeeded();
    t.notCalledTool("excel_transform");
    t.notCalledTool("excel_write");
  },
});
