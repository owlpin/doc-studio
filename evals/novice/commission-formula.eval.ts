import { defineEval } from "eve/evals";
import { satisfies } from "eve/evals/expect";
import config, { openDoc } from "../evals.config";
import { savedSheet } from "./sheet";

export default defineEval<typeof config>({
  description: "写公式: adds a 提成 column as a live 5% formula, not typed-in numbers.",
  async test(t) {
    const { store } = t.context;
    const commission = await t.context.fresh("commission");
    await t.send("加一列提成，按销售额的 5% 算。要用公式，以后改销售额提成能跟着变。", openDoc(commission));
    t.succeeded();
    t.noFailedCalls();
    const sheet = await savedSheet(store, commission.docId);
    const c = sheet?.rows[0]?.findIndex((v) => typeof v === "string" && v.includes("提成")) ?? -1;
    t.check(c, satisfies((i: number) => i >= 0, "a 提成 column"));
    if (!sheet || c < 0) return;
    const formulas = [1, 2, 3, 4].map((r) => sheet.formulas?.[r]?.[c] ?? "");
    t.check(formulas, satisfies((f: string[]) => f.every((x) => /B\d+/.test(x) && /(0\.05|5%|\/\s*20)/.test(x)), "each row is =B*5%"));
    t.check(sheet.rows.slice(1, 5).map((r) => r[c]), satisfies((v: unknown[]) => JSON.stringify(v) === "[600,400,750,300]", "values computed"));
  },
});
