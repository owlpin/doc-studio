import { describe, expect, it } from "vitest";
import { tmpDir } from "./helpers";

const { RecipeStore } = await import("../agent/lib/drafts/recipes");

describe("RecipeStore.rename", () => {
  it("renames, keeps names unique, rejects empty names", async () => {
    const store = new RecipeStore(await tmpDir());
    const a = await store.save({ name: "月度清洗", source: "一月.xlsx", steps: [] });
    await store.save({ name: "周报格式", source: "周报.xlsx", steps: [] });
    const renamed = await store.rename(a.id, "  月度销售清洗 ");
    expect(renamed).toMatchObject({ id: a.id, name: "月度销售清洗", source: "一月.xlsx" });
    expect((await store.get("月度销售清洗")).id).toBe(a.id);
    await expect(store.rename(a.id, "周报格式")).rejects.toThrow(/已有名为「周报格式」/);
    await expect(store.rename(a.id, "  ")).rejects.toThrow(/不能为空/);
    expect((await store.list()).map((r) => r.name).sort()).toEqual(["周报格式", "月度销售清洗"]);
  });
});
