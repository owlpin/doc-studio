import { describe, expect, it } from "vitest";
import { readRecent, removeRecent, touchRecent } from "../app/lib/recent";

function memory() {
  const m = new Map<string, string>();
  return { getItem: (k: string) => m.get(k) ?? null, setItem: (k: string, v: string) => void m.set(k, v) };
}

describe("最近", () => {
  it("starts from the documents there are, the last saved first, so none disappears on upgrade", () => {
    const kv = memory();
    const seed = [
      { id: "a", createdAt: "2026-01-01" },
      { id: "b", createdAt: "2026-01-02", savedAt: "2026-03-01" },
      { id: "c", createdAt: "2026-02-01" },
    ];
    expect(readRecent(seed, kv)).toEqual(["b", "c", "a"]);
    // Only the first time.
    expect(readRecent([{ id: "z", createdAt: "2027-01-01" }], kv)).toEqual(["b", "c", "a"]);
  });

  it("moves a used document to the top, and takes one off", () => {
    const kv = memory();
    readRecent([], kv);
    touchRecent("a", kv);
    touchRecent("b", kv);
    expect(touchRecent("a", kv)).toEqual(["a", "b"]);
    expect(removeRecent("a", kv)).toEqual(["b"]);
    expect(readRecent([], kv)).toEqual(["b"]);
  });
});
