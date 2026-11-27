import { describe, expect, it } from "vitest";
import { maxOf, minOf, pushAll, spliceAll } from "../agent/lib/array";

describe("array helpers", () => {
  const big = Array.from({ length: 300_000 }, (_, i) => i);

  it("pushAll / minOf / maxOf work past the argument limit", () => {
    expect(pushAll([-1], big).length).toBe(300_001);
    expect(minOf(big)).toBe(0);
    expect(maxOf(big)).toBe(299_999);
  });

  it("spliceAll matches splice for small and large inputs", () => {
    for (const items of [[7, 8], big]) {
      const a = [1, 2, 3, 4, 5];
      const b = [1, 2, 3, 4, 5];
      spliceAll(a, 1, 2, items);
      b.splice(1, 2, ...items.slice(0, 2));
      if (items.length === 2) expect(a).toEqual(b);
      else expect([a.length, a[0], a[1], a.at(-3), a.at(-1)]).toEqual([300_003, 1, 0, 299_999, 5]);
    }
    const c = [1, 2];
    spliceAll(c, 10, 0, big); // start past the end clamps like splice
    expect([c.length, c[2]]).toEqual([300_002, 0]);
  });
});
