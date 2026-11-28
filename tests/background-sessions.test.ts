import { describe, expect, it } from "vitest";
import type { SessionStreamEvent } from "eve/client";
import { cachedEvents, cacheEvents } from "../app/lib/background-sessions";

const ev = (n: number) => [{ n }] as unknown as SessionStreamEvent[];

describe("events cache", () => {
  it("keeps the events of the most recently shown conversations", () => {
    for (let i = 0; i < 8; i++) cacheEvents(`s${i}`, ev(i));
    // s0 used again: s1 is now the oldest
    expect(cachedEvents("s0")).toEqual(ev(0));
    cacheEvents("s8", ev(8));
    expect(cachedEvents("s1")).toBeUndefined();
    expect(cachedEvents("s0")).toEqual(ev(0));
    expect(cachedEvents("s8")).toEqual(ev(8));
  });

  it("ignores empty conversations", () => {
    cacheEvents("empty", []);
    expect(cachedEvents("empty")).toBeUndefined();
  });
});
