import { describe, expect, it } from "vitest";
import type { SessionStreamEvent } from "eve/client";
import { busyElsewhere, cachedEvents, cacheEvents, groupActivity, type Watched } from "../app/lib/background-sessions";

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

describe("background conversations", () => {
  const w = (sessionId: string, groupKey: string, activity: Watched["activity"]): Watched => ({ sessionId, groupKey, activity });

  it("finds another working conversation, not the one on screen nor one waiting on the user", () => {
    expect(busyElsewhere([], "s1")).toBeUndefined();
    expect(busyElsewhere([w("s1", "a", "busy")], "s1")).toBeUndefined();
    expect(busyElsewhere([w("s2", "a", "waiting")], "s1")).toBeUndefined();
    expect(busyElsewhere([w("s2", "a", "waiting"), w("s3", "b", "busy")], "s1")).toEqual(w("s3", "b", "busy"));
    expect(busyElsewhere([w("s3", "b", "busy")], undefined)).toEqual(w("s3", "b", "busy"));
  });

  it("shows a group as waiting over working", () => {
    expect(groupActivity([w("s1", "a", "busy"), w("s2", "a", "waiting"), w("s3", "b", "busy")])).toEqual({ a: "waiting", b: "busy" });
    expect(groupActivity([w("s2", "a", "waiting"), w("s1", "a", "busy")])).toEqual({ a: "waiting" });
  });
});
