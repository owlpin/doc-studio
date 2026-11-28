import { describe, expect, it, vi } from "vitest";
import {
  bindGroup,
  dropGroup,
  GENERAL_GROUP,
  loadGroupSession,
  migrateLegacySession,
  saveGroupSession,
  sessionGone,
} from "../app/lib/saved-session";

function memoryStorage(init: Record<string, string> = {}) {
  const m = new Map(Object.entries(init));
  return {
    getItem: (k: string) => m.get(k) ?? null,
    setItem: (k: string, v: string) => void m.set(k, v),
    removeItem: (k: string) => void m.delete(k),
    raw: m,
  };
}

describe("per-group sessions", () => {
  it("keeps one current session per document group", () => {
    const s = memoryStorage();
    saveGroupSession("d_a", { sessionId: "s1", streamIndex: 40, inbox: "i1" }, s);
    saveGroupSession("d_b", { sessionId: "s2", streamIndex: 3 }, s);
    // the cursor is not reused: without saved events the whole session is replayed
    expect(loadGroupSession("d_a", s)).toEqual({ sessionId: "s1", streamIndex: 0, inbox: "i1" });
    expect(loadGroupSession("d_b", s)).toEqual({ sessionId: "s2", streamIndex: 0 });
    expect(loadGroupSession(GENERAL_GROUP, s)).toBeUndefined();
  });

  it("starts a new conversation when the session is cleared, keeping the old one listed", () => {
    const s = memoryStorage();
    saveGroupSession("d_a", { sessionId: "s1", streamIndex: 1 }, s);
    saveGroupSession("d_a", undefined, s);
    expect(loadGroupSession("d_a", s)).toBeUndefined();
    saveGroupSession("d_a", { sessionId: "s3", streamIndex: 1 }, s);
    expect(loadGroupSession("d_a", s)?.sessionId).toBe("s3");
    const store = JSON.parse(s.raw.get("doc-studio.sessions.v2")!);
    expect(store.d_a.list.map((e: { sessionId: string }) => e.sessionId)).toEqual(["s1", "s3"]);
  });

  it("lets a group without a conversation continue another group's session", () => {
    const s = memoryStorage();
    saveGroupSession(GENERAL_GROUP, { sessionId: "s1", streamIndex: 1, inbox: "i1" }, s);
    bindGroup("d_new", "s1", s);
    expect(loadGroupSession("d_new", s)).toEqual({ sessionId: "s1", streamIndex: 0, inbox: "i1" });
    // a group that has its own conversation keeps it
    saveGroupSession("d_b", { sessionId: "s2", streamIndex: 1 }, s);
    bindGroup("d_b", "s1", s);
    expect(loadGroupSession("d_b", s)?.sessionId).toBe("s2");
  });

  it("forgets a removed group", () => {
    const s = memoryStorage();
    saveGroupSession("d_a", { sessionId: "s1", streamIndex: 1 }, s);
    dropGroup("d_a", s);
    expect(loadGroupSession("d_a", s)).toBeUndefined();
  });

  it("moves the single session of earlier versions into the general group, once", () => {
    const s = memoryStorage({ "doc-studio.session": JSON.stringify({ sessionId: "old", streamIndex: 9, inbox: "i0" }) });
    migrateLegacySession(s);
    expect(s.getItem("doc-studio.session")).toBeNull();
    expect(loadGroupSession(GENERAL_GROUP, s)).toEqual({ sessionId: "old", streamIndex: 0, inbox: "i0" });
    migrateLegacySession(s);
    expect(loadGroupSession(GENERAL_GROUP, s)?.sessionId).toBe("old");
  });

  it("drops an unreadable legacy session and survives a corrupt store", () => {
    const s = memoryStorage({ "doc-studio.session": "{", "doc-studio.sessions.v2": "[1]" });
    migrateLegacySession(s);
    expect(s.getItem("doc-studio.session")).toBeNull();
    expect(loadGroupSession(GENERAL_GROUP, s)).toBeUndefined();
    saveGroupSession("d_a", { sessionId: "s1", streamIndex: 1 }, s);
    expect(loadGroupSession("d_a", s)?.sessionId).toBe("s1");
  });
});

const respond = (status: number) => vi.fn(async () => new Response(status === 200 ? "" : '{"error":"Session not found."}', { status })) as unknown as typeof fetch;

describe("sessionGone", () => {
  it("is true only when the server says the session does not exist", async () => {
    expect(await sessionGone("s1", respond(404))).toBe(true);
    expect(await sessionGone("s1", respond(200))).toBe(false);
    expect(await sessionGone("s1", respond(503))).toBe(false);
  });

  it("keeps the session when the server can't be reached", async () => {
    const offline = vi.fn(async () => {
      throw new TypeError("fetch failed");
    }) as unknown as typeof fetch;
    expect(await sessionGone("s1", offline)).toBe(false);
  });

  it("asks for the session's stream", async () => {
    const f = respond(404);
    await sessionGone("wrun_1/x", f);
    expect((f as unknown as { mock: { calls: unknown[][] } }).mock.calls[0][0]).toBe("/eve/v1/session/wrun_1%2Fx/stream");
  });
});
