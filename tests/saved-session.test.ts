import { describe, expect, it, vi } from "vitest";
import {
  bindGroup,
  dropGroup,
  GENERAL_GROUP,
  listGroupSessions,
  loadGroupSession,
  migrateGroupsPerDoc,
  migrateLegacySession,
  removeGroupSession,
  saveGroupSession,
  selectGroupSession,
  sessionGone,
  titleGroupSession,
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

  it("lists a group's conversations, most recent first, and reopens an earlier one", () => {
    const s = memoryStorage();
    saveGroupSession("d_a", { sessionId: "s1", streamIndex: 1 }, s, 100);
    titleGroupSession("d_a", "s1", "  把全文\n翻译成英文 ", s);
    saveGroupSession("d_a", undefined, s, 150);
    saveGroupSession("d_a", { sessionId: "s2", streamIndex: 1 }, s, 200);
    titleGroupSession("d_a", "s2", "润色", s);
    titleGroupSession("d_a", "s2", "later messages don't rename it", s);
    expect(listGroupSessions("d_a", s)).toEqual({
      current: "s2",
      list: [
        { sessionId: "s2", title: "润色", createdAt: 200, updatedAt: 200 },
        { sessionId: "s1", title: "把全文 翻译成英文", createdAt: 100, updatedAt: 100 },
      ],
    });
    selectGroupSession("d_a", "s1", s, 300);
    expect(loadGroupSession("d_a", s)?.sessionId).toBe("s1");
    expect(listGroupSessions("d_a", s).list[0]?.sessionId).toBe("s1");
    // an unknown session changes nothing
    selectGroupSession("d_a", "nope", s);
    expect(loadGroupSession("d_a", s)?.sessionId).toBe("s1");
    expect(listGroupSessions("d_missing", s)).toEqual({ list: [] });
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

describe("removeGroupSession", () => {
  it("removes one conversation; removing the current one leaves the group without a current one", () => {
    const kv = memoryStorage();
    saveGroupSession("r1", { sessionId: "a", streamIndex: 0 }, kv, 1);
    saveGroupSession("r1", { sessionId: "b", streamIndex: 0 }, kv, 2);
    saveGroupSession("r2", { sessionId: "a", streamIndex: 0 }, kv, 3);
    removeGroupSession("r1", "a", kv);
    expect(listGroupSessions("r1", kv)).toEqual({ current: "b", list: [expect.objectContaining({ sessionId: "b" })] });
    expect(loadGroupSession("r2", kv)?.sessionId).toBe("a");
    removeGroupSession("r1", "b", kv);
    expect(listGroupSessions("r1", kv)).toEqual({ list: [] });
    expect(loadGroupSession("r1", kv)).toBeUndefined();
    removeGroupSession("missing", "x", kv);
  });
});

describe("groups per document", () => {
  it("a derived document continues its original's current conversation, once", () => {
    const s = memoryStorage();
    saveGroupSession("d_root", { sessionId: "s1", streamIndex: 1 }, s);
    saveGroupSession("d_own", { sessionId: "s9", streamIndex: 1 }, s);
    const docs = [
      { id: "d_root", rootId: "d_root" },
      { id: "d_child", rootId: "d_root" },
      { id: "d_own", rootId: "d_root" },
      { id: "d_orphan", rootId: "d_gone" },
    ];
    migrateGroupsPerDoc(docs, s);
    expect(loadGroupSession("d_root", s)?.sessionId).toBe("s1");
    expect(loadGroupSession("d_child", s)?.sessionId).toBe("s1");
    // A document with a conversation of its own keeps it.
    expect(loadGroupSession("d_own", s)?.sessionId).toBe("s9");
    expect(loadGroupSession("d_orphan", s)).toBeUndefined();

    // Only once: a later run changes nothing.
    saveGroupSession("d_root", { sessionId: "s2", streamIndex: 1 }, s);
    migrateGroupsPerDoc([...docs, { id: "d_new", rootId: "d_root" }], s);
    expect(loadGroupSession("d_new", s)).toBeUndefined();
  });
});
