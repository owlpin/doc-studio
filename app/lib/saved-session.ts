/**
 * Conversations belong to a document (its id is the group key), or to the general group when no
 * document is open. (Before, a group was an original and every document derived from it, keyed by
 * `rootId`: see migrateGroupsPerDoc.) Each group remembers
 * its sessions in localStorage; on launch or when switching back, eve replays the group's current
 * session from the server (`resume`).
 */

const STORE_KEY = "doc-studio.sessions.v2";
/** Before conversations were per document, the whole app had one session under this key. */
const LEGACY_KEY = "doc-studio.session";

/** The group of the conversation held while no document is open. */
export const GENERAL_GROUP = "general";

export type SavedSession = { sessionId: string; streamIndex: number; inbox?: string };

export type SessionEntry = {
  sessionId: string;
  inbox?: string;
  /** The first message sent in it, for the history list. */
  title?: string;
  createdAt: number;
  updatedAt: number;
};

export type GroupSessions = { current?: string; list: SessionEntry[] };
export type SessionStore = Record<string, GroupSessions>;

type KV = Pick<Storage, "getItem" | "setItem" | "removeItem">;

function defaultStorage(): KV | undefined {
  try {
    return globalThis.localStorage;
  } catch {
    return undefined;
  }
}

function readStore(storage: KV | undefined): SessionStore {
  try {
    const v = JSON.parse(storage?.getItem(STORE_KEY) ?? "null") as unknown;
    return v && typeof v === "object" && !Array.isArray(v) ? (v as SessionStore) : {};
  } catch {
    return {};
  }
}

function writeStore(storage: KV | undefined, store: SessionStore) {
  try {
    storage?.setItem(STORE_KEY, JSON.stringify(store));
  } catch {
    // storage unavailable: conversations just won't survive a restart
  }
}

function update(storage: KV | undefined, fn: (store: SessionStore) => void) {
  const store = readStore(storage);
  fn(store);
  writeStore(storage, store);
}

function group(store: SessionStore, key: string): GroupSessions {
  const g = store[key];
  if (g && Array.isArray(g.list)) return g;
  return (store[key] = { list: [] });
}

/**
 * Move the single session of earlier versions into the general group: it mixed documents, so no
 * single document owns it. Runs once; later calls find no legacy key.
 */
export function migrateLegacySession(storage: KV | undefined = defaultStorage(), now = Date.now()) {
  let raw: string | null = null;
  try {
    raw = storage?.getItem(LEGACY_KEY) ?? null;
  } catch {
    return;
  }
  if (!storage || raw == null) return;
  let legacy: Partial<SavedSession> | null = null;
  try {
    legacy = JSON.parse(raw) as Partial<SavedSession> | null;
  } catch {
    // unreadable: dropped below
  }
  if (legacy && typeof legacy.sessionId === "string" && legacy.sessionId) {
    const { sessionId, inbox } = legacy;
    update(storage, (store) => {
      const g = group(store, GENERAL_GROUP);
      if (!g.list.some((e) => e.sessionId === sessionId))
        g.list.push({ sessionId, ...(inbox ? { inbox } : {}), title: "早前的对话", createdAt: now, updatedAt: now });
      g.current ??= sessionId;
    });
  }
  try {
    storage.removeItem(LEGACY_KEY);
  } catch {
    // ignore
  }
}

/** Set once the groups were split per document. */
const PER_DOC_KEY = "doc-studio.sessions.perDoc";

/**
 * Groups used to be keyed by `rootId` (an original and everything derived from it). The original keeps
 * its group (its id is the rootId); every other document of it continues the group's current
 * conversation, as it did. Runs once.
 */
export function migrateGroupsPerDoc(docs: { id: string; rootId: string }[], storage: KV | undefined = defaultStorage(), now = Date.now()) {
  try {
    if (!storage || storage.getItem(PER_DOC_KEY)) return;
  } catch {
    return;
  }
  update(storage, (store) => {
    for (const d of docs) {
      if (d.rootId === d.id || store[d.id]) continue;
      const root = store[d.rootId];
      const entry = root?.current ? root.list?.find((e) => e.sessionId === root.current) : undefined;
      if (entry) store[d.id] = { current: entry.sessionId, list: [{ ...entry, updatedAt: now }] };
    }
  });
  try {
    storage.setItem(PER_DOC_KEY, "1");
  } catch {
    // ignore
  }
}

/** The group's current session, to resume. */
export function loadGroupSession(key: string, storage: KV | undefined = defaultStorage()): SavedSession | undefined {
  const g = readStore(storage)[key];
  const entry = g?.current ? g.list?.find((e) => e.sessionId === g.current) : undefined;
  if (!entry) return undefined;
  // The cursor never extends replay coverage: with no saved events the whole session is replayed.
  return { sessionId: entry.sessionId, streamIndex: 0, ...(entry.inbox ? { inbox: entry.inbox } : {}) };
}

/** Record the group's session cursor (`undefined`: the group starts a new conversation). */
export function saveGroupSession(
  key: string,
  session: SavedSession | undefined,
  storage: KV | undefined = defaultStorage(),
  now = Date.now(),
) {
  update(storage, (store) => {
    const g = group(store, key);
    if (!session) {
      g.current = undefined;
      return;
    }
    const entry = g.list.find((e) => e.sessionId === session.sessionId);
    if (entry) {
      entry.updatedAt = now;
      if (session.inbox) entry.inbox = session.inbox;
    } else {
      g.list.push({ sessionId: session.sessionId, ...(session.inbox ? { inbox: session.inbox } : {}), createdAt: now, updatedAt: now });
    }
    g.current = session.sessionId;
  });
}

/**
 * Let a group without a conversation continue `sessionId` (the agent produced a document of another
 * group from it). A group that already has a conversation keeps it.
 */
export function bindGroup(key: string, sessionId: string, storage: KV | undefined = defaultStorage(), now = Date.now()) {
  update(storage, (store) => {
    const g = group(store, key);
    if (g.current) return;
    const known = Object.values(store)
      .flatMap((x) => x.list ?? [])
      .find((e) => e.sessionId === sessionId);
    if (!g.list.some((e) => e.sessionId === sessionId))
      g.list.push({ ...(known ?? { sessionId, createdAt: now }), updatedAt: now });
    g.current = sessionId;
  });
}

/** The group's conversations, most recently used first. */
export function listGroupSessions(key: string, storage: KV | undefined = defaultStorage()): { current?: string; list: SessionEntry[] } {
  const g = readStore(storage)[key];
  const list = Array.isArray(g?.list) ? [...g.list].sort((a, b) => b.updatedAt - a.updatedAt) : [];
  return { ...(g?.current ? { current: g.current } : {}), list };
}

/** Make one of the group's earlier conversations its current one again. */
export function selectGroupSession(key: string, sessionId: string, storage: KV | undefined = defaultStorage(), now = Date.now()) {
  update(storage, (store) => {
    const g = group(store, key);
    const entry = g.list.find((e) => e.sessionId === sessionId);
    if (!entry) return;
    entry.updatedAt = now;
    g.current = sessionId;
  });
}

/** Name a conversation after the first message sent in it (kept once set). */
export function titleGroupSession(key: string, sessionId: string, title: string, storage: KV | undefined = defaultStorage()) {
  const t = title.replace(/\s+/g, " ").trim();
  if (!t) return;
  update(storage, (store) => {
    const entry = store[key]?.list?.find((e) => e.sessionId === sessionId);
    if (entry && !entry.title) entry.title = t.length > 40 ? `${t.slice(0, 40)}…` : t;
  });
}

/** Remove one conversation from the group's list (the current one too: the group then starts afresh). It stays on the server. */
export function removeGroupSession(key: string, sessionId: string, storage: KV | undefined = defaultStorage()) {
  update(storage, (store) => {
    const g = store[key];
    if (!g || !Array.isArray(g.list)) return;
    g.list = g.list.filter((e) => e.sessionId !== sessionId);
    if (g.current === sessionId) g.current = undefined;
  });
}

/** Forget a group's conversations (its documents were removed). They stay on the server. */
export function dropGroup(key: string, storage: KV | undefined = defaultStorage()) {
  update(storage, (store) => {
    delete store[key];
  });
}

/**
 * Whether the server still has the session. Resuming one it lost (its local state was reset)
 * would stay "resuming" forever, so the app checks in parallel and starts afresh on a 404.
 * Any other outcome (slow start, network error) counts as "still there": resume copes with those.
 */
export async function sessionGone(sessionId: string, fetchImpl: typeof fetch = fetch): Promise<boolean> {
  const ctl = new AbortController();
  const timer = setTimeout(() => ctl.abort(), 30_000);
  try {
    const res = await fetchImpl(`/eve/v1/session/${encodeURIComponent(sessionId)}/stream`, { signal: ctl.signal });
    return res.status === 404;
  } catch {
    return false;
  } finally {
    clearTimeout(timer);
    // only the status was needed: close the stream
    ctl.abort();
  }
}
