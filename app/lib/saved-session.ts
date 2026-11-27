/**
 * The conversation survives restarts: the eve session cursor is saved in localStorage and,
 * on launch, eve replays the session from the server (`resume`).
 */

const SESSION_KEY = "doc-studio.session";

export type SavedSession = { sessionId: string; streamIndex: number; inbox?: string };

export function loadSession(): SavedSession | undefined {
  try {
    const v = JSON.parse(localStorage.getItem(SESSION_KEY) ?? "null") as Partial<SavedSession> | null;
    if (!v || typeof v.sessionId !== "string" || !v.sessionId) return undefined;
    // The cursor never extends replay coverage: with no saved events the whole session is replayed.
    return { sessionId: v.sessionId, streamIndex: 0, ...(v.inbox ? { inbox: v.inbox } : {}) };
  } catch {
    return undefined;
  }
}

export function saveSession(session: SavedSession | undefined) {
  try {
    if (session) localStorage.setItem(SESSION_KEY, JSON.stringify(session));
    else localStorage.removeItem(SESSION_KEY);
  } catch {
    // storage unavailable: the conversation just won't survive a restart
  }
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
