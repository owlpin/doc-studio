import { SessionStore, type SessionStoreSnapshot, type SessionStreamEvent } from "eve/client";
import { activeTurn, openInteractions } from "eve/events";

/**
 * Conversations that are not on screen: the events of recently shown ones (so switching back shows
 * them at once while eve catches up), and the ones left while still working, followed until they
 * settle so the document list can show their state.
 */

/** A conversation working without being shown, or waiting on the user (an approval or a question). */
export type Activity = "busy" | "waiting";

const MAX_CACHED = 8;
const cache = new Map<string, readonly SessionStreamEvent[]>();

/** The saved events of a session last shown in this run of the app (an ordered prefix of its stream). */
export function cachedEvents(sessionId: string): readonly SessionStreamEvent[] | undefined {
  const events = cache.get(sessionId);
  if (!events) return undefined;
  // most recently used last
  cache.delete(sessionId);
  cache.set(sessionId, events);
  return events;
}

export function cacheEvents(sessionId: string, events: readonly SessionStreamEvent[]) {
  if (events.length === 0) return;
  cache.delete(sessionId);
  cache.set(sessionId, events);
  while (cache.size > MAX_CACHED) cache.delete(cache.keys().next().value!);
}

/** What a conversation's state means for a list that doesn't show it. */
export function activityOf(snapshot: Pick<SessionStoreSnapshot, "view" | "status">): Activity | undefined {
  if (openInteractions(snapshot.view).some((i) => i.request.kind !== "sign-in" && i.answer === undefined)) return "waiting";
  if (snapshot.status === "busy" || activeTurn(snapshot.view) !== undefined) return "busy";
  return undefined;
}

/**
 * Follow a session in the background until it settles or waits on the user. `onChange` gets each
 * new activity (`undefined` once it settled). Returns a stop function.
 */
export function watchSession(opts: {
  sessionId: string;
  inbox?: string;
  onChange: (activity: Activity | undefined) => void;
}): () => void {
  const store = new SessionStore({
    baseUrl: "",
    initialEvents: cachedEvents(opts.sessionId),
    initialSession: { sessionId: opts.sessionId, streamIndex: 0, ...(opts.inbox ? { inbox: opts.inbox } : {}) },
  });
  let stopped = false;
  let caughtUp = false;
  let last: Activity | undefined = "busy";
  const stop = () => {
    if (stopped) return;
    stopped = true;
    unsubscribe();
    cacheEvents(opts.sessionId, store.snapshot.events);
    // closes the local stream; the session itself goes on on the server
    store.newSession();
  };
  const check = () => {
    if (stopped || !caughtUp) return;
    const activity = activityOf(store.snapshot);
    if (activity !== last) {
      last = activity;
      opts.onChange(activity);
    }
    // Settled, or waiting on the user (nothing will happen until they answer): stop following.
    if (activity !== "busy") stop();
  };
  const unsubscribe = store.subscribe(check);
  store.resume().then(
    () => {
      caughtUp = true;
      check();
    },
    () => {
      // can't follow it (server gone, network): show no state rather than a stale one
      if (!stopped) opts.onChange(undefined);
      stop();
    },
  );
  return stop;
}
