/**
 * 最近: the documents used lately, wherever their files are (newest first). The sidebar's main list:
 * most files come from Downloads, the desktop or a chat app's folder, not from one folder.
 */
const KEY = "doc-studio.recentDocs";
const MAX = 50;

type KV = Pick<Storage, "getItem" | "setItem">;
type Seed = { id: string; createdAt: string; savedAt?: string };

function storage(): KV | undefined {
  try {
    return globalThis.localStorage;
  } catch {
    return undefined;
  }
}

/** The ids, newest first; null when never recorded. */
function read(kv: KV | undefined): string[] | null {
  try {
    const raw = kv?.getItem(KEY);
    if (raw == null) return null;
    const v = JSON.parse(raw) as unknown;
    return Array.isArray(v) ? v.filter((x): x is string => typeof x === "string") : [];
  } catch {
    return [];
  }
}

function write(kv: KV | undefined, ids: string[]) {
  try {
    kv?.setItem(KEY, JSON.stringify(ids.slice(0, MAX)));
  } catch {
    // storage unavailable: the list just won't survive a restart
  }
}

/**
 * The recent list. The first time (an upgrade), it starts from the documents there are, the last
 * saved first, so none of them disappears from the sidebar.
 */
export function readRecent(seed: Seed[], kv: KV | undefined = storage()): string[] {
  const ids = read(kv);
  if (ids) return ids;
  const first = [...seed].sort((a, b) => (b.savedAt ?? b.createdAt).localeCompare(a.savedAt ?? a.createdAt)).map((d) => d.id);
  write(kv, first);
  return first.slice(0, MAX);
}

/** `id` was just used: to the top. */
export function touchRecent(id: string, kv: KV | undefined = storage()): string[] {
  const next = [id, ...(read(kv) ?? []).filter((x) => x !== id)].slice(0, MAX);
  write(kv, next);
  return next;
}

/** Off the list (the file itself stays). */
export function removeRecent(id: string, kv: KV | undefined = storage()): string[] {
  const next = (read(kv) ?? []).filter((x) => x !== id);
  write(kv, next);
  return next;
}
