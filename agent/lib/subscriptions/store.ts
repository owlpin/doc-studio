import { mkdirSync, readFileSync, renameSync, statSync, writeFileSync } from "node:fs";
import path from "node:path";
import { subscriptionsFile } from "../paths";

/**
 * Subscription sign-ins live in one local JSON file (mode 0600). The Electron main
 * process writes it when the user signs in or picks a model; the eve server reads it
 * before every model call, and writes it back when a plugin renews a token. Tokens
 * are stored in plain text, readable only by the current user.
 */

export type SubscriptionId = "workbuddy" | "qwenwork";

/** A plugin's sign-in as OpenCode stores it: `{ type: "oauth", access, refresh, expires, ... }`. */
export type AuthRecord = { type: "oauth"; access?: string; refresh?: string; expires?: number; accountId?: string } & Record<
  string,
  unknown
>;

/**
 * An Owlpin account sign-in (Owlpin Gateway OAuth): a short-lived access token (about an hour) plus a refresh
 * token. Only the Electron main process refreshes it (refresh tokens rotate, and replaying an old one revokes
 * the session); the eve server only reads it.
 */
export type OwlpinAuth = {
  access: string;
  refresh: string;
  /** When `access` expires, ms since epoch. */
  expires: number;
  user: { id: string; email: string };
};

/** Where the agent's model comes from: the Owlpin account or a signed-in subscription. */
export type ModelSource = SubscriptionId | "owlpin";

export type SubscriptionsFile = {
  active?: ModelSource;
  /** The model chosen per subscription. */
  model: Partial<Record<SubscriptionId, string>>;
  auth: Partial<Record<SubscriptionId, AuthRecord>>;
  owlpin?: OwlpinAuth;
};

let cache: { file: string; stamp: string; value: SubscriptionsFile } | undefined;

export function readSubscriptions(file = subscriptionsFile()): SubscriptionsFile {
  try {
    // Both processes rename a new file into place: inode + size + mtime identify a version.
    const st = statSync(file);
    const stamp = `${st.ino}:${st.size}:${st.mtimeMs}`;
    if (cache && cache.file === file && cache.stamp === stamp) return cache.value;
    const raw = JSON.parse(readFileSync(file, "utf8")) as Partial<SubscriptionsFile>;
    const value: SubscriptionsFile = { active: raw.active, model: raw.model ?? {}, auth: raw.auth ?? {} };
    if (isOwlpinAuth(raw.owlpin)) value.owlpin = raw.owlpin;
    cache = { file, stamp, value };
    return value;
  } catch {
    return { model: {}, auth: {} };
  }
}

/**
 * A usable Owlpin record; anything else in the file (hand-edited, or an older version's payload JWT sign-in)
 * is ignored, so those users simply sign in again.
 */
function isOwlpinAuth(v: unknown): v is OwlpinAuth {
  const o = v as Partial<OwlpinAuth> | undefined;
  return Boolean(
    o &&
      typeof o.access === "string" &&
      o.access &&
      typeof o.refresh === "string" &&
      o.refresh &&
      typeof o.expires === "number" &&
      o.user &&
      typeof o.user === "object",
  );
}

export function writeSubscriptions(value: SubscriptionsFile, file = subscriptionsFile()) {
  mkdirSync(path.dirname(file), { recursive: true });
  const tmp = `${file}.${process.pid}.${Date.now()}.tmp`;
  writeFileSync(tmp, JSON.stringify(value, null, 2), { mode: 0o600 });
  renameSync(tmp, file);
  cache = undefined;
}

/** Read-modify-write. Both processes write rarely (sign-in, model choice, token renewal). */
export function updateSubscriptions(fn: (s: SubscriptionsFile) => void, file = subscriptionsFile()) {
  cache = undefined; // read what is on disk now, not a cached copy
  const s = structuredClone(readSubscriptions(file));
  fn(s);
  writeSubscriptions(s, file);
}
