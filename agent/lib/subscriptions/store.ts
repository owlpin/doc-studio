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

export type SubscriptionsFile = {
  active?: SubscriptionId;
  /** The model chosen per subscription. */
  model: Partial<Record<SubscriptionId, string>>;
  auth: Partial<Record<SubscriptionId, AuthRecord>>;
};

let cache: { file: string; mtimeMs: number; value: SubscriptionsFile } | undefined;

export function readSubscriptions(file = subscriptionsFile()): SubscriptionsFile {
  try {
    const { mtimeMs } = statSync(file);
    if (cache && cache.file === file && cache.mtimeMs === mtimeMs) return cache.value;
    const raw = JSON.parse(readFileSync(file, "utf8")) as Partial<SubscriptionsFile>;
    const value: SubscriptionsFile = { active: raw.active, model: raw.model ?? {}, auth: raw.auth ?? {} };
    cache = { file, mtimeMs, value };
    return value;
  } catch {
    return { model: {}, auth: {} };
  }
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
  const s = structuredClone(readSubscriptions(file));
  fn(s);
  writeSubscriptions(s, file);
}
