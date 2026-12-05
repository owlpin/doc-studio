import { mkdirSync, readFileSync, renameSync, rmdirSync, statSync, unlinkSync, writeFileSync } from "node:fs";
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

/** A vendor's official API used with the user's own API key (all speak the OpenAI Chat Completions protocol). */
export type ApiProvider = "deepseek" | "qwen" | "kimi" | "zhipu" | "doubao" | "custom";

/**
 * An official API the user added with an API key. The key itself is NOT here: the Electron main process keeps it
 * encrypted with the OS keychain (electron/api-keys.ts) and hands it to the agent on request.
 */
export type ApiProfile = {
  /** `api_<random>`; the model source is `api:<id>`. */
  id: string;
  provider: ApiProvider;
  name: string;
  baseURL: string;
  model?: string;
  contextWindow?: number;
  /** The key's first and last characters, for display (`sk-…a1b2`). */
  keyHint: string;
  /** Bumped whenever the key changes, so the agent drops the key it cached. */
  keyVersion: number;
};

export type ApiSource = `api:${string}`;

/** Where the agent's model comes from: the Owlpin account, a signed-in subscription, or an API key. */
export type ModelSource = SubscriptionId | "owlpin" | ApiSource;

export const API_PROVIDERS: readonly ApiProvider[] = ["deepseek", "qwen", "kimi", "zhipu", "doubao", "custom"];
export const API_ID_PATTERN = /^api_[a-z0-9]{6,32}$/;

export const apiSource = (id: string): ApiSource => `api:${id}`;
/** The profile id of an `api:<id>` source, else undefined. */
export const apiIdOf = (source: string | undefined): string | undefined =>
  source?.startsWith("api:") ? source.slice(4) : undefined;

export type SubscriptionsFile = {
  active?: ModelSource;
  /** The model chosen per subscription. */
  model: Partial<Record<SubscriptionId, string>>;
  auth: Partial<Record<SubscriptionId, AuthRecord>>;
  owlpin?: OwlpinAuth;
  /** Official APIs added with an API key (no keys here). */
  apis?: ApiProfile[];
};

let cache: { file: string; stamp: string; value: SubscriptionsFile } | undefined;
/** The last version read successfully, for readers while the file can't be read. */
let lastGood: { file: string; value: SubscriptionsFile } | undefined;

/**
 * The file as it is on disk. A missing file is an empty one; any other failure (the file locked by an antivirus
 * scan or another process on Windows, too many open files, half-written JSON) throws: treating it as empty and
 * writing that back would sign every account out.
 */
export function loadSubscriptions(file = subscriptionsFile()): SubscriptionsFile {
  let st: ReturnType<typeof statSync>;
  try {
    // Both processes rename a new file into place: inode + size + mtime identify a version.
    st = statSync(file);
  } catch (e) {
    if ((e as NodeJS.ErrnoException).code === "ENOENT") return { model: {}, auth: {} };
    throw e;
  }
  const stamp = `${st.ino}:${st.size}:${st.mtimeMs}`;
  if (cache && cache.file === file && cache.stamp === stamp) return cache.value;
  let text: string;
  try {
    text = readFileSync(file, "utf8");
  } catch (e) {
    // Renamed away between the stat and the read.
    if ((e as NodeJS.ErrnoException).code === "ENOENT") return { model: {}, auth: {} };
    throw e;
  }
  const raw = JSON.parse(text) as Partial<SubscriptionsFile> | null;
  if (!raw || typeof raw !== "object") throw new Error("订阅登录文件格式不正确");
  const value: SubscriptionsFile = {
    active: raw.active,
    model: raw.model ?? {},
    auth: raw.auth ?? {},
  };
  if (Array.isArray(raw.apis)) value.apis = raw.apis.filter(isApiProfile);
  if (isOwlpinAuth(raw.owlpin)) value.owlpin = raw.owlpin;
  cache = { file, stamp, value };
  lastGood = { file, value };
  return value;
}

/**
 * For reading only: when the file can't be read right now, the last version read (or nothing). Never write
 * what this returns back; updateSubscriptions reads with loadSubscriptions.
 */
export function readSubscriptions(file = subscriptionsFile()): SubscriptionsFile {
  try {
    return loadSubscriptions(file);
  } catch {
    if (lastGood && lastGood.file === file) return lastGood.value;
    return { model: {}, auth: {} };
  }
}

/**
 * A usable Owlpin record; anything else in the file (hand-edited) is ignored, so the user signs in again.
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

/** A well-formed API profile; anything else (hand-edited, from a newer version) is dropped. */
function isApiProfile(v: unknown): v is ApiProfile {
  const o = v as Partial<ApiProfile> | undefined;
  return Boolean(
    o &&
      typeof o.id === "string" &&
      API_ID_PATTERN.test(o.id) &&
      API_PROVIDERS.includes(o.provider as ApiProvider) &&
      typeof o.name === "string" &&
      typeof o.baseURL === "string" &&
      /^https?:\/\//.test(o.baseURL) &&
      (o.model === undefined || typeof o.model === "string") &&
      (o.contextWindow === undefined || (typeof o.contextWindow === "number" && o.contextWindow > 0)) &&
      typeof o.keyHint === "string" &&
      typeof o.keyVersion === "number",
  );
}

export function writeSubscriptions(value: SubscriptionsFile, file = subscriptionsFile()) {
  mkdirSync(path.dirname(file), { recursive: true });
  const tmp = `${file}.${process.pid}.${Date.now()}.tmp`;
  try {
    writeFileSync(tmp, JSON.stringify(value, null, 2), { mode: 0o600 });
    renameSync(tmp, file);
  } catch (e) {
    try {
      unlinkSync(tmp);
    } catch {
      // never written
    }
    throw e;
  }
  cache = undefined;
  lastGood = { file, value: structuredClone(value) };
}

/** A lock older than this was left by a process that died holding it. */
const STALE_LOCK_MS = 10_000;
const LOCK_WAIT_MS = 5_000;

/**
 * Run `fn` holding `<file>.lock` (a directory: mkdir is atomic on every platform). The two processes each
 * read-modify-write the file: without the lock one can write back what it read before the other's write,
 * putting back an Owlpin refresh token that was already spent (and the next refresh revokes the session).
 */
function withLock<T>(file: string, fn: () => T): T {
  mkdirSync(path.dirname(file), { recursive: true });
  const lock = `${file}.lock`;
  const deadline = Date.now() + LOCK_WAIT_MS;
  for (;;) {
    try {
      mkdirSync(lock);
      break;
    } catch (e) {
      if ((e as NodeJS.ErrnoException).code !== "EEXIST") throw e;
    }
    try {
      if (Date.now() - statSync(lock).mtimeMs > STALE_LOCK_MS) {
        rmdirSync(lock);
        continue;
      }
    } catch {
      continue; // released meanwhile
    }
    if (Date.now() > deadline) throw new Error("订阅登录文件正被占用，请稍后再试");
    Atomics.wait(new Int32Array(new SharedArrayBuffer(4)), 0, 0, 15); // held only for a read and a write
  }
  try {
    return fn();
  } finally {
    try {
      rmdirSync(lock);
    } catch {
      // taken away as stale
    }
  }
}

/**
 * Read-modify-write, under a lock both processes take. Both write rarely (sign-in, model choice, token
 * renewal). Throws (and writes nothing) when the file can't be read; writes nothing when `fn` changed nothing.
 */
export function updateSubscriptions(fn: (s: SubscriptionsFile) => void, file = subscriptionsFile()) {
  withLock(file, () => {
    cache = undefined; // read what is on disk now, not a cached copy
    const s = structuredClone(loadSubscriptions(file));
    const before = JSON.stringify(s);
    fn(s);
    if (JSON.stringify(s) === before) return;
    writeSubscriptions(s, file);
  });
}
