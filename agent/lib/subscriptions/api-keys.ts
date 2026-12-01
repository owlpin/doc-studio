import { readFileSync } from "node:fs";
import path from "node:path";
import { appStateDir } from "../paths";
import type { ApiProfile } from "./store";

/**
 * API keys reach the agent from the Electron main process, which keeps them encrypted with the OS keychain
 * (electron/api-keys.ts) and serves them on a loopback-only endpoint guarded by a per-launch token:
 * - production: `eve start` is spawned with DOC_STUDIO_KEY_BROKER / DOC_STUDIO_KEY_TOKEN;
 * - `npm run dev`: Vite starts `eve dev` before Electron, so the main process writes them to
 *   <app state>/key-broker.dev.json (0600) instead.
 * The main process itself (testing a connection) installs a resolver that decrypts directly.
 */

export type ApiKeyResolver = (profile: ApiProfile) => Promise<string>;

let resolver: ApiKeyResolver | undefined;
export function setApiKeyResolver(fn: ApiKeyResolver | undefined) {
  resolver = fn;
  cache.clear();
}

export const KEY_BROKER_DEV_FILE = "key-broker.dev.json";
export const devBrokerFile = () => path.join(appStateDir(), KEY_BROKER_DEV_FILE);

type Broker = { url: string; token: string };

function broker(): Broker | undefined {
  const url = process.env.DOC_STUDIO_KEY_BROKER;
  const token = process.env.DOC_STUDIO_KEY_TOKEN;
  if (url && token) return { url, token };
  try {
    const b = JSON.parse(readFileSync(devBrokerFile(), "utf8")) as Partial<Broker>;
    if (typeof b.url === "string" && typeof b.token === "string" && /^http:\/\/127\.0\.0\.1:\d+$/.test(b.url)) {
      return { url: b.url, token: b.token };
    }
  } catch {
    // no desktop app running (evals, plain `eve dev`)
  }
  return undefined;
}

/** Keys fetched this run, by profile id; a new keyVersion fetches again. */
const cache = new Map<string, { version: number; key: string }>();

export async function apiKeyFor(profile: ApiProfile): Promise<string> {
  const hit = cache.get(profile.id);
  if (hit && hit.version === profile.keyVersion) return hit.key;
  const key = resolver ? await resolver(profile) : await fetchKey(profile.id);
  if (!key) throw new Error(`「${profile.name}」没有保存 API Key，请在设置中重新填写。`);
  cache.set(profile.id, { version: profile.keyVersion, key });
  return key;
}

async function fetchKey(id: string): Promise<string> {
  const b = broker();
  if (!b) throw new Error("无法读取 API Key：请在 Doc Studio 桌面应用中使用。");
  let res: Response;
  try {
    res = await fetch(`${b.url}/key/${encodeURIComponent(id)}`, {
      headers: { authorization: `Bearer ${b.token}` },
      signal: AbortSignal.timeout(10_000),
    });
  } catch {
    throw new Error("无法读取 API Key：Doc Studio 应用没有响应，请重启应用后再试。");
  }
  if (res.status === 404) throw new Error("没有找到这个 API 配置的 Key，请在设置中重新填写。");
  if (!res.ok) throw new Error(`无法读取 API Key（HTTP ${res.status}），请重启应用后再试。`);
  const body = (await res.json()) as { key?: unknown };
  if (typeof body.key !== "string" || !body.key) throw new Error("API Key 为空，请在设置中重新填写。");
  return body.key;
}
