import { app, safeStorage } from "electron";
import { randomBytes } from "node:crypto";
import { mkdirSync, readFileSync, renameSync, rmSync, unlinkSync, writeFileSync } from "node:fs";
import { createServer } from "node:http";
import path from "node:path";
import { appStateDir } from "../agent/lib/paths";
import { devBrokerFile, setApiKeyResolver } from "../agent/lib/subscriptions/api-keys";
import { readSubscriptions } from "../agent/lib/subscriptions/store";
import { brokerResponse } from "./key-broker";

/**
 * API keys of the official APIs the user added, encrypted with the OS keychain (macOS Keychain / Windows DPAPI via
 * Electron safeStorage) in <app state>/api-keys.json. Only this process can decrypt them; the agent gets a key
 * from the loopback broker below when it builds a model.
 */

const keysFile = () => path.join(appStateDir(), "api-keys.json");

/**
 * The stored keys. `strict` (before writing them back): only a missing or unparsable file counts as
 * none; a file that can't be read right now (locked by antivirus or indexing on Windows…) throws,
 * so saving one key never wipes the others.
 */
function readAll(strict = false): Record<string, string> {
  let text: string;
  try {
    text = readFileSync(keysFile(), "utf8");
  } catch (e) {
    if (!strict || (e as NodeJS.ErrnoException).code === "ENOENT") return {};
    throw new Error(`读取已保存的 API Key 失败（${(e as NodeJS.ErrnoException).code ?? (e as Error).message}），请稍后重试。`);
  }
  try {
    const raw = JSON.parse(text) as unknown;
    return raw && typeof raw === "object" ? (raw as Record<string, string>) : {};
  } catch {
    return {};
  }
}

function writeAll(value: Record<string, string>) {
  const file = keysFile();
  mkdirSync(path.dirname(file), { recursive: true });
  const tmp = `${file}.${process.pid}.${Date.now()}.tmp`;
  try {
    writeFileSync(tmp, JSON.stringify(value, null, 2), { mode: 0o600 });
    renameSync(tmp, file);
  } catch (e) {
    rmSync(tmp, { force: true });
    throw e;
  }
}

export function saveKey(id: string, key: string) {
  if (!safeStorage.isEncryptionAvailable()) throw new Error("系统钥匙串不可用，无法安全保存 API Key。");
  writeAll({ ...readAll(true), [id]: safeStorage.encryptString(key).toString("base64") });
}

export function removeKey(id: string) {
  const all = readAll(true);
  if (!(id in all)) return;
  delete all[id];
  writeAll(all);
}

export function readKey(id: string): string | undefined {
  const enc = readAll()[id];
  if (!enc) return undefined;
  try {
    return safeStorage.decryptString(Buffer.from(enc, "base64"));
  } catch {
    return undefined;
  }
}

// In this process (testing a connection, listing models), decrypt directly.
setApiKeyResolver(async (profile) => {
  const key = readKey(profile.id);
  if (!key) throw new Error(`「${profile.name}」没有保存 API Key，请重新填写。`);
  return key;
});

/** A key for the agent: only for profiles still configured. */
const lookup = (id: string) => ((readSubscriptions().apis ?? []).some((a) => a.id === id) ? readKey(id) : undefined);

let broker: Promise<{ url: string; token: string }> | undefined;

/**
 * Start (once) the loopback endpoint the agent fetches keys from. Its address and per-launch token go to the eve
 * server in its environment; unpackaged, `eve dev` was started by Vite, so they are also written to a 0600 file
 * it reads (removed on quit).
 */
export function startKeyBroker(): Promise<{ url: string; token: string }> {
  broker ??= new Promise((resolve, reject) => {
    const token = randomBytes(32).toString("hex");
    const server = createServer((req, res) => {
      const { status, body } = brokerResponse({ method: req.method, url: req.url, authorization: req.headers.authorization }, token, lookup);
      res.writeHead(status, { "content-type": "application/json", "cache-control": "no-store" });
      res.end(JSON.stringify(body));
    });
    server.on("error", reject);
    server.listen(0, "127.0.0.1", () => {
      const address = server.address();
      if (!address || typeof address === "string") return reject(new Error("key broker has no port"));
      const url = `http://127.0.0.1:${address.port}`;
      if (!app.isPackaged) {
        const file = devBrokerFile();
        mkdirSync(path.dirname(file), { recursive: true });
        rmSync(file, { force: true }); // created anew, so it gets mode 0600
        writeFileSync(file, JSON.stringify({ url, token }), { mode: 0o600 });
        app.on("will-quit", () => {
          try {
            unlinkSync(file);
          } catch {
            // already gone
          }
        });
      }
      server.unref();
      resolve({ url, token });
    });
  });
  return broker;
}
