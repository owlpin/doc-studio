import { app, safeStorage } from "electron";
import { readFileSync } from "node:fs";
import { mkdir, writeFile } from "node:fs/promises";
import path from "node:path";

type Stored = { model?: string; apiKeyEnc?: string };

const file = () => path.join(app.getPath("userData"), "settings.json");

export function readSettings(): Stored {
  try {
    return JSON.parse(readFileSync(file(), "utf8")) as Stored;
  } catch {
    return {};
  }
}

export async function writeSettings(patch: { apiKey?: string | null; model?: string }): Promise<void> {
  const cur = readSettings();
  if (patch.model !== undefined) cur.model = patch.model.trim() || undefined;
  if (patch.apiKey === null || patch.apiKey === "") delete cur.apiKeyEnc;
  else if (patch.apiKey !== undefined) {
    if (!safeStorage.isEncryptionAvailable()) throw new Error("系统密钥链不可用，无法安全保存 API Key");
    cur.apiKeyEnc = safeStorage.encryptString(patch.apiKey.trim()).toString("base64");
  }
  await mkdir(path.dirname(file()), { recursive: true });
  await writeFile(file(), JSON.stringify(cur, null, 2), { mode: 0o600 });
}

export function storedApiKey(): string | undefined {
  const enc = readSettings().apiKeyEnc;
  if (!enc) return undefined;
  try {
    return safeStorage.decryptString(Buffer.from(enc, "base64"));
  } catch {
    return undefined;
  }
}

/** Environment for the eve server: settings take precedence over the inherited environment. */
export function eveEnv(workspace: string): Record<string, string> {
  const env: Record<string, string> = { DOC_STUDIO_WORKSPACE: workspace };
  const key = storedApiKey() ?? process.env.ANTHROPIC_API_KEY;
  if (key) env.ANTHROPIC_API_KEY = key;
  const model = readSettings().model ?? process.env.DOC_STUDIO_MODEL;
  if (model) env.DOC_STUDIO_MODEL = model;
  return env;
}
