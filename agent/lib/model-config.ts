import { existsSync, mkdirSync, readFileSync, renameSync, statSync, writeFileSync } from "node:fs";
import path from "node:path";
import { presetById, type ProviderKind } from "./model-presets";
import { settingsFile } from "./paths";

/*
 * Effective configuration = env defaults < bundled defaults.json < user settings, merged per field.
 *
 * - User settings: written by the Settings dialog (settings.json in app state).
 * - Bundled defaults: `config/defaults.json` at build time, shipped as `<app>/defaults.json`
 *   (path passed as DOC_STUDIO_DEFAULTS by the Electron main process). Lets a distributor
 *   preset the endpoint/key/model for everyone. Keys in it are NOT secret: anyone with the
 *   app bundle can read them.
 * - Env defaults: DOC_STUDIO_PROVIDER / DOC_STUDIO_BASE_URL / DOC_STUDIO_API_KEY /
 *   DOC_STUDIO_MODEL / DOC_STUDIO_CONTEXT_WINDOW (handy for dev and CI).
 */
/**
 * Model settings live in a local JSON file (mode 0600) so both the Electron main
 * process (writes it from Settings) and the eve server (reads it before every model
 * call via defineDynamic) see the same configuration — in dev and production alike,
 * with no restart. API keys are stored here in plain text, readable only by the user.
 */

export type ProviderSettings = { apiKey?: string; baseURL?: string; model?: string; contextWindow?: number };
export type AppSettings = { activeProvider?: string; providers: Record<string, ProviderSettings> };

export type ResolvedModel = {
  providerId: string;
  label: string;
  kind: ProviderKind;
  baseURL?: string;
  apiKey?: string;
  model: string;
  contextWindow: number;
  source: "settings" | "environment";
};

const caches = new Map<string, { mtimeMs: number; value: AppSettings }>();

function readJsonSettings(file: string | undefined, strict = false): AppSettings {
  if (!file) return { providers: {} };
  try {
    const { mtimeMs } = statSync(file);
    const hit = caches.get(file);
    if (hit && hit.mtimeMs === mtimeMs) return hit.value;
    const raw = JSON.parse(readFileSync(file, "utf8")) as Partial<AppSettings>;
    const value: AppSettings = { activeProvider: raw.activeProvider, providers: raw.providers ?? {} };
    caches.set(file, { mtimeMs, value });
    return value;
  } catch (error) {
    if (strict && existsSync(file)) throw new Error(`预置配置文件格式错误（${file}）：${(error as Error).message}`);
    return { providers: {} };
  }
}

/** The user's own settings (what the Settings dialog edits). */
export function readSettings(file = settingsFile()): AppSettings {
  return readJsonSettings(file);
}

/** Location of the bundled defaults: DOC_STUDIO_DEFAULTS, else ./config/defaults.json (eve dev runs at the project root). */
export function defaultsFile(): string | undefined {
  if (process.env.DOC_STUDIO_DEFAULTS) return process.env.DOC_STUDIO_DEFAULTS;
  const dev = path.join(process.cwd(), "config", "defaults.json");
  return existsSync(dev) ? dev : undefined;
}

export function readDefaults(): AppSettings {
  return readJsonSettings(defaultsFile(), true);
}

export function envDefaults(): AppSettings {
  const id = process.env.DOC_STUDIO_PROVIDER;
  if (!id) return { providers: {} };
  const values: ProviderSettings = {
    baseURL: process.env.DOC_STUDIO_BASE_URL || undefined,
    apiKey: process.env.DOC_STUDIO_API_KEY || undefined,
    model: process.env.DOC_STUDIO_MODEL || undefined,
    contextWindow: Number(process.env.DOC_STUDIO_CONTEXT_WINDOW) || undefined,
  };
  return { activeProvider: id, providers: { [id]: values } };
}

/** Field-wise merge; later layers win, empty values never override. */
export function mergeSettings(...layers: AppSettings[]): AppSettings {
  const out: AppSettings = { providers: {} };
  for (const layer of layers) {
    if (layer.activeProvider) out.activeProvider = layer.activeProvider;
    for (const [id, values] of Object.entries(layer.providers)) {
      const cur = { ...out.providers[id] };
      for (const [k, v] of Object.entries(values) as [keyof ProviderSettings, unknown][]) {
        if (v !== undefined && v !== null && v !== "") (cur as Record<string, unknown>)[k] = v;
      }
      out.providers[id] = cur;
    }
  }
  return out;
}

/** What the agent actually uses: env defaults < bundled defaults < user settings. */
export function effectiveSettings(): AppSettings {
  return mergeSettings(envDefaults(), readDefaults(), readSettings());
}

export function writeSettings(value: AppSettings, file = settingsFile()) {
  mkdirSync(path.dirname(file), { recursive: true });
  const tmp = `${file}.${process.pid}.tmp`;
  writeFileSync(tmp, JSON.stringify(value, null, 2), { mode: 0o600 });
  renameSync(tmp, file);
  caches.delete(file);
}

export function normalizeBaseURL(url: string | undefined): string | undefined {
  const v = url?.trim().replace(/\/+$/, "");
  return v ? v : undefined;
}

/** Merge a provider's saved values over its preset and check it's usable. */
export function resolveProvider(providerId: string, values: ProviderSettings): ResolvedModel {
  const preset = presetById(providerId);
  if (!preset) throw new Error(`未知的模型提供商：${providerId}`);
  const baseURL = normalizeBaseURL(values.baseURL) ?? normalizeBaseURL(preset.baseURL);
  const model = values.model?.trim() || preset.defaultModel;
  if (preset.requiresBaseURL && !baseURL) throw new Error(`「${preset.label}」需要填写 Base URL。`);
  if (baseURL && !/^https?:\/\//.test(baseURL)) throw new Error(`Base URL 需以 http:// 或 https:// 开头：${baseURL}`);
  if (preset.needsKey && !values.apiKey?.trim()) throw new Error(`「${preset.label}」尚未填写 API Key。`);
  if (!model) throw new Error(`「${preset.label}」需要填写模型名称。`);
  return {
    providerId,
    label: preset.label,
    kind: preset.kind,
    baseURL,
    apiKey: values.apiKey?.trim() || undefined,
    model,
    contextWindow: values.contextWindow && values.contextWindow > 0 ? values.contextWindow : preset.contextWindow,
    source: "settings",
  };
}

/** The model the agent should use now: effective settings first, then ANTHROPIC_API_KEY from the environment. */
export function resolveActiveModel(settings = effectiveSettings()): ResolvedModel {
  if (settings.activeProvider) {
    return resolveProvider(settings.activeProvider, settings.providers[settings.activeProvider] ?? {});
  }
  if (process.env.ANTHROPIC_API_KEY) {
    const r = resolveProvider("anthropic", { apiKey: process.env.ANTHROPIC_API_KEY, model: process.env.DOC_STUDIO_MODEL });
    return { ...r, source: "environment" };
  }
  throw new Error("尚未配置模型：请在 Doc Studio 左下角「设置」中选择模型提供商并填写 API Key。");
}

/** Build an AI SDK language model for a resolved configuration. */
export async function createLanguageModel(r: ResolvedModel) {
  switch (r.kind) {
    case "anthropic": {
      const { createAnthropic } = await import("@ai-sdk/anthropic");
      return createAnthropic({ apiKey: r.apiKey, baseURL: r.baseURL })(r.model);
    }
    case "openai": {
      const { createOpenAI } = await import("@ai-sdk/openai");
      return createOpenAI({ apiKey: r.apiKey, baseURL: r.baseURL })(r.model);
    }
    case "google": {
      const { createGoogleGenerativeAI } = await import("@ai-sdk/google");
      return createGoogleGenerativeAI({ apiKey: r.apiKey, baseURL: r.baseURL })(r.model);
    }
    case "openai-compatible": {
      const { createOpenAICompatible } = await import("@ai-sdk/openai-compatible");
      return createOpenAICompatible({
        name: r.providerId,
        baseURL: r.baseURL!,
        apiKey: r.apiKey,
        includeUsage: true,
      })(r.model);
    }
  }
}
