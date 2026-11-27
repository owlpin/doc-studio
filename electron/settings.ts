import {
  createLanguageModel,
  defaultsFile,

  envDefaults,
  mergeSettings,
  readDefaults,
  readSettings,
  resolveActiveModel,
  resolveProvider,
  writeSettings,
  type ProviderSettings,
} from "../agent/lib/model-config";
import { presetById } from "../agent/lib/model-presets";
import { settingsFile } from "../agent/lib/paths";
import type { ProviderPatch, ProviderView, SettingsView } from "./bridge-types";

function maskKey(key: string): string {
  return key.length <= 8 ? "••••" : `${key.slice(0, 4)}…${key.slice(-4)}`;
}

/** Apply a dialog patch to the user's own values for one provider. */
function applyPatch(saved: ProviderSettings, patch: ProviderPatch): ProviderSettings {
  const next: ProviderSettings = { ...saved };
  if (patch.apiKey === null) delete next.apiKey;
  else if (patch.apiKey !== undefined && patch.apiKey.trim()) next.apiKey = patch.apiKey.trim();
  if (patch.baseURL !== undefined) next.baseURL = patch.baseURL.trim() || undefined;
  if (patch.model !== undefined) next.model = patch.model.trim() || undefined;
  if (patch.contextWindow !== undefined) next.contextWindow = patch.contextWindow || undefined;
  return next;
}

/** Preset layers (env + bundled defaults) for one provider. Never sent to the renderer with keys. */
function presetValues(id: string): ProviderSettings {
  return mergeSettings(envDefaults(), readDefaults()).providers[id] ?? {};
}

export function settingsView(opts: { isDev: boolean; workspace: string }): SettingsView {
  const user = readSettings();
  const presetLayer = mergeSettings(envDefaults(), readDefaults());
  const ids = new Set([...Object.keys(user.providers), ...Object.keys(presetLayer.providers)]);
  const providers: Record<string, ProviderView> = {};
  for (const id of ids) {
    const mine = user.providers[id] ?? {};
    const preset = presetLayer.providers[id] ?? {};
    providers[id] = {
      hasKey: Boolean(mine.apiKey || preset.apiKey),
      keySource: mine.apiKey ? "user" : preset.apiKey ? "preset" : undefined,
      keyPreview: mine.apiKey ? maskKey(mine.apiKey) : undefined,
      baseURL: mine.baseURL,
      model: mine.model,
      contextWindow: mine.contextWindow,
      preset: { baseURL: preset.baseURL, model: preset.model, contextWindow: preset.contextWindow },
    };
  }

  let activeSummary: string | undefined;
  let activeError: string | undefined;
  try {
    const r = resolveActiveModel();
    const fromPreset = !user.activeProvider && Boolean(presetLayer.activeProvider);
    activeSummary = `${r.label} · ${r.model}${
      r.source === "environment" ? "（来自环境变量 ANTHROPIC_API_KEY）" : fromPreset ? "（预置配置）" : ""
    }`;
  } catch (e) {
    activeError = (e as Error).message;
  }
  return {
    activeProvider: user.activeProvider ?? presetLayer.activeProvider,
    presetProvider: presetLayer.activeProvider,
    providers,
    envFallback: Boolean(process.env.ANTHROPIC_API_KEY),
    activeSummary,
    activeError,
    isDev: opts.isDev,
    workspace: opts.workspace,
    settingsPath: settingsFile(),
    defaultsPath: defaultsFile(),
  };
}

/** Save the user's values for one provider; optionally make it active (validated with presets applied). */
export function saveProvider(id: string, patch: ProviderPatch, activate: boolean) {
  if (!presetById(id)) throw new Error(`未知的模型提供商：${id}`);
  const user = readSettings();
  const mine = applyPatch(user.providers[id] ?? {}, patch);
  if (activate) resolveProvider(id, mergeSettings({ providers: { [id]: presetValues(id) } }, { providers: { [id]: mine } }).providers[id]!);
  writeSettings({ activeProvider: activate ? id : user.activeProvider, providers: { ...user.providers, [id]: mine } });
}

/** Restore the bundled defaults: forget the user's choice of provider and their values for it. */
export function resetToPreset() {
  writeSettings({ providers: {} });
}

/** Send a tiny request with the same model factory the agent uses (presets + saved + unsaved edits). */
export async function testProvider(id: string, patch: ProviderPatch): Promise<{ ok: boolean; message: string; ms?: number }> {
  const started = Date.now();
  try {
    const mine = applyPatch(readSettings().providers[id] ?? {}, patch);
    const values = mergeSettings({ providers: { [id]: presetValues(id) } }, { providers: { [id]: mine } }).providers[id]!;
    const resolved = resolveProvider(id, values);
    const model = await createLanguageModel(resolved);
    // Loaded on use: only "测试连接" needs the AI SDK in the main process, not every launch.
    const { generateText } = await import("ai");
    const res = await generateText({
      model,
      prompt: "Reply with the single word: ok",
      maxOutputTokens: 16,
      abortSignal: AbortSignal.timeout(30_000),
    });
    const ms = Date.now() - started;
    return { ok: true, ms, message: `连接成功（${resolved.model}，${ms} ms）：${res.text.trim().slice(0, 40) || "(空回复)"}` };
  } catch (e) {
    return { ok: false, message: describeError(e) };
  }
}

function describeError(e: unknown): string {
  const err = e as { message?: string; statusCode?: number; responseBody?: string };
  const parts = [err.statusCode ? `HTTP ${err.statusCode}` : "", err.message ?? String(e)];
  if (err.responseBody) parts.push(err.responseBody.slice(0, 300));
  return parts.filter(Boolean).join("：");
}

