import type { LanguageModelV4, LanguageModelV4Content, LanguageModelV4GenerateResult, LanguageModelV4StreamPart } from "@ai-sdk/provider";
import type { AuthorizeResult, ModelEntry, PluginAuth, PluginHooks, UsageResult } from "./plugins.mjs";
import { createOwlpinModel, OWLPIN_LABEL, OWLPIN_MODEL, owlpinExpired } from "../owlpin";
import {
  apiIdOf,
  apiSource,
  readSubscriptions,
  updateSubscriptions,
  type ApiProfile,
  type ApiProvider,
  type AuthRecord,
  type ModelSource,
  type SubscriptionId,
} from "./store";
import { timedFetch } from "../timed-fetch";
import { apiKeyFor } from "./api-keys";
import { apiProviderInfo, redactKey } from "./api-providers";

/**
 * A minimal host for the magpie community's OpenCode provider plugins (see plugins.mjs).
 * The plugins do the vendor-specific work — browser sign-in, token renewal, request
 * signing and protocol translation — behind an OpenAI Chat Completions `fetch`; this
 * host stores their sign-ins and turns that `fetch` into an AI SDK model.
 */

export type SubscriptionInfo = { id: SubscriptionId; label: string; homepage: string; risk: string };

export const SUBSCRIPTIONS: SubscriptionInfo[] = [
  {
    id: "workbuddy",
    label: "WorkBuddy",
    homepage: "https://www.workbuddy.cn",
    risk: "通过非官方客户端使用 WorkBuddy 订阅，可能违反其服务条款，账号存在被限制的风险。",
  },
  {
    id: "qwenwork",
    label: "千问办公",
    homepage: "https://www.qwenwork.cn",
    risk: "通过非官方客户端使用千问办公（QwenWork）订阅，可能违反其服务条款，账号存在被限制的风险。",
  },
];

export const subscriptionById = (id: string) => SUBSCRIPTIONS.find((s) => s.id === id);

export type ModelOption = { id: string; name: string; context?: number; free?: boolean; rate?: number };

const DEFAULT_CONTEXT = 128_000;

// ---- plugins ---------------------------------------------------------------

const hooks = new Map<SubscriptionId, Promise<PluginHooks>>();

function hooksFor(id: SubscriptionId): Promise<PluginHooks> {
  let h = hooks.get(id);
  if (!h) {
    h = (async () => {
      // Loaded on use: the plugins are large, and only the active one is needed.
      const mod = await import("./plugins.mjs");
      const plugin = id === "workbuddy" ? mod.WorkBuddyAuthPlugin : mod.QwenWorkAuthPlugin;
      return plugin({
        client: {
          auth: {
            // A plugin saves a renewed sign-in here (its own id is the subscription id).
            async set({ body }) {
              updateSubscriptions((s) => {
                // Signed out (in Settings) while the renewal was in flight: don't bring it back.
                if (!s.auth[id]) return;
                s.auth[id] = { ...(body as AuthRecord), type: "oauth" };
              });
            },
          },
        },
      });
    })();
    hooks.set(id, h);
    h.catch(() => hooks.delete(id));
  }
  return h;
}

/** The stored sign-in, read fresh each time: the other process may have renewed it. */
export function authOf(id: SubscriptionId): AuthRecord | undefined {
  return readSubscriptions().auth[id];
}

const getAuthFor = (id: SubscriptionId) => async () => authOf(id) as PluginAuth | undefined;

/** The provider config the plugin declares: its chat endpoint and the models it ships. */
async function providerConfig(id: SubscriptionId) {
  const h = await hooksFor(id);
  const cfg: { provider: Record<string, { api?: string; models?: Record<string, ModelEntry> }> } = { provider: {} };
  await h.config?.(cfg);
  return cfg.provider[id] ?? {};
}

// ---- sign-in -----------------------------------------------------------------

/**
 * Starts the plugin's browser sign-in. `url` is the page to open; `done` settles when the
 * user has approved it there (the plugin polls) and the sign-in has been saved.
 */
export async function startSignIn(id: SubscriptionId): Promise<{ url: string; done: Promise<void> }> {
  const h = await hooksFor(id);
  const method = h.auth.methods.find((m) => m.type === "oauth" && !m.prompts?.length);
  if (!method) throw new Error(`${subscriptionById(id)?.label ?? id} 没有可用的浏览器登录方式`);
  const r: AuthorizeResult = await method.authorize();
  const done = (async () => {
    const got = await r.callback();
    if (got.type !== "success") throw new Error((got as { error?: string }).error || "登录失败");
    const { type: _type, ...rest } = got;
    updateSubscriptions((s) => {
      s.auth[id] = { ...rest, type: "oauth" } as AuthRecord;
      // Take over when nothing usable is chosen (none, or an Owlpin sign-in that is gone or lapsed).
      if (!s.active || (s.active === "owlpin" && (!s.owlpin || owlpinExpired(s.owlpin)))) s.active = id;
    });
    loaders.delete(id);
    modelLists.delete(id);
  })();
  return { url: r.url, done };
}

export function signOut(id: SubscriptionId) {
  updateSubscriptions((s) => {
    delete s.auth[id];
    if (s.active === id) s.active = undefined;
  });
  loaders.delete(id);
  modelLists.delete(id);
}

/** A short name for the signed-in account. */
export function accountName(a: AuthRecord | undefined): string | undefined {
  if (!a) return undefined;
  for (const k of ["accountId", "cardName", "email", "name", "uid"]) {
    const v = a[k];
    if (typeof v === "string" && v.trim()) return v.trim();
  }
  return undefined;
}

// ---- models -----------------------------------------------------------------

const modelLists = new Map<SubscriptionId, { at: number; list: ModelOption[] }>();
const LIST_TTL = 10 * 60 * 1000;

function toOptions(models: Record<string, ModelEntry> | undefined): ModelOption[] {
  return Object.entries(models ?? {}).map(([key, m]) => ({
    id: key,
    name: m.name || key,
    context: m.limit?.context || undefined,
    free: m.free || undefined,
    rate: typeof m.rate === "number" && m.rate > 0 ? m.rate : undefined,
  }));
}

/** The account's own model list when signed in, else the list the plugin ships. */
export async function listModels(id: SubscriptionId, opts: { fresh?: boolean } = {}): Promise<ModelOption[]> {
  const hit = modelLists.get(id);
  if (hit && !opts.fresh && Date.now() - hit.at < LIST_TTL) return hit.list;
  const h = await hooksFor(id);
  const base = await providerConfig(id);
  const auth = authOf(id) as PluginAuth | undefined;
  let models = base.models;
  if (auth && h.provider?.models) {
    try {
      models = await h.provider.models({ id, models: base.models ?? {} }, { auth });
    } catch {
      // keep the shipped list
    }
  }
  const list = toOptions(models);
  if (auth) modelLists.set(id, { at: Date.now(), list });
  return list;
}

/** Context window for a model, from the cached list when there is one. */
function contextOf(id: SubscriptionId, model: string): number {
  return modelLists.get(id)?.list.find((m) => m.id === model)?.context || DEFAULT_CONTEXT;
}

// ---- language model -----------------------------------------------------------

const loaders = new Map<SubscriptionId, Promise<{ baseURL: string; fetch: typeof fetch }>>();

function loaderFor(id: SubscriptionId) {
  let l = loaders.get(id);
  if (!l) {
    l = (async () => {
      const h = await hooksFor(id);
      const got = await h.auth.loader(getAuthFor(id));
      if (!got.fetch) throw new Error(`${subscriptionById(id)?.label ?? id} 尚未登录`);
      const baseURL = got.baseURL || (await providerConfig(id)).api;
      if (!baseURL) throw new Error(`${subscriptionById(id)?.label ?? id} 插件没有给出接口地址`);
      return { baseURL, fetch: got.fetch };
    })();
    loaders.set(id, l);
    l.catch(() => loaders.delete(id));
  }
  return l;
}

/** An AI SDK model that talks to the subscription through its plugin. */
export async function createSubscriptionModel(id: SubscriptionId, model: string): Promise<LanguageModelV4> {
  if (!authOf(id)) throw new Error(`尚未登录「${subscriptionById(id)?.label ?? id}」，请在设置中登录。`);
  const { baseURL, fetch } = await loaderFor(id);
  const { createOpenAICompatible } = await import("@ai-sdk/openai-compatible");
  // The provider name is the subscription's, so eve never attaches a vendor's native tools to it.
  const m = createOpenAICompatible({ name: id, baseURL, apiKey: "subscription", fetch: timedFetch(fetch), includeUsage: true })(model);
  return streamOnly(m as LanguageModelV4);
}

/**
 * WorkBuddy refuses non-streamed chats; some callers (compaction, a connection test)
 * generate without streaming. Serve doGenerate from doStream for both subscriptions.
 */
export function streamOnly(model: LanguageModelV4): LanguageModelV4 {
  return {
    specificationVersion: model.specificationVersion,
    provider: model.provider,
    modelId: model.modelId,
    get supportedUrls() {
      return model.supportedUrls;
    },
    doStream: (options) => model.doStream(options),
    async doGenerate(options) {
      const { stream, request, response } = await model.doStream(options);
      return collect(stream, request, response);
    },
  };
}

export async function collect(
  stream: ReadableStream<LanguageModelV4StreamPart>,
  request?: LanguageModelV4GenerateResult["request"],
  response?: { headers?: Record<string, string> },
): Promise<LanguageModelV4GenerateResult> {
  const content: LanguageModelV4Content[] = [];
  const open = new Map<string, { type: "text" | "reasoning"; text: string }>();
  let finish: Extract<LanguageModelV4StreamPart, { type: "finish" }> | undefined;
  let meta: Partial<NonNullable<LanguageModelV4GenerateResult["response"]>> = {};
  const warnings: NonNullable<LanguageModelV4GenerateResult["warnings"]> = [];
  const reader = stream.getReader();
  for (;;) {
    const { done, value: part } = await reader.read();
    if (done) break;
    switch (part.type) {
      case "text-start":
      case "reasoning-start": {
        const type = part.type === "text-start" ? "text" : "reasoning";
        const c = { type, text: "", ...(part.providerMetadata ? { providerMetadata: part.providerMetadata } : {}) } as {
          type: "text" | "reasoning";
          text: string;
        };
        open.set(`${type}:${part.id}`, c);
        content.push(c as LanguageModelV4Content);
        break;
      }
      case "text-delta":
      case "reasoning-delta": {
        const type = part.type === "text-delta" ? "text" : "reasoning";
        let c = open.get(`${type}:${part.id}`);
        if (!c) {
          c = { type, text: "" };
          open.set(`${type}:${part.id}`, c);
          content.push(c as LanguageModelV4Content);
        }
        c.text += part.delta;
        break;
      }
      case "text-end":
      case "reasoning-end":
      case "tool-input-start":
      case "tool-input-delta":
      case "tool-input-end":
      case "raw":
      case "ping":
        break;
      case "stream-start":
        warnings.push(...part.warnings);
        break;
      case "response-metadata": {
        const { type: _t, ...rest } = part;
        meta = { ...meta, ...rest };
        break;
      }
      case "finish":
        finish = part;
        break;
      case "error":
        throw part.error;
      default:
        // tool calls and results, files, sources, custom content: kept as they came
        content.push(part as LanguageModelV4Content);
    }
  }
  return {
    content,
    finishReason: finish?.finishReason ?? { unified: "other", raw: undefined },
    usage: finish?.usage ?? {
      inputTokens: { total: undefined, noCache: undefined, cacheRead: undefined, cacheWrite: undefined },
      outputTokens: { total: undefined, text: undefined, reasoning: undefined },
    },
    providerMetadata: finish?.providerMetadata,
    request,
    response: { ...meta, headers: response?.headers },
    warnings,
  } as LanguageModelV4GenerateResult;
}

// ---- active selection -----------------------------------------------------------

export type ActiveModel = { id: ModelSource; label: string; model: string; contextWindow: number };

const NO_MODEL =
  "尚未配置模型：请在 Doc Studio「设置」中添加官方 API Key（推荐），或登录 Owlpin Gateway 测试账号。";
const OWLPIN_EXPIRED = "Owlpin Gateway 账号登录已过期，请在「设置」中重新登录，或切换到已登录的订阅。";

/**
 * The model the agent should use now: the chosen source when it is still signed in (or, for an API, still
 * configured); otherwise the Owlpin account first, then the first signed-in subscription, then the first API.
 */
export async function resolveActive(): Promise<ActiveModel> {
  const s = readSubscriptions();
  const apis = s.apis ?? [];
  const chosenApi = apis.find((a) => a.id === apiIdOf(s.active));
  if (chosenApi) return apiActive(chosenApi);
  const owlpinOk = s.owlpin && !owlpinExpired(s.owlpin);
  if (s.active === "owlpin") {
    if (owlpinOk) return owlpinActive();
    // Chosen but lapsed: say so rather than silently switching to a paid subscription.
    if (s.owlpin) throw new Error(OWLPIN_EXPIRED);
  }
  const sub = s.active ? subscriptionById(s.active)?.id : undefined;
  const chosen = sub && s.auth[sub] ? sub : undefined;
  if (!chosen && owlpinOk) return owlpinActive();
  const id = chosen ?? SUBSCRIPTIONS.find((x) => s.auth[x.id])?.id;
  if (!id) {
    if (apis[0] && !s.owlpin) return apiActive(apis[0]);
    throw new Error(s.owlpin ? OWLPIN_EXPIRED : NO_MODEL);
  }
  const label = subscriptionById(id)!.label;
  let model = s.model[id];
  if (!model) {
    const list = await listModels(id);
    model = list[0]?.id;
    if (!model) throw new Error(`「${label}」没有可用的模型。`);
  } else if (!modelLists.has(id)) {
    // fills the context window cache; failures fall back to the default window
    await listModels(id).catch(() => {});
  }
  return { id, label, model, contextWindow: contextOf(id, model) };
}

/** The Owlpin account always chats with its one model (GLM-4.7-Flash). */
function owlpinActive(): ActiveModel {
  return { id: "owlpin", label: OWLPIN_LABEL, model: OWLPIN_MODEL.id, contextWindow: OWLPIN_MODEL.contextWindow };
}

/** An official API: its chosen model, and the context window the user set or the preset's. */
function apiActive(p: ApiProfile): ActiveModel {
  if (!p.model) throw new Error(`「${p.name}」还没有选择模型，请在「设置」中选择。`);
  const preset = apiProviderInfo(p.provider).models.find((m) => m.id === p.model)?.context;
  return { id: apiSource(p.id), label: p.name, model: p.model, contextWindow: p.contextWindow || preset || DEFAULT_CONTEXT };
}

/** The AI SDK model for an official API, with its key. */
export async function createApiModel(baseURL: string, key: string, model: string): Promise<LanguageModelV4> {
  const { createOpenAICompatible } = await import("@ai-sdk/openai-compatible");
  return createOpenAICompatible({ name: "doc-studio-api", baseURL, apiKey: key, fetch: timedFetch(fetch), includeUsage: true })(
    model,
  ) as LanguageModelV4;
}

/**
 * The vendor's model list (`GET /models`) with the preset's added, or the preset's alone when the vendor has
 * none or the request fails; throws only when there is nothing to offer.
 */
export async function listApiModels(provider: ApiProvider, baseURL: string, key: string): Promise<ModelOption[]> {
  const preset = apiProviderInfo(provider).models;
  const toOption = (id: string): ModelOption => ({ id, name: id, context: preset.find((m) => m.id === id)?.context });
  try {
    const res = await fetch(`${baseURL}/models`, {
      headers: { authorization: `Bearer ${key}` },
      signal: AbortSignal.timeout(15_000),
    });
    if (res.status === 401 || res.status === 403) throw new Error(`API Key 无效或没有权限（HTTP ${res.status}）`);
    if (!res.ok) throw new Error(`获取模型列表失败（HTTP ${res.status}）`);
    const body = (await res.json()) as { data?: { id?: unknown }[] };
    const ids = (body.data ?? []).map((m) => m.id).filter((id): id is string => typeof id === "string" && id.length > 0);
    // The preset's models too: a vendor's list can leave some out (智谱 lists no free flash model).
    if (ids.length) return [...new Set([...ids, ...preset.map((m) => m.id)])].sort((a, b) => a.localeCompare(b)).map(toOption);
    if (preset.length) return preset.map((m) => toOption(m.id));
    throw new Error("接口没有返回模型列表，请直接填写模型名");
  } catch (e) {
    const message = redactKey((e as Error).message ?? String(e), key);
    if (/API Key 无效/.test(message) || !preset.length) throw new Error(message);
    return preset.map((m) => toOption(m.id));
  }
}

/** The AI SDK model for a resolved source. */
export async function createActiveModel(active: Pick<ActiveModel, "id" | "model">): Promise<LanguageModelV4> {
  const apiId = apiIdOf(active.id);
  if (apiId) {
    const profile = (readSubscriptions().apis ?? []).find((a) => a.id === apiId);
    if (!profile) throw new Error("这个 API 配置已被删除，请在「设置」中重新选择模型。");
    return createApiModel(profile.baseURL, await apiKeyFor(profile), active.model);
  }
  if (active.id === "owlpin") {
    const auth = readSubscriptions().owlpin;
    if (!auth) throw new Error(NO_MODEL);
    if (owlpinExpired(auth)) throw new Error(OWLPIN_EXPIRED);
    return createOwlpinModel(auth);
  }
  return createSubscriptionModel(active.id as SubscriptionId, active.model);
}

/** The plan's usage, as the plugin reads it. */
export async function usageOf(id: SubscriptionId): Promise<UsageResult> {
  if (!authOf(id)) return { error: "尚未登录" };
  const h = await hooksFor(id);
  if (!h.auth.usage) return { error: "该订阅不提供用量查询" };
  try {
    return await h.auth.usage(getAuthFor(id));
  } catch (e) {
    return { error: (e as Error).message ?? String(e) };
  }
}
