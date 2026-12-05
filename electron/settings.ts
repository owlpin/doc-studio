import {
  accountName,
  authOf,
  createActiveModel,
  listApiModels,
  listModels,
  resolveActive,
  signOut as forget,
  startSignIn,
  SUBSCRIPTIONS,
  subscriptionById,
  usageOf,
} from "../agent/lib/subscriptions/host";
import { randomBytes } from "node:crypto";
import {
  API_PROVIDERS,
  apiIdOf,
  apiSource,
  readSubscriptions,
  updateSubscriptions,
  type ApiProfile,
  type ApiProvider,
  type ModelSource,
  type SubscriptionId,
} from "../agent/lib/subscriptions/store";
import { API_PROVIDER_INFO, apiProviderInfo, keyHint, normalizeBaseURL, redactKey } from "../agent/lib/subscriptions/api-providers";
import { readKey, removeKey, saveKey } from "./api-keys";
import { OWLPIN_MODEL, owlpinExpired } from "../agent/lib/owlpin";
import { subscriptionsFile } from "../agent/lib/paths";
import { systemSummary } from "./diagnostics";
import { logDir } from "./log";
import { isStoreApp } from "./store-app";
import type { ApiProfileView, ModelOption, SettingsView, SignInState, TestResult, UsageView } from "./bridge-types";

function known(id: string): SubscriptionId {
  if (!subscriptionById(id)) throw new Error(`未知的订阅：${id}`);
  if (isStoreApp) throw new Error("Microsoft Store 版不支持第三方订阅");
  return id as SubscriptionId;
}

export async function settingsView(opts: { isDev: boolean; workspace: string; appVersion: string }): Promise<SettingsView> {
  const s = readSubscriptions();
  let activeSummary: string | undefined;
  let activeError: string | undefined;
  let active: ModelSource | undefined;
  try {
    const a = await resolveActive();
    active = a.id;
    activeSummary =
      a.id === "owlpin" ? `${a.label} · ${OWLPIN_MODEL.name}` : `${a.label} · ${a.model}`;
  } catch (e) {
    activeError = (e as Error).message;
  }
  return {
    active,
    owlpin: {
      signedIn: Boolean(s.owlpin),
      expired: s.owlpin ? owlpinExpired(s.owlpin) : false,
      email: s.owlpin?.user.email,
      model: OWLPIN_MODEL.name,
    },
    subscriptions: (isStoreApp ? [] : SUBSCRIPTIONS).map((sub) => {
      const auth = authOf(sub.id);
      return {
        id: sub.id,
        label: sub.label,
        homepage: sub.homepage,
        risk: sub.risk,
        signedIn: Boolean(auth),
        account: accountName(auth),
        model: s.model[sub.id],
      };
    }),
    apis: (s.apis ?? []).map(apiView),
    apiProviders: API_PROVIDER_INFO.map((p) => ({ id: p.id, label: p.label, baseURL: p.baseURL, homepage: p.homepage, hint: p.hint, models: p.models })),
    activeSummary,
    activeError,
    isDev: opts.isDev,
    workspace: opts.workspace,
    settingsPath: subscriptionsFile(),
    appVersion: opts.appVersion,
    system: systemSummary(),
    logsPath: logDir(),
  };
}

// ---- sign-in (one at a time per subscription / the Owlpin account; the renderer polls its state) ----

type FlowId = SubscriptionId | "owlpin";
const flows = new Map<FlowId, { state: SignInState; token: object; cancel?: () => void }>();

function flowId(id: string): FlowId {
  return id === "owlpin" ? "owlpin" : known(id);
}

/** `id` is a subscription or "owlpin". `onDone` runs after a successful sign-in (e.g. to bring the window back). */
export async function signIn(id: string, openUrl: (url: string) => void, onDone?: () => void): Promise<void> {
  const sub = flowId(id);
  flows.get(sub)?.cancel?.();
  const token = {};
  flows.set(sub, { state: { state: "waiting" }, token });
  try {
    const { url, done, cancel } =
      sub === "owlpin" ? await import("./owlpin-account").then((m) => m.startBrowserLogin()) : { ...(await startSignIn(sub)), cancel: undefined };
    if (flows.get(sub)?.token !== token) return cancel?.(); // cancelled while starting
    openUrl(url);
    flows.set(sub, { state: { state: "waiting", url }, token, cancel });
    done.then(
      () => {
        if (flows.get(sub)?.token !== token) return;
        flows.set(sub, { state: { state: "done" }, token });
        onDone?.();
      },
      (e) => flows.get(sub)?.token === token && flows.set(sub, { state: { state: "error", error: (e as Error).message ?? String(e) }, token }),
    );
  } catch (e) {
    flows.set(sub, { state: { state: "error", error: (e as Error).message ?? String(e) }, token });
  }
}

export function signInStatus(id: string): SignInState {
  return flows.get(flowId(id))?.state ?? { state: "idle" };
}

/** Stops listening for the result. A plugin's own poll ends when its sign-in page expires; the Owlpin callback server closes now. */
export function cancelSignIn(id: string) {
  const sub = flowId(id);
  flows.get(sub)?.cancel?.();
  flows.delete(sub);
}

export function signOut(id: string) {
  const sub = known(id);
  flows.delete(sub);
  forget(sub);
}

// ---- models ----------------------------------------------------------------------

export async function models(id: string, fresh = false): Promise<ModelOption[]> {
  return listModels(known(id), { fresh });
}

export function setActive(id: string, model: string) {
  const apiId = apiIdOf(id);
  if (apiId) {
    const profile = apiProfile(apiId);
    const chosen = model.trim() || profile.model;
    if (!chosen) throw new Error(`请先为「${profile.name}」选择模型`);
    updateSubscriptions((s) => {
      s.active = apiSource(apiId);
      const p = s.apis?.find((a) => a.id === apiId);
      if (p) p.model = chosen;
    });
    return;
  }
  if (id === "owlpin") {
    const auth = readSubscriptions().owlpin;
    if (!auth || owlpinExpired(auth)) throw new Error("请先登录 Owlpin Gateway 账号");
    updateSubscriptions((s) => {
      s.active = "owlpin";
    });
    return;
  }
  const sub = known(id);
  if (!authOf(sub)) throw new Error(`请先登录「${subscriptionById(sub)!.label}」`);
  updateSubscriptions((s) => {
    s.active = sub;
    if (model.trim()) s.model[sub] = model.trim();
  });
}

/** A tiny streamed request through the same model the agent would build. */
export async function testSubscription(id: string, model: string): Promise<TestResult> {
  const apiId = apiIdOf(id);
  if (apiId) {
    const profile = apiProfile(apiId);
    const chosen = model.trim() || profile.model;
    if (!chosen) return { ok: false, message: "请先选择模型" };
    const result = await testModel(apiSource(apiId), chosen, chosen);
    return { ...result, message: redactKey(result.message, readKey(apiId)) };
  }
  const source: ModelSource = id === "owlpin" ? "owlpin" : known(id);
  return testModel(source, model, source === "owlpin" ? OWLPIN_MODEL.name : model);
}

async function testModel(source: ModelSource, model: string, name: string): Promise<TestResult> {
  const started = Date.now();
  try {
    const m = await createActiveModel({ id: source, model });
    // Loaded on use: only "测试连接" needs the AI SDK in the main process.
    const { streamText } = await import("ai");
    const res = streamText({
      model: m,
      prompt: "只回复两个字：你好",
      maxOutputTokens: 32,
      abortSignal: AbortSignal.timeout(60_000),
    });
    const text = (await res.text).trim();
    const ms = Date.now() - started;
    return { ok: true, ms, message: `连接成功（${name}，${ms} ms）：${text.slice(0, 40) || "(空回复)"}` };
  } catch (e) {
    return { ok: false, message: describeError(e) };
  }
}

// ---- official APIs (API key) ------------------------------------------------------

function apiView(p: ApiProfile): ApiProfileView {
  return {
    id: p.id,
    source: apiSource(p.id),
    provider: p.provider,
    providerLabel: apiProviderInfo(p.provider).label,
    name: p.name,
    baseURL: p.baseURL,
    model: p.model,
    contextWindow: p.contextWindow,
    keyHint: p.keyHint,
  };
}

function apiProfile(id: string): ApiProfile {
  const p = (readSubscriptions().apis ?? []).find((a) => a.id === id);
  if (!p) throw new Error("这个 API 配置已被删除");
  return p;
}

function providerOf(v: unknown): ApiProvider {
  if (!API_PROVIDERS.includes(v as ApiProvider)) throw new Error(`未知的 API 供应商：${String(v)}`);
  return v as ApiProvider;
}

/** The Base URL to use: the preset's, or the one entered for a custom API (checked). */
function baseURLFor(provider: ApiProvider, input: unknown): string {
  const preset = apiProviderInfo(provider).baseURL;
  return preset || normalizeBaseURL(String(input ?? ""));
}

/**
 * Add (no `id`) or edit an official API. A new one needs a key; editing keeps the saved key unless a new one is
 * given. The key goes to the OS keychain, never into the subscriptions file. Returns the profile id.
 */
export async function apiSave(raw: unknown, key: string | undefined): Promise<string> {
  const input = (raw ?? {}) as Record<string, unknown>;
  const provider = providerOf(input.provider);
  const baseURL = baseURLFor(provider, input.baseURL);
  const name = String(input.name ?? "").trim().slice(0, 60) || apiProviderInfo(provider).label;
  const model = String(input.model ?? "").trim().slice(0, 200) || undefined;
  const ctx = Number(input.contextWindow);
  const contextWindow = Number.isInteger(ctx) && ctx >= 1000 && ctx <= 10_000_000 ? ctx : undefined;
  const newKey = key?.trim();
  if (newKey && /\s/.test(newKey)) throw new Error("API Key 中不能有空格或换行");
  const editing = typeof input.id === "string" ? apiProfile(input.id) : undefined;
  if (!editing && !newKey) throw new Error("请填写 API Key");
  const id = editing?.id ?? `api_${randomBytes(6).toString("hex")}`;
  // The key and the profile's keyVersion (which the agent caches the key by) change together: when the
  // profile can't be written, the key it had is put back.
  const oldKey = newKey && editing ? readKey(id) : undefined;
  if (newKey) saveKey(id, newKey);
  const undoKey = () => {
    if (!newKey) return;
    try {
      if (oldKey) saveKey(id, oldKey);
      else removeKey(id);
    } catch {
      // the error that brought us here is what the user sees
    }
  };
  // Nothing usable chosen yet: the first API added becomes the model.
  const usable = await resolveActive().then(
    () => true,
    () => false,
  );
  try {
    updateSubscriptions((s) => {
      const apis = (s.apis ??= []);
      const prev = apis.find((a) => a.id === id);
      const next: ApiProfile = {
        id,
        provider,
        name,
        baseURL,
        ...(model ? { model } : {}),
        ...(contextWindow ? { contextWindow } : {}),
        keyHint: newKey ? keyHint(newKey) : (prev?.keyHint ?? ""),
        keyVersion: (prev?.keyVersion ?? 0) + (newKey ? 1 : 0),
      };
      if (prev) apis[apis.indexOf(prev)] = next;
      else apis.push(next);
      if (!usable && model) s.active = apiSource(id);
    });
  } catch (e) {
    undoKey();
    throw e;
  }
  return id;
}

export function apiRemove(id: string) {
  updateSubscriptions((s) => {
    s.apis = (s.apis ?? []).filter((a) => a.id !== id);
    if (apiIdOf(s.active) === id) delete s.active;
  });
  removeKey(id);
}

/** Models offered for the API form: with the key just typed, or the saved one of profile `id`. */
export async function apiModels(raw: unknown): Promise<ModelOption[]> {
  const q = (raw ?? {}) as Record<string, unknown>;
  const provider = providerOf(q.provider);
  const baseURL = baseURLFor(provider, q.baseURL);
  const key = (typeof q.key === "string" && q.key.trim()) || (typeof q.id === "string" ? readKey(q.id) : undefined);
  if (!key) throw new Error("请先填写 API Key");
  return listApiModels(provider, baseURL, key);
}

export async function usage(id: string): Promise<UsageView> {
  return usageOf(known(id));
}

function describeError(e: unknown): string {
  const err = e as { message?: string; statusCode?: number; responseBody?: string };
  const parts = [err.statusCode ? `HTTP ${err.statusCode}` : "", err.message ?? String(e)];
  if (err.responseBody) parts.push(err.responseBody.slice(0, 300));
  return parts.filter(Boolean).join("：");
}
