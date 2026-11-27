import {
  accountName,
  authOf,
  createSubscriptionModel,
  listModels,
  resolveActive,
  signOut as forget,
  startSignIn,
  SUBSCRIPTIONS,
  subscriptionById,
  usageOf,
} from "../agent/lib/subscriptions/host";
import { readSubscriptions, updateSubscriptions, type SubscriptionId } from "../agent/lib/subscriptions/store";
import { subscriptionsFile } from "../agent/lib/paths";
import type { ModelOption, SettingsView, SignInState, TestResult, UsageView } from "./bridge-types";

function known(id: string): SubscriptionId {
  if (!subscriptionById(id)) throw new Error(`未知的订阅：${id}`);
  return id as SubscriptionId;
}

export async function settingsView(opts: { isDev: boolean; workspace: string }): Promise<SettingsView> {
  const s = readSubscriptions();
  let activeSummary: string | undefined;
  let activeError: string | undefined;
  let active: SubscriptionId | undefined;
  try {
    const a = await resolveActive();
    active = a.id;
    activeSummary = `${a.label} · ${a.model}`;
  } catch (e) {
    activeError = (e as Error).message;
  }
  return {
    active,
    subscriptions: SUBSCRIPTIONS.map((sub) => {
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
    activeSummary,
    activeError,
    isDev: opts.isDev,
    workspace: opts.workspace,
    settingsPath: subscriptionsFile(),
  };
}

// ---- sign-in (one at a time per subscription; the renderer polls its state) ----

const flows = new Map<SubscriptionId, { state: SignInState; token: object }>();

export async function signIn(id: string, openUrl: (url: string) => void): Promise<void> {
  const sub = known(id);
  const token = {};
  flows.set(sub, { state: { state: "waiting" }, token });
  try {
    const { url, done } = await startSignIn(sub);
    openUrl(url);
    flows.set(sub, { state: { state: "waiting", url }, token });
    done.then(
      () => flows.get(sub)?.token === token && flows.set(sub, { state: { state: "done" }, token }),
      (e) => flows.get(sub)?.token === token && flows.set(sub, { state: { state: "error", error: (e as Error).message ?? String(e) }, token }),
    );
  } catch (e) {
    flows.set(sub, { state: { state: "error", error: (e as Error).message ?? String(e) }, token });
  }
}

export function signInStatus(id: string): SignInState {
  return flows.get(known(id))?.state ?? { state: "idle" };
}

/** Stops listening for the result. The plugin's own poll ends when its sign-in page expires. */
export function cancelSignIn(id: string) {
  flows.delete(known(id));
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
  const sub = known(id);
  if (!authOf(sub)) throw new Error(`请先登录「${subscriptionById(sub)!.label}」`);
  updateSubscriptions((s) => {
    s.active = sub;
    if (model.trim()) s.model[sub] = model.trim();
  });
}

/** A tiny streamed request through the same model the agent would build. */
export async function testSubscription(id: string, model: string): Promise<TestResult> {
  const sub = known(id);
  const started = Date.now();
  try {
    const m = await createSubscriptionModel(sub, model);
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
    return { ok: true, ms, message: `连接成功（${model}，${ms} ms）：${text.slice(0, 40) || "(空回复)"}` };
  } catch (e) {
    return { ok: false, message: describeError(e) };
  }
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
