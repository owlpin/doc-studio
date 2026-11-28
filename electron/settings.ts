import {
  accountName,
  authOf,
  createActiveModel,
  listModels,
  resolveActive,
  signOut as forget,
  startSignIn,
  SUBSCRIPTIONS,
  subscriptionById,
  usageOf,
} from "../agent/lib/subscriptions/host";
import { readSubscriptions, updateSubscriptions, type ModelSource, type SubscriptionId } from "../agent/lib/subscriptions/store";
import { FREE_MODEL, isFreeOwlpinModel, owlpinExpired, owlpinModelName } from "../agent/lib/owlpin";
import { subscriptionsFile } from "../agent/lib/paths";
import type { ModelOption, SettingsView, SignInState, TestResult, UsageView } from "./bridge-types";

function known(id: string): SubscriptionId {
  if (!subscriptionById(id)) throw new Error(`未知的订阅：${id}`);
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
      a.id === "owlpin"
        ? `${a.label} · ${owlpinModelName(a.model)}（${isFreeOwlpinModel(a.model) ? "免费" : "积分"}）`
        : `${a.label} · ${a.model}`;
  } catch (e) {
    activeError = (e as Error).message;
  }
  return {
    active,
    owlpin: {
      signedIn: Boolean(s.owlpin),
      expired: s.owlpin ? owlpinExpired(s.owlpin) : false,
      email: s.owlpin?.user.email,
      name: s.owlpin?.user.name,
      model: owlpinModelName(s.owlpinModel),
      modelId: isFreeOwlpinModel(s.owlpinModel) ? undefined : s.owlpinModel,
      paid: !isFreeOwlpinModel(s.owlpinModel),
    },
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
    appVersion: opts.appVersion,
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
  if (id === "owlpin") {
    const auth = readSubscriptions().owlpin;
    if (!auth || owlpinExpired(auth)) throw new Error("请先登录 Owlpin 账号");
    updateSubscriptions((s) => {
      s.active = "owlpin";
      // the free model is stored as "unset"
      const chosen = model.trim();
      if (isFreeOwlpinModel(chosen)) delete s.owlpinModel;
      else s.owlpinModel = chosen;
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
  const source: ModelSource = id === "owlpin" ? "owlpin" : known(id);
  const name = source === "owlpin" ? owlpinModelName(model) : model;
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

// ---- Owlpin paid models and Doc Studio credits ----------------------------------------

/** Models for the Owlpin card: the free one first, then the paid ones (billed in Doc Studio credits). */
export async function owlpinModels(): Promise<ModelOption[]> {
  const { listPaidModels } = await import("./owlpin-account");
  const free: ModelOption = { id: FREE_MODEL.id, name: FREE_MODEL.name, free: true };
  return [free, ...(await listPaidModels())];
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
