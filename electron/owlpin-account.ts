import { OWLPIN_CLIENT, OWLPIN_OAUTH_CLIENT_ID, owlpinApiBase, owlpinExpired, owlpinModelName } from "../agent/lib/owlpin";
import type { ModelOption } from "../agent/lib/subscriptions/host";
import { readSubscriptions, updateSubscriptions, type OwlpinAuth } from "../agent/lib/subscriptions/store";

/**
 * Owlpin account sign-in, from the main process: in the browser, on cn-owlpin-payload's
 * /oauth/doc-studio page (see startBrowserLogin). The JWT goes into the subscriptions file,
 * where the agent picks it up on its next model call.
 */

type Json = Record<string, unknown>;

async function call(path: string, init: { body?: Json; method?: "GET" | "POST"; token?: string } = {}): Promise<Json> {
  const method = init.method ?? "POST";
  const headers: Record<string, string> = {
    "Content-Type": "application/json",
    "Accept-Language": "zh-CN",
    "X-Owlpin-Client": OWLPIN_CLIENT,
  };
  if (init.token) headers.Authorization = `JWT ${init.token}`;
  let res: Response;
  try {
    res = await fetch(`${owlpinApiBase()}/api${path}`, {
      method,
      headers,
      ...(method === "POST" ? { body: JSON.stringify(init.body ?? {}) } : {}),
      signal: AbortSignal.timeout(30_000),
    });
  } catch (e) {
    throw new Error(`无法连接 Owlpin 服务器：${(e as Error).message}`);
  }
  const data = (await res.json().catch(() => ({}))) as Json;
  if (!res.ok) throw new OwlpinError(res.status, errorMessage(res.status, data));
  return data;
}

export class OwlpinError extends Error {
  constructor(
    readonly status: number,
    message: string,
  ) {
    super(message);
  }
}

/** `{error:{message}}` from the custom endpoints, `{errors:[{message}]}` from Payload's built-in ones. */
export function errorMessage(status: number, data: Json): string {
  const custom = (data.error as { message?: unknown } | undefined)?.message;
  const builtin = (data.errors as { message?: unknown }[] | undefined)?.[0]?.message;
  const message = typeof custom === "string" ? custom : typeof builtin === "string" ? builtin : "";
  if (status === 429) return message || "操作太频繁，请稍后再试";
  if (status === 401 && !message) return "Owlpin 登录已失效，请重新登录";
  return message || `请求失败（HTTP ${status}）`;
}

function toAuth(data: Json, token = data.token): OwlpinAuth {
  const user = (data.user ?? {}) as { id?: unknown; email?: unknown; name?: unknown };
  if (typeof token !== "string" || !token || typeof data.exp !== "number") throw new Error("服务器返回的登录信息不完整");
  return {
    token,
    exp: data.exp,
    user: {
      id: String(user.id ?? ""),
      email: typeof user.email === "string" ? user.email : "",
      ...(typeof user.name === "string" && user.name ? { name: user.name } : {}),
    },
  };
}

/** Saves the sign-in and makes the account the model source: signing in is how the user asks for its model. */
function save(auth: OwlpinAuth) {
  updateSubscriptions((s) => {
    s.owlpin = auth;
    s.active = "owlpin";
  });
}

/** The stored user, updated with whatever the server sent (missing or empty fields keep their old value). */
function mergeUser(old: OwlpinAuth["user"], fresh: OwlpinAuth["user"]): OwlpinAuth["user"] {
  return {
    id: fresh.id || old.id,
    email: fresh.email || old.email,
    ...((fresh.name ?? old.name) ? { name: fresh.name || old.name } : {}),
  };
}

/** How long the browser sign-in waits for the user before giving up. */
const BROWSER_LOGIN_TIMEOUT_MS = 5 * 60 * 1000;

export type BrowserLogin = {
  /** The page to open in the browser. */
  url: string;
  /** Settles once the sign-in has been saved, or with why it failed (cancelled, denied, timed out). */
  done: Promise<OwlpinAuth>;
  /** Stops waiting and closes the local callback server. */
  cancel: () => void;
};

const base64url = (b: Buffer) => b.toString("base64url");

/**
 * Sign-in in the browser (OAuth 2.1 authorization code + PKCE, RFC 8252 loopback redirect):
 * a one-off server on 127.0.0.1 receives the code from payload's /oauth/doc-studio page, which
 * is exchanged for the user's JWT. Signs a new email up on the way (the page handles that).
 */
export async function startBrowserLogin(opts: { timeoutMs?: number } = {}): Promise<BrowserLogin> {
  const { createHash, randomBytes } = await import("node:crypto");
  const { createServer } = await import("node:http");
  const verifier = base64url(randomBytes(32));
  const challenge = base64url(createHash("sha256").update(verifier).digest());
  const state = base64url(randomBytes(16));

  let settle!: { resolve: (a: OwlpinAuth) => void; reject: (e: Error) => void };
  const done = new Promise<OwlpinAuth>((resolve, reject) => (settle = { resolve, reject }));
  // A cancelled flow nobody awaits must not surface as an unhandled rejection.
  done.catch(() => {});

  let finished = false;
  const server = createServer((req, res) => {
    const url = new URL(req.url ?? "/", "http://127.0.0.1");
    if (req.method !== "GET" || url.pathname !== "/callback") {
      res.writeHead(404).end();
      return;
    }
    // Only the request carrying our state counts; anything else (a stray or forged hit) is ignored.
    if (finished || url.searchParams.get("state") !== state) {
      res.writeHead(400, { "Content-Type": "text/html; charset=utf-8" }).end(page("登录链接已失效", "请回到 Doc Studio 重新登录。"));
      return;
    }
    finished = true;
    const error = url.searchParams.get("error");
    const code = url.searchParams.get("code");
    const exchange = error || !code ? Promise.reject(new Error(error === "access_denied" ? "已取消登录" : `登录失败：${error ?? "没有收到授权码"}`)) : exchangeCode(code, redirectUri, verifier);
    exchange.then(
      (auth) => {
        res.writeHead(200, { "Content-Type": "text/html; charset=utf-8" }).end(page("登录成功", "可以关闭此页，回到 Doc Studio。"));
        finish(() => settle.resolve(auth));
      },
      (e: Error) => {
        res.writeHead(200, { "Content-Type": "text/html; charset=utf-8" }).end(page("登录失败", `${e.message}。请回到 Doc Studio 重试。`));
        finish(() => settle.reject(e));
      },
    );
  });
  await new Promise<void>((resolve, reject) => {
    server.once("error", reject);
    server.listen(0, "127.0.0.1", () => resolve());
  });
  const port = (server.address() as import("node:net").AddressInfo).port;
  const redirectUri = `http://127.0.0.1:${port}/callback`;

  const timer = setTimeout(() => {
    finished = true;
    finish(() => settle.reject(new Error("登录超时，请重试")));
  }, opts.timeoutMs ?? BROWSER_LOGIN_TIMEOUT_MS);
  function finish(then: () => void) {
    clearTimeout(timer);
    server.close();
    server.closeAllConnections?.();
    then();
  }

  const url = new URL(`${owlpinApiBase()}/oauth/doc-studio`);
  for (const [k, v] of Object.entries({
    response_type: "code",
    client_id: OWLPIN_OAUTH_CLIENT_ID,
    redirect_uri: redirectUri,
    scope: "account",
    state,
    code_challenge: challenge,
    code_challenge_method: "S256",
  }))
    url.searchParams.set(k, v);

  return {
    url: url.toString(),
    done,
    cancel: () => {
      if (finished) return;
      finished = true;
      finish(() => settle.reject(new Error("已取消登录")));
    },
  };
}

/** Swaps the authorization code for the user's JWT and saves the sign-in. */
async function exchangeCode(code: string, redirectUri: string, verifier: string): Promise<OwlpinAuth> {
  let res: Response;
  try {
    res = await fetch(`${owlpinApiBase()}/api/oauth/token`, {
      method: "POST",
      headers: { "Content-Type": "application/x-www-form-urlencoded", "X-Owlpin-Client": OWLPIN_CLIENT },
      body: new URLSearchParams({
        grant_type: "authorization_code",
        code,
        redirect_uri: redirectUri,
        client_id: OWLPIN_OAUTH_CLIENT_ID,
        code_verifier: verifier,
      }).toString(),
      signal: AbortSignal.timeout(30_000),
    });
  } catch (e) {
    throw new Error(`无法连接 Owlpin 服务器：${(e as Error).message}`);
  }
  const data = (await res.json().catch(() => ({}))) as Json;
  if (!res.ok) {
    const oauth = typeof data.error_description === "string" ? data.error_description : typeof data.error === "string" ? data.error : "";
    throw new OwlpinError(res.status, oauth || errorMessage(res.status, data));
  }
  const auth = toAuth(data, data.token ?? data.access_token);
  save(auth);
  return auth;
}

/** The small page the browser shows after the redirect back to the app. */
function page(title: string, body: string): string {
  const esc = (s: string) => s.replace(/[&<>"]/g, (c) => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;" })[c]!);
  return `<!doctype html><html lang="zh-CN"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1"><title>${esc(title)}</title>
<style>:root{color-scheme:light dark}body{margin:0;min-height:100vh;display:grid;place-items:center;font:15px/1.6 -apple-system,BlinkMacSystemFont,"PingFang SC","Microsoft YaHei",sans-serif;background:Canvas;color:CanvasText}main{padding:32px 24px;text-align:center}h1{font-size:20px;margin:0 0 8px}p{margin:0;opacity:.7}</style>
</head><body><main><h1>${esc(title)}</h1><p>${esc(body)}</p></main></body></html>`;
}

export function logout() {
  updateSubscriptions((s) => {
    delete s.owlpin;
    delete s.owlpinModel;
    if (s.active === "owlpin") s.active = undefined;
  });
}

/** The signed-in account's token, or why there is none. */
function currentToken(): string {
  const auth = readSubscriptions().owlpin;
  if (!auth) throw new Error("请先登录 Owlpin 账号");
  if (owlpinExpired(auth)) throw new Error("Owlpin 账号登录已过期，请重新登录");
  return auth.token;
}

/** An authenticated call; a 401 / 403 means the server no longer accepts the sign-in, so it is dropped. */
async function callSignedIn(path: string, init: { body?: Json; method?: "GET" | "POST" } = {}): Promise<Json> {
  const token = currentToken();
  try {
    return await call(path, { ...init, token });
  } catch (e) {
    if (e instanceof OwlpinError && (e.status === 401 || e.status === 403)) {
      updateSubscriptions((s) => {
        if (s.owlpin?.token === token) {
          delete s.owlpin;
          if (s.active === "owlpin") s.active = undefined;
        }
      });
      throw new Error("Owlpin 账号登录已失效，请重新登录");
    }
    throw e;
  }
}

/** The paid models (Cloudflare Workers AI, billed in Doc Studio credits). The free model is not listed; the caller adds it. */
export async function listPaidModels(): Promise<ModelOption[]> {
  const data = await callSignedIn("/llm/v1/models", { method: "GET" });
  const list = Array.isArray(data.data) ? (data.data as { id?: unknown }[]) : [];
  return list
    .filter((m): m is { id: string } => typeof m.id === "string" && m.id !== "")
    .map((m) => ({ id: m.id, name: owlpinModelName(m.id) }));
}

/** Doc Studio credits (1 credit = 1 Workers AI neuron); can be slightly negative after a paid chat. */
export async function balance(): Promise<{ neurons: number }> {
  const data = await callSignedIn("/llm/v1/balance", { method: "GET" });
  return { neurons: Number(data.neurons) || 0 };
}

export type RedeemResult =
  /** A Doc Studio credit code: `balance` is the new Doc Studio balance. */
  | { kind: "neurons"; added: number; balance: number }
  /** An Ast (app generation) credit code: redeemed into the Ast account, not Doc Studio credits. */
  | { kind: "credits"; added: number; balance: number };

/** Redeems a code. Invalid / used codes fail with the server's message (无效或已使用的兑换码). */
export async function redeem(code: string): Promise<RedeemResult> {
  const trimmed = code.trim();
  if (!trimmed) throw new Error("请输入兑换码");
  const data = await callSignedIn("/credit-codes/redeem", { body: { code: trimmed } });
  const added = Number(data.added) || 0;
  if (data.kind === "neurons") return { kind: "neurons", added, balance: Number(data.neurons) || 0 };
  return { kind: "credits", added, balance: Number(data.credits) || 0 };
}

export type CreditEntry = {
  id: string;
  /** ISO time */
  at: string;
  /** positive: redeemed / adjusted; negative: a paid chat */
  delta: number;
  reason: "chat" | "redeem" | "admin_adjust";
  /** the paid model's short name (chats only) */
  model?: string;
  inputTokens?: number;
  outputTokens?: number;
  /** the chat was cut short; charged for what had been used */
  partial: boolean;
};

export type CreditHistory = { entries: CreditEntry[]; hasNextPage: boolean; page: number; /** ISO time the history starts at (about 3 months ago) */ since?: string };

const REASONS = new Set<CreditEntry["reason"]>(["chat", "redeem", "admin_adjust"]);

/** The last three months of Doc Studio credit changes, newest first (paid chats, redeemed codes, adjustments). */
export async function creditHistory(page = 1): Promise<CreditHistory> {
  const p = Math.max(1, Math.floor(page) || 1);
  const data = await callSignedIn(`/neuron-transactions/mine?page=${p}&limit=30`, { method: "GET" });
  const docs = Array.isArray(data.docs) ? (data.docs as Record<string, unknown>[]) : [];
  const num = (v: unknown) => (typeof v === "number" && Number.isFinite(v) ? v : undefined);
  const entries = docs
    .filter((d) => typeof d.id === "string" && typeof d.createdAt === "string" && REASONS.has(d.reason as CreditEntry["reason"]))
    .map((d) => ({
      id: d.id as string,
      at: d.createdAt as string,
      delta: Number(d.delta) || 0,
      reason: d.reason as CreditEntry["reason"],
      ...(typeof d.model === "string" && d.model ? { model: owlpinModelName(d.model) } : {}),
      ...(num(d.inputTokens) !== undefined ? { inputTokens: num(d.inputTokens) } : {}),
      ...(num(d.outputTokens) !== undefined ? { outputTokens: num(d.outputTokens) } : {}),
      partial: d.partial === true,
    }));
  return {
    entries,
    hasNextPage: data.hasNextPage === true,
    page: Number(data.page) || p,
    ...(typeof data.since === "string" ? { since: data.since } : {}),
  };
}

const RENEW_WITHIN_MS = 7 * 24 * 60 * 60 * 1000;

/**
 * At startup: renew a token that lapses within a week (Payload's refresh-token re-signs it);
 * drop a sign-in the server no longer accepts. Network failures leave it as it is.
 */
export async function refreshIfNeeded(now = Date.now()): Promise<"none" | "renewed" | "signed-out"> {
  const auth = readSubscriptions().owlpin;
  if (!auth) return "none";
  if (owlpinExpired(auth, now)) {
    // too late to renew: the user signs in again (the settings show it as expired)
    return "none";
  }
  if (auth.exp * 1000 - now > RENEW_WITHIN_MS) return "none";
  try {
    const data = await call("/users/refresh-token", { token: auth.token });
    const renewed = toAuth(data, data.refreshedToken ?? data.token);
    updateSubscriptions((s) => {
      // the user may have signed out or in again meanwhile
      if (s.owlpin?.token === auth.token) s.owlpin = { ...renewed, user: mergeUser(auth.user, renewed.user) };
    });
    return "renewed";
  } catch (e) {
    if (e instanceof OwlpinError && (e.status === 401 || e.status === 403)) {
      updateSubscriptions((s) => {
        if (s.owlpin?.token === auth.token) {
          delete s.owlpin;
          if (s.active === "owlpin") s.active = undefined;
        }
      });
      return "signed-out";
    }
    return "none";
  }
}
