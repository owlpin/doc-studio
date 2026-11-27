import { OWLPIN_CLIENT, owlpinApiBase, owlpinExpired } from "../agent/lib/owlpin";
import { readSubscriptions, updateSubscriptions, type OwlpinAuth } from "../agent/lib/subscriptions/store";

/**
 * Owlpin account sign-in, from the main process (no CORS): email code (signs up a new email on
 * the way) or password, against cn-owlpin-payload's existing user endpoints. The JWT goes into
 * the subscriptions file, where the agent picks it up on its next model call.
 */

type Json = Record<string, unknown>;

async function call(path: string, init: { body?: Json; token?: string } = {}): Promise<Json> {
  const headers: Record<string, string> = {
    "Content-Type": "application/json",
    "Accept-Language": "zh-CN",
    "X-Owlpin-Client": OWLPIN_CLIENT,
  };
  if (init.token) headers.Authorization = `JWT ${init.token}`;
  let res: Response;
  try {
    res = await fetch(`${owlpinApiBase()}/api${path}`, {
      method: "POST",
      headers,
      body: JSON.stringify(init.body ?? {}),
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
  if (status === 401 && !message) return "邮箱或密码错误";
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

/** Saves the sign-in and makes the account the model source: signing in is how the user asks for the free model. */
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

export async function sendCode(email: string): Promise<void> {
  await call("/users/login-code/send", { body: { email: email.trim() } });
}

export async function loginWithCode(email: string, code: string): Promise<OwlpinAuth> {
  const auth = toAuth(await call("/users/login-code", { body: { email: email.trim(), code: code.trim() } }));
  save(auth);
  return auth;
}

export async function loginWithPassword(email: string, password: string): Promise<OwlpinAuth> {
  const auth = toAuth(await call("/users/login", { body: { email: email.trim(), password } }));
  save(auth);
  return auth;
}

export function logout() {
  updateSubscriptions((s) => {
    delete s.owlpin;
    if (s.active === "owlpin") s.active = undefined;
  });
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
