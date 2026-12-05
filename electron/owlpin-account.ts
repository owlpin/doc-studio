import { OWLPIN_OAUTH_CLIENT_ID, OWLPIN_SCOPE, owlpinApiBase } from "../agent/lib/owlpin";
import { loadSubscriptions, readSubscriptions, updateSubscriptions, type OwlpinAuth } from "../agent/lib/subscriptions/store";

/**
 * Owlpin account sign-in, from the main process, against Owlpin Gateway (cn-owlpin-gateway): OAuth 2.1 in the
 * browser (see startBrowserLogin) for an access token (about an hour) and a refresh token. Both go into the
 * subscriptions file, where the agent picks up the access token on its next model call.
 *
 * Only this process refreshes, one refresh at a time (see refreshIfNeeded): the gateway rotates the refresh
 * token on every use and treats a replayed old one as theft, revoking the whole session.
 */

type Json = Record<string, unknown>;

export class OwlpinError extends Error {
  constructor(
    readonly status: number,
    message: string,
    /** The gateway's error code (`invalid_grant`, `insufficient_quota`…), "" when it gave none. */
    readonly code = "",
  ) {
    super(message);
  }
}

/**
 * The gateway answers in English: OpenAI-style `{ error: { message, code } }` from /v1, RFC 6749
 * `{ error, error_description }` from /oauth. The common cases get a Chinese message.
 */
function errorCode(data: Json): string {
  const err = data.error;
  return typeof err === "string" ? err : typeof (err as Json | undefined)?.code === "string" ? ((err as Json).code as string) : "";
}

export function errorMessage(status: number, data: Json): string {
  const err = data.error;
  const code = errorCode(data);
  const message =
    typeof data.error_description === "string" ? data.error_description : typeof (err as Json | undefined)?.message === "string" ? ((err as Json).message as string) : "";
  if (status === 429) return "操作太频繁，请稍后再试";
  if (status === 401 || code === "invalid_grant" || code === "invalid_token") return "Owlpin Gateway 账号登录已失效，请重新登录";
  if (code === "insufficient_quota") return "积分不足，请充值后再试";
  return message || `请求失败（HTTP ${status}）`;
}

async function request(path: string, init: RequestInit): Promise<Json> {
  let res: Response;
  try {
    res = await fetch(`${owlpinApiBase()}${path}`, { ...init, signal: AbortSignal.timeout(30_000) });
  } catch (e) {
    throw new Error(`无法连接 Owlpin Gateway 服务器：${(e as Error).message}`);
  }
  const data = (await res.json().catch(() => ({}))) as Json;
  if (!res.ok) throw new OwlpinError(res.status, errorMessage(res.status, data), errorCode(data));
  return data;
}

/** POST /oauth/token (form-encoded, public client: no secret, the client id in the body). */
function tokenRequest(params: Record<string, string>): Promise<Json> {
  return request("/oauth/token", {
    method: "POST",
    headers: { "Content-Type": "application/x-www-form-urlencoded" },
    body: new URLSearchParams({ ...params, client_id: OWLPIN_OAUTH_CLIENT_ID }).toString(),
  });
}

type Tokens = Pick<OwlpinAuth, "access" | "refresh" | "expires">;

function toTokens(data: Json, now = Date.now()): Tokens {
  const { access_token: access, refresh_token: refresh, expires_in: expiresIn } = data;
  if (typeof access !== "string" || !access || typeof refresh !== "string" || !refresh || typeof expiresIn !== "number") {
    throw new Error("服务器返回的登录信息不完整");
  }
  return { access, refresh, expires: now + expiresIn * 1000 };
}

export type OwlpinAccount = { id: string; email: string; /** micro-credits */ balance: number; /** for display, e.g. "1,234.5" */ credits: string };

/** GET /v1/account with an access token. */
async function fetchAccount(access: string): Promise<OwlpinAccount> {
  const data = await request("/v1/account", { headers: { Authorization: `Bearer ${access}` } });
  const user = (data.user ?? {}) as Json;
  return {
    id: String(user.id ?? ""),
    email: typeof user.email === "string" ? user.email : "",
    balance: Number(data.balance) || 0,
    credits: typeof data.credits === "string" ? data.credits : "0",
  };
}

/** Saves the sign-in and makes the account the model source: signing in is how the user asks for its model. */
function save(auth: OwlpinAuth) {
  updateSubscriptions((s) => {
    s.owlpin = auth;
    s.active = "owlpin";
  });
}

/** Removes the sign-in, unless the user has signed in again meanwhile (another refresh token). */
function forget(refresh: string) {
  updateSubscriptions((s) => {
    if (s.owlpin?.refresh !== refresh) return;
    delete s.owlpin;
    if (s.active === "owlpin") s.active = undefined;
  });
  if (unsaved?.base === refresh) unsaved = null;
}

/**
 * Tokens from a refresh that couldn't be written to disk yet (file locked, disk full…). The gateway has already
 * rotated the refresh token, so the one on disk (`base`) is spent: replaying it would revoke the session. Until
 * a write succeeds, this process uses these instead, and retries the write.
 */
let unsaved: { base: string; auth: OwlpinAuth } | null = null;

/**
 * The current sign-in: the unsaved one while the file still holds the refresh token it replaces, else the
 * file's. `base` is the refresh token on disk (what forget() and the save compare against).
 */
function currentAuth(): { auth: OwlpinAuth; base: string } | undefined {
  let disk: OwlpinAuth | undefined;
  try {
    disk = loadSubscriptions().owlpin;
  } catch {
    // Unreadable right now: keep going with what this process knows.
    if (unsaved) return { auth: unsaved.auth, base: unsaved.base };
    disk = readSubscriptions().owlpin;
    return disk && { auth: disk, base: disk.refresh };
  }
  // The file moved on (saved, signed out, or signed in again): the unsaved tokens are no longer needed.
  if (unsaved && disk?.refresh !== unsaved.base) unsaved = null;
  if (unsaved) return { auth: unsaved.auth, base: unsaved.base };
  return disk && { auth: disk, base: disk.refresh };
}

const PERSIST_DELAYS_MS = [0, 100, 400, 1000];

/** Writes the unsaved tokens, retrying a few times; they stay in memory (and are retried later) if it fails. */
async function flushUnsaved(): Promise<void> {
  for (const delay of PERSIST_DELAYS_MS) {
    const u = unsaved;
    if (!u) return;
    if (delay) await new Promise((r) => setTimeout(r, delay));
    try {
      updateSubscriptions((s) => {
        // the user may have signed out or in again meanwhile
        if (s.owlpin?.refresh === u.base) s.owlpin = { ...s.owlpin, ...pickTokens(u.auth) };
      });
      if (unsaved === u) unsaved = null;
      return;
    } catch (e) {
      console.error("[doc-studio] saving the renewed Owlpin sign-in:", e);
    }
  }
}

/**
 * At quit: one last try to write tokens a refresh got but couldn't save (otherwise the next start replays the
 * spent refresh token and the gateway revokes the session). Synchronous, for `will-quit`.
 */
export function saveUnsavedNow(): void {
  const u = unsaved;
  if (!u) return;
  try {
    updateSubscriptions((s) => {
      if (s.owlpin?.refresh === u.base) s.owlpin = { ...s.owlpin, ...pickTokens(u.auth) };
    });
    if (unsaved === u) unsaved = null;
  } catch (e) {
    console.error("[doc-studio] saving the renewed Owlpin sign-in at quit:", e);
  }
}

const pickTokens = (a: OwlpinAuth): Tokens => ({ access: a.access, refresh: a.refresh, expires: a.expires });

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
 * Sign-in in the browser (OAuth 2.1 authorization code + PKCE, RFC 8252 loopback redirect): a one-off server on
 * 127.0.0.1 receives the code from the gateway's /oauth/authorize page, which is exchanged for tokens. The
 * gateway signs a new email up on the way (email code login), and asks the user to approve Doc Studio.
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
  // Cancelled or timed out, possibly while the code was being exchanged: that sign-in must not be saved.
  let abandoned = false;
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
    const exchange = error || !code ? Promise.reject(new Error(error === "access_denied" ? "已取消登录" : `登录失败：${error ?? "没有收到授权码"}`)) : exchangeCode(code, redirectUri, verifier, () => !abandoned);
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
    abandoned = true;
    finish(() => settle.reject(new Error("登录超时，请重试")));
  }, opts.timeoutMs ?? BROWSER_LOGIN_TIMEOUT_MS);
  function finish(then: () => void) {
    clearTimeout(timer);
    server.close();
    server.closeAllConnections?.();
    then();
  }

  const url = new URL(`${owlpinApiBase()}/oauth/authorize`);
  for (const [k, v] of Object.entries({
    response_type: "code",
    client_id: OWLPIN_OAUTH_CLIENT_ID,
    redirect_uri: redirectUri,
    scope: OWLPIN_SCOPE,
    state,
    code_challenge: challenge,
    code_challenge_method: "S256",
  }))
    url.searchParams.set(k, v);

  return {
    url: url.toString(),
    done,
    cancel: () => {
      // Also while the code is being exchanged (finished already): nothing is saved, and the caller is told.
      abandoned = true;
      finished = true;
      finish(() => settle.reject(new Error("已取消登录")));
    },
  };
}

/** Swaps the authorization code for tokens, reads who signed in, and saves the sign-in. */
async function exchangeCode(code: string, redirectUri: string, verifier: string, wanted: () => boolean = () => true): Promise<OwlpinAuth> {
  const tokens = toTokens(await tokenRequest({ grant_type: "authorization_code", code, redirect_uri: redirectUri, code_verifier: verifier }));
  const account = await fetchAccount(tokens.access);
  const auth: OwlpinAuth = { ...tokens, user: { id: account.id, email: account.email } };
  // Given up meanwhile (`wanted`): the session just made is ended at the gateway instead of kept.
  if (!wanted()) {
    await request("/oauth/revoke", {
      method: "POST",
      headers: { "Content-Type": "application/x-www-form-urlencoded" },
      body: new URLSearchParams({ token: tokens.refresh, token_type_hint: "refresh_token", client_id: OWLPIN_OAUTH_CLIENT_ID }).toString(),
    }).catch(() => {});
    throw new Error("已取消登录");
  }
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

/**
 * Signs out: revokes the refresh token at the gateway (which ends the session's access token too), then
 * forgets it locally. A failed revoke (offline) still signs out locally.
 */
export async function logout(): Promise<void> {
  const cur = currentAuth();
  if (!cur) return;
  const { auth, base } = cur;
  forget(base);
  unsaved = null;
  await request("/oauth/revoke", {
    method: "POST",
    headers: { "Content-Type": "application/x-www-form-urlencoded" },
    body: new URLSearchParams({ token: auth.refresh, token_type_hint: "refresh_token", client_id: OWLPIN_OAUTH_CLIENT_ID }).toString(),
  }).catch(() => {});
}

/** Refresh once the access token has less than this left (the periodic check runs every few minutes). */
export const REFRESH_WITHIN_MS = 15 * 60 * 1000;

export type RefreshResult = "none" | "renewed" | "signed-out";

let inFlight: Promise<RefreshResult> | null = null;

/**
 * Refreshes the access token when it lapses within REFRESH_WITHIN_MS (or always, with `force`). Calls made while
 * one runs share it: the gateway rotates the refresh token, so two refreshes with the same one would look like a
 * replay and revoke the session. A rejected refresh (invalid_grant: revoked, expired, replayed) signs out;
 * network failures leave the sign-in for the next try.
 */
export async function refreshIfNeeded(opts: { force?: boolean; now?: number } = {}): Promise<RefreshResult> {
  if (inFlight) {
    const result = await inFlight;
    // A forced refresh that joined one which found nothing to do (not due yet, or offline) runs its own.
    if (!opts.force || result !== "none") return result;
    return refreshIfNeeded(opts);
  }
  const run = runRefresh(opts).finally(() => {
    if (inFlight === run) inFlight = null;
  });
  inFlight = run;
  return run;
}

async function runRefresh({ force = false, now = Date.now() }: { force?: boolean; now?: number }): Promise<RefreshResult> {
  // Tokens from an earlier refresh that weren't saved: try again first.
  if (unsaved) await flushUnsaved();
  const cur = currentAuth();
  if (!cur) return "none";
  const { auth, base } = cur;
  if (!force && auth.expires - now > REFRESH_WITHIN_MS) return "none";
  let tokens: Tokens;
  try {
    tokens = toTokens(await tokenRequest({ grant_type: "refresh_token", refresh_token: auth.refresh }));
  } catch (e) {
    // Only a refused grant ends the sign-in: another 400 (a proxy, a malformed request) keeps it to retry later.
    if (e instanceof OwlpinError && (e.status === 401 || (e.status === 400 && e.code === "invalid_grant"))) {
      unsaved = null;
      try {
        forget(base);
      } catch (err) {
        console.error("[doc-studio] removing the expired Owlpin sign-in:", err);
      }
      return "signed-out";
    }
    return "none";
  }
  // From here the old refresh token is spent: keep the new ones in memory until they are on disk.
  unsaved = { base, auth: { ...auth, ...tokens } };
  await flushUnsaved();
  return "renewed";
}

/** A usable access token, refreshing first when it is about to lapse. */
async function currentAccess(): Promise<string> {
  if (!currentAuth()) throw new Error("请先登录 Owlpin Gateway 账号");
  if ((await refreshIfNeeded()) === "signed-out") throw new Error("Owlpin Gateway 账号登录已失效，请重新登录");
  const cur = currentAuth();
  if (!cur) throw new Error("请先登录 Owlpin Gateway 账号");
  return cur.auth.access;
}

/**
 * The signed-in account's credit balance (GET /v1/account). A 401 (the access token was revoked or rotated
 * elsewhere) forces one refresh and retries; keeps the stored email in step with the account.
 */
export async function balance(): Promise<OwlpinAccount> {
  let access = await currentAccess();
  let account: OwlpinAccount;
  try {
    account = await fetchAccount(access);
  } catch (e) {
    if (!(e instanceof OwlpinError && e.status === 401)) throw e;
    if ((await refreshIfNeeded({ force: true })) !== "renewed") throw new Error("Owlpin Gateway 账号登录已失效，请重新登录");
    access = await currentAccess();
    account = await fetchAccount(access);
  }
  try {
    updateSubscriptions((s) => {
      if (s.owlpin && account.email && s.owlpin.user.email !== account.email) s.owlpin = { ...s.owlpin, user: { id: account.id, email: account.email } };
    });
  } catch {
    // only the displayed email; the next balance check updates it
  }
  return account;
}
