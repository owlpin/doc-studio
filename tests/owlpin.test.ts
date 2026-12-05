import { streamText } from "ai";
import path from "node:path";
import { afterEach, beforeEach, describe, expect, it, vi } from "vitest";
import { tmpDir } from "./helpers";

const dir = await tmpDir();
process.env.DOC_STUDIO_SUBSCRIPTIONS = path.join(dir, "subscriptions.json");
process.env.DOC_STUDIO_OWLPIN_API = "https://owlpin.test/";

const { readSubscriptions, writeSubscriptions, updateSubscriptions } = await import("../agent/lib/subscriptions/store");
const { createActiveModel, resolveActive } = await import("../agent/lib/subscriptions/host");
const { owlpinFetch } = await import("../agent/lib/owlpin");
const account = await import("../electron/owlpin-account");

const realFetch = globalThis.fetch;
const HOUR = 60 * 60 * 1000;
const owlpin = (o: { access?: string; refresh?: string; expires?: number } = {}) => ({
  access: o.access ?? "at-1",
  refresh: o.refresh ?? "rt-1",
  expires: o.expires ?? Date.now() + HOUR,
  user: { id: "7", email: "a@b.cn" },
});
const workbuddy = { type: "oauth" as const, access: "acc", accountId: "团队" };

type Call = { url: string; method: string; headers: Headers; body: any };
function mockFetch(handler: (c: Call) => Response | Promise<Response>) {
  const calls: Call[] = [];
  globalThis.fetch = vi.fn(async (input: RequestInfo | URL, init?: RequestInit) => {
    const raw = init?.body ? String(init.body) : undefined;
    const form = new Headers(init?.headers).get("content-type")?.includes("x-www-form-urlencoded");
    const c = { url: String(input), method: init?.method ?? "GET", headers: new Headers(init?.headers), body: raw === undefined ? undefined : form ? Object.fromEntries(new URLSearchParams(raw)) : JSON.parse(raw) };
    calls.push(c);
    return handler(c);
  }) as typeof fetch;
  return calls;
}
const json = (body: unknown, status = 200) => new Response(JSON.stringify(body), { status, headers: { "content-type": "application/json" } });
const tokens = (access: string, refresh: string) => json({ access_token: access, refresh_token: refresh, token_type: "Bearer", expires_in: 3600, scope: "model account" });
const accountBody = (email = "a@b.cn") => json({ user: { id: "7", email }, balance: 12_340_000, credits: "12.34", unit: "micro_credits" });

const sseReply = (model: string) =>
  new Response(
    [
      { id: "x", object: "chat.completion.chunk", created: 0, model, choices: [{ index: 0, delta: { role: "assistant", content: "你好" } }] },
      { id: "x", object: "chat.completion.chunk", created: 0, model, choices: [{ index: 0, delta: {}, finish_reason: "stop" }] },
    ]
      .map((c) => `data: ${JSON.stringify(c)}\n\n`)
      .join("") + "data: [DONE]\n\n",
    { headers: { "content-type": "text/event-stream" } },
  );

beforeEach(() => writeSubscriptions({ model: {}, auth: {} }));
afterEach(() => {
  globalThis.fetch = realFetch;
});

describe("model source", () => {
  it("uses the Owlpin account when it is the only sign-in", async () => {
    writeSubscriptions({ model: {}, auth: {}, owlpin: owlpin() });
    expect(await resolveActive()).toMatchObject({ id: "owlpin", model: "auto", contextWindow: 128_000 });
  });

  it("prefers the Owlpin account when nothing was chosen, and keeps an explicit subscription choice", async () => {
    writeSubscriptions({ model: { workbuddy: "glm-5.3" }, auth: { workbuddy }, owlpin: owlpin() });
    expect((await resolveActive()).id).toBe("owlpin");
    writeSubscriptions({ active: "workbuddy", model: { workbuddy: "glm-5.3" }, auth: { workbuddy }, owlpin: owlpin() });
    expect(await resolveActive()).toMatchObject({ id: "workbuddy", model: "glm-5.3" });
  });

  it("keeps an expired access token usable: the main process refreshes it", async () => {
    writeSubscriptions({ active: "owlpin", model: {}, auth: {}, owlpin: owlpin({ expires: Date.now() - HOUR }) });
    expect((await resolveActive()).id).toBe("owlpin");
  });

  it("falls back to a signed-in subscription when the chosen Owlpin account signed out", async () => {
    writeSubscriptions({ active: "owlpin", model: { workbuddy: "glm-5.3" }, auth: { workbuddy } });
    expect((await resolveActive()).id).toBe("workbuddy");
  });

  it("calls the gateway with the access token and model auto", async () => {
    writeSubscriptions({ model: {}, auth: {}, owlpin: owlpin() });
    const calls = mockFetch(() => sseReply("auto"));
    const model = await createActiveModel(await resolveActive());
    // eve streams every model call
    const res = streamText({ model, prompt: "打个招呼" });
    expect(await res.text).toBe("你好");
    expect(calls[0].url).toBe("https://owlpin.test/v1/chat/completions");
    expect(calls[0].headers.get("authorization")).toBe("Bearer at-1");
    expect(calls[0].headers.get("x-owlpin-client")).toBeNull();
    expect(calls[0].body).toMatchObject({ model: "auto", stream: true });
  });

  it("ignores the model Settings passes (the gateway picks it)", async () => {
    writeSubscriptions({ model: {}, auth: {}, owlpin: owlpin() });
    const calls = mockFetch(() => sseReply("auto"));
    await streamText({ model: await createActiveModel({ id: "owlpin", model: "something-else" }), prompt: "hi" }).text;
    expect(calls[0].body).toMatchObject({ model: "auto" });
  });

  it("treats an older version's payload JWT sign-in as signed out", async () => {
    const { writeFileSync } = await import("node:fs");
    writeFileSync(
      process.env.DOC_STUDIO_SUBSCRIPTIONS!,
      JSON.stringify({ active: "owlpin", model: {}, auth: {}, owlpin: { token: "jwt-1", exp: 2_000_000_000, user: { id: "7", email: "a@b.cn" } } }),
    );
    expect(readSubscriptions().owlpin).toBeUndefined();
    await expect(resolveActive()).rejects.toThrow(/添加官方 API Key/);
  });

  it("surfaces the gateway's message and status when credits run out", async () => {
    writeSubscriptions({ model: {}, auth: {}, owlpin: owlpin() });
    const message = "Insufficient credits: this request needs up to 12 credits reserved, your balance is 0 credits. Please top up.";
    mockFetch(() => json({ error: { message, type: "insufficient_quota", code: "insufficient_quota" } }, 402));
    let error: unknown;
    const res = streamText({
      model: await createActiveModel(await resolveActive()),
      prompt: "hi",
      maxRetries: 0,
      onError: ({ error: e }) => {
        error = e;
      },
    });
    await Promise.resolve(res.text).catch(() => {});
    expect((error as Error).message).toBe(message);
    expect((error as { statusCode?: number }).statusCode).toBe(402);
  });
});

describe("the agent's fetch on a 401", () => {
  it("waits for the main process to refresh, then retries once with the new token", async () => {
    writeSubscriptions({ model: {}, auth: {}, owlpin: owlpin() });
    const seen: string[] = [];
    const base = vi.fn(async (_input: RequestInfo | URL, init?: RequestInit) => {
      const auth = new Headers(init?.headers).get("authorization")!;
      seen.push(auth);
      if (auth === "Bearer at-1") {
        // meanwhile the main process refreshes
        updateSubscriptions((s) => {
          s.owlpin = { ...s.owlpin!, access: "at-2", refresh: "rt-2" };
        });
        return new Response("{}", { status: 401 });
      }
      return new Response("ok");
    }) as unknown as typeof fetch;
    const res = await owlpinFetch(owlpin(), base, { waitMs: 500, pollMs: 10 })("https://owlpin.test/v1/chat/completions", { method: "POST" });
    expect(res.status).toBe(200);
    expect(seen).toEqual(["Bearer at-1", "Bearer at-2"]);
  });

  it("gives up after waiting when no new token arrives (never refreshes itself)", async () => {
    writeSubscriptions({ model: {}, auth: {}, owlpin: owlpin() });
    const base = vi.fn(async () => new Response("{}", { status: 401 })) as unknown as typeof fetch;
    const res = await owlpinFetch(owlpin(), base, { waitMs: 50, pollMs: 10 })("https://owlpin.test/v1/chat/completions", { method: "POST" });
    expect(res.status).toBe(401);
    expect(base).toHaveBeenCalledTimes(1);
  });

  it("picks up a token the main process refreshed since the model was created", async () => {
    writeSubscriptions({ model: {}, auth: {}, owlpin: owlpin({ access: "at-9" }) });
    const base = vi.fn(async () => new Response("ok")) as unknown as typeof fetch;
    await owlpinFetch(owlpin(), base, { waitMs: 50, pollMs: 10 })("https://owlpin.test/v1/x", {});
    expect(new Headers(vi.mocked(base).mock.calls[0][1]?.headers).get("authorization")).toBe("Bearer at-9");
  });
});

describe("Owlpin sign-in in the browser", () => {
  /** Starts a sign-in and returns the page's query, plus a way to "come back" from the browser. */
  async function begin(timeoutMs?: number) {
    const login = await account.startBrowserLogin({ timeoutMs });
    const page = new URL(login.url);
    const q = Object.fromEntries(page.searchParams);
    const back = (params: Record<string, string>) => realFetch(`${q.redirect_uri}?${new URLSearchParams(params)}`);
    return { login, page, q, back };
  }

  it("opens the gateway's authorize page with PKCE, swaps the code for tokens and reads the account", async () => {
    const { login, page, q, back } = await begin();
    expect(page.origin + page.pathname).toBe("https://owlpin.test/oauth/authorize");
    expect(q).toMatchObject({ response_type: "code", client_id: "doc-studio", scope: "model account", code_challenge_method: "S256" });
    expect(q.redirect_uri).toMatch(/^http:\/\/127\.0\.0\.1:\d+\/callback$/);

    const calls = mockFetch((c) => (c.url.endsWith("/v1/account") ? accountBody("new@b.cn") : tokens("at-new", "rt-new")));
    const res = await back({ code: "the-code", state: q.state });
    expect(res.status).toBe(200);
    expect(await res.text()).toContain("登录成功");
    await login.done;

    expect(calls[0].url).toBe("https://owlpin.test/oauth/token");
    expect(calls[0].body).toMatchObject({ grant_type: "authorization_code", code: "the-code", redirect_uri: q.redirect_uri, client_id: "doc-studio" });
    const { createHash } = await import("node:crypto");
    expect(createHash("sha256").update(calls[0].body.code_verifier).digest("base64url")).toBe(q.code_challenge);
    expect(calls[1].url).toBe("https://owlpin.test/v1/account");
    expect(calls[1].headers.get("authorization")).toBe("Bearer at-new");

    const s = readSubscriptions();
    expect(s.owlpin).toMatchObject({ access: "at-new", refresh: "rt-new", user: { id: "7", email: "new@b.cn" } });
    expect(s.owlpin!.expires).toBeGreaterThan(Date.now() + 50 * 60 * 1000);
    expect(s.active).toBe("owlpin");
  });

  it("takes over from a chosen subscription: signing in asks for the Owlpin model", async () => {
    writeSubscriptions({ active: "workbuddy", model: {}, auth: { workbuddy } });
    const { login, q, back } = await begin();
    mockFetch((c) => (c.url.endsWith("/v1/account") ? accountBody() : tokens("at-2", "rt-2")));
    await back({ code: "c", state: q.state });
    await login.done;
    expect((await resolveActive()).id).toBe("owlpin");
  });

  it("ignores a callback with the wrong state and keeps waiting", async () => {
    const { login, q, back } = await begin();
    const calls = mockFetch((c) => (c.url.endsWith("/v1/account") ? accountBody() : tokens("at-3", "rt-3")));
    expect((await back({ code: "forged", state: "nope" })).status).toBe(400);
    expect(calls).toHaveLength(0);
    await back({ code: "c", state: q.state });
    await expect(login.done).resolves.toMatchObject({ access: "at-3" });
  });

  it("reports a denied sign-in and the server's error, saving nothing", async () => {
    const denied = await begin();
    await denied.back({ error: "access_denied", state: denied.q.state });
    await expect(denied.login.done).rejects.toThrow("已取消登录");

    const failed = await begin();
    mockFetch(() => json({ error: "invalid_request", error_description: "redirect_uri mismatch" }, 400));
    await failed.back({ code: "old", state: failed.q.state });
    await expect(failed.login.done).rejects.toThrow("redirect_uri mismatch");
    expect(readSubscriptions().owlpin).toBeUndefined();
  });

  it("closes the callback server when cancelled or timed out", async () => {
    const cancelled = await begin();
    cancelled.login.cancel();
    await expect(cancelled.login.done).rejects.toThrow("已取消登录");
    await expect(cancelled.back({ code: "c", state: cancelled.q.state })).rejects.toThrow();

    const slow = await begin(20);
    await expect(slow.login.done).rejects.toThrow("登录超时");
    await expect(slow.back({ code: "c", state: slow.q.state })).rejects.toThrow();
  });

  it("logs out: clears the source and revokes the refresh token at the gateway", async () => {
    writeSubscriptions({ active: "owlpin", model: {}, auth: {}, owlpin: owlpin() });
    const calls = mockFetch(() => json({}));
    await account.logout();
    const after = readSubscriptions();
    expect(after.active).toBeUndefined();
    expect(after.owlpin).toBeUndefined();
    expect(calls[0]).toMatchObject({ url: "https://owlpin.test/oauth/revoke", method: "POST", body: { token: "rt-1", client_id: "doc-studio" } });
  });

  it("signs out locally even when the revoke fails", async () => {
    writeSubscriptions({ active: "owlpin", model: {}, auth: {}, owlpin: owlpin() });
    mockFetch(() => {
      throw new TypeError("fetch failed");
    });
    await account.logout();
    expect(readSubscriptions().owlpin).toBeUndefined();
  });
});

describe("token refresh (main process)", () => {
  it("does nothing while the access token has more than 15 minutes left", async () => {
    writeSubscriptions({ model: {}, auth: {}, owlpin: owlpin() });
    const calls = mockFetch(() => tokens("x", "y"));
    expect(await account.refreshIfNeeded()).toBe("none");
    expect(calls).toHaveLength(0);
  });

  it("rotates both tokens when close to expiry, keeping the user", async () => {
    writeSubscriptions({ model: {}, auth: {}, owlpin: owlpin({ expires: Date.now() + 5 * 60 * 1000 }) });
    const calls = mockFetch(() => tokens("at-2", "rt-2"));
    expect(await account.refreshIfNeeded()).toBe("renewed");
    expect(calls[0]).toMatchObject({ url: "https://owlpin.test/oauth/token", body: { grant_type: "refresh_token", refresh_token: "rt-1", client_id: "doc-studio" } });
    expect(readSubscriptions().owlpin).toMatchObject({ access: "at-2", refresh: "rt-2", user: { email: "a@b.cn" } });
  });

  it("runs concurrent refreshes once: the gateway revokes a session whose old refresh token is replayed", async () => {
    writeSubscriptions({ model: {}, auth: {}, owlpin: owlpin({ expires: Date.now() - 1 }) });
    const calls = mockFetch(async () => {
      await new Promise((r) => setTimeout(r, 30));
      return tokens("at-2", "rt-2");
    });
    const results = await Promise.all([account.refreshIfNeeded(), account.refreshIfNeeded(), account.refreshIfNeeded({ force: true })]);
    expect(results).toEqual(["renewed", "renewed", "renewed"]);
    expect(calls).toHaveLength(1);
  });

  it("signs out when the gateway rejects the refresh token", async () => {
    writeSubscriptions({ active: "owlpin", model: {}, auth: {}, owlpin: owlpin({ expires: Date.now() - 1 }) });
    mockFetch(() => json({ error: "invalid_grant", error_description: "Refresh token is invalid" }, 400));
    expect(await account.refreshIfNeeded()).toBe("signed-out");
    expect(readSubscriptions().owlpin).toBeUndefined();
    expect(readSubscriptions().active).toBeUndefined();
  });

  it("keeps the sign-in on a 400 that isn't invalid_grant", async () => {
    writeSubscriptions({ model: {}, auth: {}, owlpin: owlpin({ expires: Date.now() - 1 }) });
    mockFetch(() => json({ error: "invalid_request" }, 400));
    expect(await account.refreshIfNeeded()).toBe("none");
    expect(readSubscriptions().owlpin).toBeDefined();
  });

  it("keeps the sign-in when offline", async () => {
    writeSubscriptions({ model: {}, auth: {}, owlpin: owlpin({ expires: Date.now() - 1 }) });
    mockFetch(() => {
      throw new TypeError("fetch failed");
    });
    expect(await account.refreshIfNeeded()).toBe("none");
    expect(readSubscriptions().owlpin?.refresh).toBe("rt-1");
  });

  it("does not overwrite a sign-in that changed meanwhile", async () => {
    writeSubscriptions({ model: {}, auth: {}, owlpin: owlpin({ expires: Date.now() - 1 }) });
    mockFetch(() => {
      // the user signed in again while the refresh was on its way
      updateSubscriptions((s) => {
        s.owlpin = owlpin({ access: "other", refresh: "rt-other" });
      });
      return tokens("at-2", "rt-2");
    });
    await account.refreshIfNeeded();
    expect(readSubscriptions().owlpin?.refresh).toBe("rt-other");
  });
});

describe("credit balance", () => {
  it("reads the balance with the access token", async () => {
    writeSubscriptions({ model: {}, auth: {}, owlpin: owlpin() });
    const calls = mockFetch(() => accountBody());
    expect(await account.balance()).toMatchObject({ credits: "12.34", balance: 12_340_000, email: "a@b.cn" });
    expect(calls[0].url).toBe("https://owlpin.test/v1/account");
    expect(calls[0].headers.get("authorization")).toBe("Bearer at-1");
  });

  it("refreshes once on a 401 and retries", async () => {
    writeSubscriptions({ model: {}, auth: {}, owlpin: owlpin() });
    const calls = mockFetch((c) => {
      if (c.url.endsWith("/oauth/token")) return tokens("at-2", "rt-2");
      return c.headers.get("authorization") === "Bearer at-2" ? accountBody() : json({ error: { message: "Invalid or expired access token", code: "invalid_token" } }, 401);
    });
    expect((await account.balance()).credits).toBe("12.34");
    expect(calls.map((c) => c.url.replace("https://owlpin.test", ""))).toEqual(["/v1/account", "/oauth/token", "/v1/account"]);
  });

  it("asks to sign in when there is no sign-in", async () => {
    await expect(account.balance()).rejects.toThrow(/请先登录/);
  });

  it("translates the gateway's common errors", () => {
    expect(account.errorMessage(402, { error: { code: "insufficient_quota", message: "Insufficient credits" } })).toBe("积分不足，请充值后再试");
    expect(account.errorMessage(400, { error: "invalid_grant" })).toMatch(/重新登录/);
    expect(account.errorMessage(429, {})).toMatch(/太频繁/);
    expect(account.errorMessage(500, { error: { message: "boom" } })).toBe("boom");
  });
});
