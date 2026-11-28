import { streamText } from "ai";
import path from "node:path";
import { afterEach, beforeEach, describe, expect, it, vi } from "vitest";
import { tmpDir } from "./helpers";

const dir = await tmpDir();
process.env.DOC_STUDIO_SUBSCRIPTIONS = path.join(dir, "subscriptions.json");
process.env.DOC_STUDIO_OWLPIN_API = "https://owlpin.test/";

const { readSubscriptions, writeSubscriptions } = await import("../agent/lib/subscriptions/store");
const { createActiveModel, resolveActive } = await import("../agent/lib/subscriptions/host");
const account = await import("../electron/owlpin-account");

const realFetch = globalThis.fetch;
const DAY = 24 * 60 * 60;
const inDays = (d: number) => Math.floor(Date.now() / 1000) + d * DAY;
const owlpin = (exp = inDays(30), token = "jwt-1") => ({ token, exp, user: { id: "7", email: "a@b.cn" } });
const workbuddy = { type: "oauth" as const, access: "acc", accountId: "团队" };

type Call = { url: string; method: string; headers: Headers; body: any };
function mockFetch(handler: (c: Call) => Response) {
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

const PAID = "@cf/meta/llama-4-scout-17b-16e-instruct";

beforeEach(() => writeSubscriptions({ model: {}, auth: {} }));
afterEach(() => {
  globalThis.fetch = realFetch;
});

describe("model source", () => {
  it("uses the Owlpin account when it is the only sign-in", async () => {
    writeSubscriptions({ model: {}, auth: {}, owlpin: owlpin() });
    expect(await resolveActive()).toMatchObject({ id: "owlpin", model: "glm-4.7-flash" });
  });

  it("prefers the Owlpin account when nothing was chosen, and keeps an explicit subscription choice", async () => {
    writeSubscriptions({ model: { workbuddy: "glm-5.3" }, auth: { workbuddy }, owlpin: owlpin() });
    expect((await resolveActive()).id).toBe("owlpin");
    writeSubscriptions({ active: "workbuddy", model: { workbuddy: "glm-5.3" }, auth: { workbuddy }, owlpin: owlpin() });
    expect(await resolveActive()).toMatchObject({ id: "workbuddy", model: "glm-5.3" });
  });

  it("says the sign-in expired instead of switching to a subscription", async () => {
    writeSubscriptions({ active: "owlpin", model: { workbuddy: "glm-5.3" }, auth: { workbuddy }, owlpin: owlpin(inDays(-1)) });
    await expect(resolveActive()).rejects.toThrow(/已过期/);
    writeSubscriptions({ model: {}, auth: {}, owlpin: owlpin(inDays(-1)) });
    await expect(resolveActive()).rejects.toThrow(/已过期/);
  });

  it("falls back to a signed-in subscription when the chosen Owlpin account signed out", async () => {
    writeSubscriptions({ active: "owlpin", model: { workbuddy: "glm-5.3" }, auth: { workbuddy } });
    expect((await resolveActive()).id).toBe("workbuddy");
  });

  it("calls the Owlpin proxy with the user's JWT", async () => {
    writeSubscriptions({ model: {}, auth: {}, owlpin: owlpin() });
    const calls = mockFetch(() =>
      new Response(
        [
          { id: "x", object: "chat.completion.chunk", created: 0, model: "glm-4.7-flash", choices: [{ index: 0, delta: { role: "assistant", content: "你好" } }] },
          { id: "x", object: "chat.completion.chunk", created: 0, model: "glm-4.7-flash", choices: [{ index: 0, delta: {}, finish_reason: "stop" }] },
        ]
          .map((c) => `data: ${JSON.stringify(c)}\n\n`)
          .join("") + "data: [DONE]\n\n",
        { headers: { "content-type": "text/event-stream" } },
      ),
    );
    const model = await createActiveModel(await resolveActive());
    // eve streams every model call
    const res = streamText({ model, prompt: "打个招呼" });
    expect(await res.text).toBe("你好");
    expect(calls[0].url).toBe("https://owlpin.test/api/llm/v1/chat/completions");
    expect(calls[0].headers.get("authorization")).toBe("JWT jwt-1");
    expect(calls[0].headers.get("x-owlpin-client")).toBe("doc-studio");
    expect(calls[0].body).toMatchObject({ model: "glm-4.7-flash", stream: true });
  });

  it("uses the paid model chosen in Settings, with the default context window", async () => {
    writeSubscriptions({ model: {}, auth: {}, owlpin: owlpin(), owlpinModel: PAID });
    const active = await resolveActive();
    expect(active).toMatchObject({ id: "owlpin", model: PAID, contextWindow: 128_000 });
    const calls = mockFetch(() => sseReply(PAID));
    expect(await streamText({ model: await createActiveModel(active), prompt: "打个招呼" }).text).toBe("你好");
    expect(calls[0].body).toMatchObject({ model: PAID });
    // so the proxy's errors (402 out of credits, …) come back in Chinese
    expect(calls[0].headers.get("accept-language")).toBe("zh-CN");
  });

  it("treats an empty model as the free one (Settings testing the free model)", async () => {
    writeSubscriptions({ model: {}, auth: {}, owlpin: owlpin() });
    const calls = mockFetch(() => sseReply("glm-4.7-flash"));
    await streamText({ model: await createActiveModel({ id: "owlpin", model: "" }), prompt: "hi" }).text;
    expect(calls[0].body).toMatchObject({ model: "glm-4.7-flash" });
  });

  it("surfaces the proxy's message when the user is out of credits", async () => {
    writeSubscriptions({ model: {}, auth: {}, owlpin: owlpin(), owlpinModel: PAID });
    const message = "Doc Studio 积分用完了，兑换积分后才能继续使用付费模型";
    mockFetch(() => json({ error: { code: "INSUFFICIENT_NEURONS", message } }, 402));
    let error: unknown;
    const res = streamText({
      model: await createActiveModel(await resolveActive()),
      prompt: "hi",
      maxRetries: 0,
      // streaming reports the provider's error here (eve passes it on to the chat's error box)
      onError: ({ error: e }) => {
        error = e;
      },
    });
    await Promise.resolve(res.text).catch(() => {});
    expect((error as Error).message).toBe(message);
    expect((error as { statusCode?: number }).statusCode).toBe(402);
  });

  it("keeps the chosen Owlpin model in the file and drops it on logout", async () => {
    writeSubscriptions({ model: {}, auth: {}, owlpin: owlpin(), owlpinModel: PAID });
    expect(readSubscriptions().owlpinModel).toBe(PAID);
    account.logout();
    expect(readSubscriptions().owlpinModel).toBeUndefined();
  });
});

describe("paid models and Doc Studio credits", () => {
  beforeEach(() => writeSubscriptions({ model: {}, auth: {}, owlpin: owlpin() }));

  it("lists the paid models with short names", async () => {
    const calls = mockFetch(() => json({ object: "list", data: [{ id: PAID, object: "model" }, { id: "" }] }));
    expect(await account.listPaidModels()).toEqual([{ id: PAID, name: "llama-4-scout-17b-16e-instruct" }]);
    expect(calls[0]).toMatchObject({ url: "https://owlpin.test/api/llm/v1/models", method: "GET", body: undefined });
    expect(calls[0].headers.get("authorization")).toBe("JWT jwt-1");
    expect(calls[0].headers.get("x-owlpin-client")).toBe("doc-studio");
  });

  it("reads the balance", async () => {
    const calls = mockFetch(() => json({ neurons: -3 }));
    expect(await account.balance()).toEqual({ neurons: -3 });
    expect(calls[0]).toMatchObject({ url: "https://owlpin.test/api/llm/v1/balance", method: "GET" });
  });

  it("redeems a Doc Studio credit code, and tells an Ast credit code apart", async () => {
    let calls = mockFetch(() => json({ added: 50_000, kind: "neurons", neurons: 49_998 }));
    expect(await account.redeem("  OWL-AAAA-BBBB-CCCC ")).toEqual({ kind: "neurons", added: 50_000, balance: 49_998 });
    expect(calls[0]).toMatchObject({ url: "https://owlpin.test/api/credit-codes/redeem", method: "POST", body: { code: "OWL-AAAA-BBBB-CCCC" } });
    calls = mockFetch(() => json({ added: 20, credits: 25, kind: "credits" }));
    expect(await account.redeem("OWL-1111-2222-3333")).toEqual({ kind: "credits", added: 20, balance: 25 });
  });

  it("reports the server's message for a bad code, and needs a code", async () => {
    mockFetch(() => json({ error: { code: "BAD_USER_INPUT", message: "无效或已使用的兑换码" } }, 400));
    await expect(account.redeem("OWL-XXXX")).rejects.toThrow("无效或已使用的兑换码");
    await expect(account.redeem("  ")).rejects.toThrow("请输入兑换码");
  });

  it("drops a sign-in the server no longer accepts", async () => {
    mockFetch(() => json({ error: { code: "UNAUTHENTICATED", message: "请先登录" } }, 401));
    await expect(account.balance()).rejects.toThrow(/重新登录/);
    expect(readSubscriptions().owlpin).toBeUndefined();
  });

  it("reads the last three months of credit history, newest first", async () => {
    const calls = mockFetch(() =>
      json({
        docs: [
          { id: "t3", createdAt: "2026-11-27T10:00:00.000Z", delta: -13, reason: "chat", model: PAID, inputTokens: 617, outputTokens: 7, partial: false },
          { id: "t2", createdAt: "2026-11-27T09:00:00.000Z", delta: -1, reason: "chat", model: PAID, inputTokens: 20, outputTokens: null, partial: true },
          { id: "t1", createdAt: "2026-11-26T10:00:00.000Z", delta: 50_000, reason: "redeem", model: null },
          { id: "bad", createdAt: "2026-11-26T09:00:00.000Z", delta: 1, reason: "unknown" },
        ],
        hasNextPage: true,
        page: 2,
        since: "2026-08-29T10:00:00.000Z",
      }),
    );
    expect(await account.creditHistory(2)).toEqual({
      entries: [
        { id: "t3", at: "2026-11-27T10:00:00.000Z", delta: -13, reason: "chat", model: "llama-4-scout-17b-16e-instruct", inputTokens: 617, outputTokens: 7, partial: false },
        { id: "t2", at: "2026-11-27T09:00:00.000Z", delta: -1, reason: "chat", model: "llama-4-scout-17b-16e-instruct", inputTokens: 20, partial: true },
        { id: "t1", at: "2026-11-26T10:00:00.000Z", delta: 50_000, reason: "redeem", partial: false },
      ],
      hasNextPage: true,
      page: 2,
      since: "2026-08-29T10:00:00.000Z",
    });
    expect(calls[0]).toMatchObject({ url: "https://owlpin.test/api/neuron-transactions/mine?page=2&limit=30", method: "GET" });
    expect(calls[0].headers.get("authorization")).toBe("JWT jwt-1");
  });

  it("asks for the first page by default", async () => {
    const calls = mockFetch(() => json({ docs: [], hasNextPage: false, page: 1 }));
    expect(await account.creditHistory()).toEqual({ entries: [], hasNextPage: false, page: 1 });
    expect(calls[0].url).toBe("https://owlpin.test/api/neuron-transactions/mine?page=1&limit=30");
  });

  it("needs a signed-in, unexpired account", async () => {
    writeSubscriptions({ model: {}, auth: {} });
    await expect(account.balance()).rejects.toThrow(/请先登录/);
    writeSubscriptions({ model: {}, auth: {}, owlpin: owlpin(inDays(-1)) });
    await expect(account.listPaidModels()).rejects.toThrow(/已过期/);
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

  it("opens the doc-studio page with PKCE and swaps the code for the JWT", async () => {
    const { login, page, q, back } = await begin();
    expect(page.origin + page.pathname).toBe("https://owlpin.test/oauth/doc-studio");
    expect(q).toMatchObject({ response_type: "code", client_id: "doc-studio", scope: "account", code_challenge_method: "S256" });
    expect(q.redirect_uri).toMatch(/^http:\/\/127\.0\.0\.1:\d+\/callback$/);

    const calls = mockFetch(() => json({ token: "jwt-new", exp: inDays(30), user: { id: 9, email: "new@b.cn", name: "新用户" } }));
    const res = await back({ code: "the-code", state: q.state });
    expect(res.status).toBe(200);
    expect(await res.text()).toContain("登录成功");
    await login.done;

    expect(calls[0].url).toBe("https://owlpin.test/api/oauth/token");
    expect(calls[0].headers.get("x-owlpin-client")).toBe("doc-studio");
    expect(calls[0].body).toMatchObject({ grant_type: "authorization_code", code: "the-code", redirect_uri: q.redirect_uri, client_id: "doc-studio" });
    const { createHash } = await import("node:crypto");
    expect(createHash("sha256").update(calls[0].body.code_verifier).digest("base64url")).toBe(q.code_challenge);

    const s = readSubscriptions();
    expect(s.owlpin).toMatchObject({ token: "jwt-new", user: { id: "9", email: "new@b.cn", name: "新用户" } });
    expect(s.active).toBe("owlpin");
  });

  it("takes over from a chosen subscription: signing in asks for the Owlpin model", async () => {
    writeSubscriptions({ active: "workbuddy", model: {}, auth: { workbuddy } });
    const { login, q, back } = await begin();
    mockFetch(() => json({ token: "jwt-2", exp: inDays(30), user: { id: 1, email: "a@b.cn" } }));
    await back({ code: "c", state: q.state });
    await login.done;
    expect((await resolveActive()).id).toBe("owlpin");
  });

  it("ignores a callback with the wrong state and keeps waiting", async () => {
    const { login, q, back } = await begin();
    const calls = mockFetch(() => json({ token: "jwt-3", exp: inDays(30), user: { id: 1, email: "a@b.cn" } }));
    expect((await back({ code: "forged", state: "nope" })).status).toBe(400);
    expect(calls).toHaveLength(0);
    await back({ code: "c", state: q.state });
    await expect(login.done).resolves.toMatchObject({ token: "jwt-3" });
  });

  it("reports a denied sign-in and the server's error, saving nothing", async () => {
    const denied = await begin();
    await denied.back({ error: "access_denied", state: denied.q.state });
    await expect(denied.login.done).rejects.toThrow("已取消登录");

    const failed = await begin();
    mockFetch(() => json({ error: "invalid_grant", error_description: "code expired" }, 400));
    await failed.back({ code: "old", state: failed.q.state });
    await expect(failed.login.done).rejects.toThrow("code expired");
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

  it("ignores a malformed Owlpin record", async () => {
    const { writeFileSync } = await import("node:fs");
    writeFileSync(process.env.DOC_STUDIO_SUBSCRIPTIONS!, JSON.stringify({ active: "owlpin", owlpin: { token: "x", exp: 1 } }));
    expect(readSubscriptions().owlpin).toBeUndefined();
    await expect(resolveActive()).rejects.toThrow(/登录 Owlpin 账号/);
  });

  it("logs out and clears the source", () => {
    writeSubscriptions({ active: "owlpin", model: {}, auth: {}, owlpin: owlpin() });
    account.logout();
    const after = readSubscriptions();
    expect(after.active).toBeUndefined();
    expect(after.owlpin).toBeUndefined();
  });
});

describe("renewal at startup", () => {
  it("leaves a fresh token alone", async () => {
    writeSubscriptions({ model: {}, auth: {}, owlpin: owlpin(inDays(20)) });
    const calls = mockFetch(() => json({}));
    expect(await account.refreshIfNeeded()).toBe("none");
    expect(calls).toHaveLength(0);
  });

  it("renews a token that lapses within a week", async () => {
    writeSubscriptions({ model: {}, auth: {}, owlpin: owlpin(inDays(3)) });
    const calls = mockFetch(() => json({ refreshedToken: "jwt-renewed", exp: inDays(30), user: { id: 7, email: "a@b.cn" } }));
    expect(await account.refreshIfNeeded()).toBe("renewed");
    expect(calls[0].url).toBe("https://owlpin.test/api/users/refresh-token");
    expect(calls[0].headers.get("authorization")).toBe("JWT jwt-1");
    expect(readSubscriptions().owlpin?.token).toBe("jwt-renewed");
  });

  it("keeps the stored account when the renewal leaves out user fields", async () => {
    writeSubscriptions({ model: {}, auth: {}, owlpin: { ...owlpin(inDays(3)), user: { id: "7", email: "a@b.cn", name: "张三" } } });
    mockFetch(() => json({ refreshedToken: "jwt-renewed", exp: inDays(30), user: { id: 7 } }));
    expect(await account.refreshIfNeeded()).toBe("renewed");
    expect(readSubscriptions().owlpin?.user).toEqual({ id: "7", email: "a@b.cn", name: "张三" });
  });

  it("signs out when the server rejects the token, but not on a network error", async () => {
    writeSubscriptions({ active: "owlpin", model: {}, auth: {}, owlpin: owlpin(inDays(3)) });
    globalThis.fetch = vi.fn(async () => {
      throw new Error("offline");
    }) as typeof fetch;
    expect(await account.refreshIfNeeded()).toBe("none");
    expect(readSubscriptions().owlpin).toBeDefined();
    mockFetch(() => json({ errors: [{ message: "Unauthorized" }] }, 401));
    expect(await account.refreshIfNeeded()).toBe("signed-out");
    const after = readSubscriptions();
    expect(after.active).toBeUndefined();
    expect(after.owlpin).toBeUndefined();
  });
});
