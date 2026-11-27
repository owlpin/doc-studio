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

type Call = { url: string; headers: Headers; body: any };
function mockFetch(handler: (c: Call) => Response) {
  const calls: Call[] = [];
  globalThis.fetch = vi.fn(async (input: RequestInfo | URL, init?: RequestInit) => {
    const c = { url: String(input), headers: new Headers(init?.headers), body: init?.body ? JSON.parse(String(init.body)) : undefined };
    calls.push(c);
    return handler(c);
  }) as typeof fetch;
  return calls;
}
const json = (body: unknown, status = 200) => new Response(JSON.stringify(body), { status, headers: { "content-type": "application/json" } });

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
});

describe("Owlpin sign-in", () => {
  it("signs in with an email code and becomes the model source", async () => {
    const calls = mockFetch(() => json({ token: "jwt-new", exp: inDays(30), user: { id: 9, email: "new@b.cn", name: "新用户" } }));
    await account.loginWithCode(" new@b.cn ", "123456");
    expect(calls[0].url).toBe("https://owlpin.test/api/users/login-code");
    expect(calls[0].body).toEqual({ email: "new@b.cn", code: "123456" });
    const s = readSubscriptions();
    expect(s.owlpin).toMatchObject({ token: "jwt-new", user: { id: "9", email: "new@b.cn", name: "新用户" } });
    expect(s.active).toBe("owlpin");
  });

  it("takes over from a chosen subscription: signing in asks for the free model", async () => {
    writeSubscriptions({ active: "workbuddy", model: {}, auth: { workbuddy } });
    mockFetch(() => json({ token: "jwt-2", exp: inDays(30), user: { id: 1, email: "a@b.cn" } }));
    await account.loginWithPassword("a@b.cn", "secret123");
    expect(readSubscriptions().active).toBe("owlpin");
    expect((await resolveActive()).id).toBe("owlpin");
  });

  it("ignores a malformed Owlpin record", async () => {
    const { writeFileSync } = await import("node:fs");
    writeFileSync(process.env.DOC_STUDIO_SUBSCRIPTIONS!, JSON.stringify({ active: "owlpin", owlpin: { token: "x", exp: 1 } }));
    expect(readSubscriptions().owlpin).toBeUndefined();
    await expect(resolveActive()).rejects.toThrow(/登录 Owlpin 账号/);
  });

  it("shows the server's message for custom and built-in errors", async () => {
    mockFetch(() => json({ error: { code: "BAD_USER_INPUT", message: "验证码错误" } }, 400));
    await expect(account.loginWithCode("a@b.cn", "000000")).rejects.toThrow("验证码错误");
    mockFetch(() => json({ errors: [{ message: "The email or password provided is incorrect." }] }, 401));
    await expect(account.loginWithPassword("a@b.cn", "x")).rejects.toThrow(/incorrect/);
    expect(readSubscriptions().owlpin).toBeUndefined();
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
