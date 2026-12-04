import { generateText } from "ai";
import path from "node:path";
import { afterEach, beforeEach, describe, expect, it } from "vitest";
import { tmpDir } from "./helpers";

const dir = await tmpDir();
process.env.DOC_STUDIO_SUBSCRIPTIONS = path.join(dir, "subscriptions.json");
process.env.DOC_STUDIO_HOME = dir;
delete process.env.DOC_STUDIO_KEY_BROKER;
delete process.env.DOC_STUDIO_KEY_TOKEN;

const { readSubscriptions, writeSubscriptions } = await import("../agent/lib/subscriptions/store");
const { createActiveModel, listApiModels, resolveActive } = await import("../agent/lib/subscriptions/host");
const { apiKeyFor, setApiKeyResolver } = await import("../agent/lib/subscriptions/api-keys");
const { keyHint, normalizeBaseURL, redactKey } = await import("../agent/lib/subscriptions/api-providers");
const { brokerResponse } = await import("../electron/key-broker");

const realFetch = globalThis.fetch;
afterEach(() => {
  globalThis.fetch = realFetch;
  setApiKeyResolver(undefined);
});

const profile = (over: Record<string, unknown> = {}) => ({
  id: "api_abc123",
  provider: "deepseek" as const,
  name: "DeepSeek",
  baseURL: "https://api.deepseek.com/v1",
  model: "deepseek-v4-flash",
  keyHint: "sk-…1234",
  keyVersion: 1,
  ...over,
});

beforeEach(() => writeSubscriptions({ model: {}, auth: {} }));

describe("official API profiles", () => {
  it("keeps well-formed profiles and drops the rest", () => {
    writeSubscriptions({ model: {}, auth: {}, apis: [profile(), { ...profile(), id: "bad" }, { ...profile(), id: "api_zzz999", baseURL: "ftp://x" }] as never });
    expect(readSubscriptions().apis?.map((a) => a.id)).toEqual(["api_abc123"]);
  });

  it("uses the chosen API, with the preset's context window", async () => {
    writeSubscriptions({ model: {}, auth: {}, active: "api:api_abc123", apis: [profile()] });
    expect(await resolveActive()).toEqual({ id: "api:api_abc123", label: "DeepSeek", model: "deepseek-v4-flash", contextWindow: 1_000_000 });
    writeSubscriptions({ model: {}, auth: {}, active: "api:api_abc123", apis: [profile({ contextWindow: 64_000 })] });
    expect((await resolveActive()).contextWindow).toBe(64_000);
  });

  it("falls back to the first API when nothing else is signed in, and says when no model is chosen", async () => {
    writeSubscriptions({ model: {}, auth: {}, active: "api:api_gone00", apis: [profile()] });
    expect((await resolveActive()).id).toBe("api:api_abc123");
    writeSubscriptions({ model: {}, auth: {}, active: "api:api_abc123", apis: [profile({ model: undefined })] });
    await expect(resolveActive()).rejects.toThrow(/还没有选择模型/);
  });

  it("calls the vendor's chat endpoint with the key from the resolver", async () => {
    writeSubscriptions({ model: {}, auth: {}, active: "api:api_abc123", apis: [profile()] });
    setApiKeyResolver(async () => "sk-secret-1234");
    let seen: { url: string; auth: string | null; model?: string } | undefined;
    globalThis.fetch = (async (url: string, init: RequestInit) => {
      seen = { url: String(url), auth: new Headers(init.headers).get("authorization"), model: JSON.parse(String(init.body)).model };
      return Response.json({
        id: "1",
        object: "chat.completion",
        created: 0,
        model: "deepseek-v4-flash",
        choices: [{ index: 0, message: { role: "assistant", content: "你好" }, finish_reason: "stop" }],
      });
    }) as typeof fetch;
    const model = await createActiveModel(await resolveActive());
    const { text } = await generateText({ model, prompt: "hi" });
    expect(text).toBe("你好");
    expect(seen).toEqual({ url: "https://api.deepseek.com/v1/chat/completions", auth: "Bearer sk-secret-1234", model: "deepseek-v4-flash" });
  });

  it("caches a key until its version changes", async () => {
    let calls = 0;
    setApiKeyResolver(async () => `sk-${++calls}`);
    expect(await apiKeyFor(profile())).toBe("sk-1");
    expect(await apiKeyFor(profile())).toBe("sk-1");
    expect(await apiKeyFor(profile({ keyVersion: 2 }))).toBe("sk-2");
  });

  it("asks for the desktop app when there is no key broker", async () => {
    await expect(apiKeyFor(profile({ id: "api_nobrk1" }))).rejects.toThrow(/桌面应用/);
  });

  it("lists the vendor's models, falls back to the preset, and reports a bad key", async () => {
    globalThis.fetch = (async () => Response.json({ data: [{ id: "deepseek-v4-pro" }, { id: "deepseek-chat" }] })) as typeof fetch;
    expect((await listApiModels("deepseek", "https://api.deepseek.com/v1", "k")).map((m) => m.id)).toEqual(["deepseek-chat", "deepseek-v4-flash", "deepseek-v4-pro"]);
    globalThis.fetch = (async () => Response.json({ data: [{ id: "glm-5" }] })) as typeof fetch;
    const zhipu = (await listApiModels("zhipu", "https://open.bigmodel.cn/api/paas/v4", "k")).map((m) => m.id);
    expect(zhipu).toContain("glm-5");
    expect(zhipu).toContain("glm-4.7-flash");
    globalThis.fetch = (async () => new Response("down", { status: 500 })) as typeof fetch;
    expect((await listApiModels("deepseek", "https://api.deepseek.com/v1", "k")).length).toBeGreaterThan(0);
    await expect(listApiModels("custom", "https://x.test/v1", "k")).rejects.toThrow(/HTTP 500/);
    globalThis.fetch = (async () => new Response("no", { status: 401 })) as typeof fetch;
    await expect(listApiModels("deepseek", "https://api.deepseek.com/v1", "k")).rejects.toThrow(/API Key 无效/);
  });

  it("checks Base URLs and keeps keys out of messages", () => {
    expect(normalizeBaseURL(" https://api.x.com/v1/ ")).toBe("https://api.x.com/v1");
    expect(normalizeBaseURL("http://localhost:11434/v1")).toBe("http://localhost:11434/v1");
    expect(() => normalizeBaseURL("http://api.x.com/v1")).toThrow(/https/);
    expect(() => normalizeBaseURL("nope")).toThrow(/格式/);
    expect(keyHint("sk-abcdefgh1234")).toBe("sk-…1234");
    expect(redactKey("bad key sk-abcdefgh1234 (Bearer sk-abcdefgh1234)", "sk-abcdefgh1234")).toBe("bad key *** (Bearer ***)");
  });
});

describe("key broker", () => {
  const lookup = (id: string) => (id === "api_abc123" ? "sk-secret" : undefined);
  it("answers only with the token, and only for configured profiles", () => {
    expect(brokerResponse({ method: "GET", url: "/key/api_abc123", authorization: "Bearer t0k" }, "t0k", lookup)).toEqual({ status: 200, body: { key: "sk-secret" } });
    expect(brokerResponse({ method: "GET", url: "/key/api_abc123", authorization: "Bearer nope" }, "t0k", lookup).status).toBe(401);
    expect(brokerResponse({ method: "GET", url: "/key/api_abc123" }, "t0k", lookup).status).toBe(401);
    expect(brokerResponse({ method: "GET", url: "/key/api_other1", authorization: "Bearer t0k" }, "t0k", lookup).status).toBe(404);
    expect(brokerResponse({ method: "GET", url: "/key/../x", authorization: "Bearer t0k" }, "t0k", lookup).status).toBe(404);
    expect(brokerResponse({ method: "POST", url: "/key/api_abc123", authorization: "Bearer t0k" }, "t0k", lookup).status).toBe(404);
  });
});
