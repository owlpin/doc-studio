import { generateText } from "ai";
import { statSync } from "node:fs";
import path from "node:path";
import { afterEach, describe, expect, it, vi } from "vitest";
import { tmpDir } from "./helpers";

const dir = await tmpDir();
process.env.DOC_STUDIO_SUBSCRIPTIONS = path.join(dir, "subscriptions.json");

const { readSubscriptions, updateSubscriptions, writeSubscriptions } = await import("../agent/lib/subscriptions/store");
const { collect, createActiveModel, resolveActive, accountName } = await import("../agent/lib/subscriptions/host");

const realFetch = globalThis.fetch;
afterEach(() => {
  globalThis.fetch = realFetch;
});

function sse(chunks: unknown[]) {
  const body = chunks.map((c) => `data: ${JSON.stringify(c)}\n\n`).join("") + "data: [DONE]\n\n";
  return new Response(body, { status: 200, headers: { "content-type": "text/event-stream" } });
}

describe("subscription store", () => {
  it("updates under a lock that is released, and takes over a stale one", async () => {
    const { mkdirSync, existsSync, utimesSync } = await import("node:fs");
    const file = path.join(dir, "locked.json");
    updateSubscriptions((s) => void (s.model.workbuddy = "a"), file);
    expect(existsSync(`${file}.lock`)).toBe(false);
    // Left by a process that died holding it.
    mkdirSync(`${file}.lock`);
    const old = new Date(Date.now() - 60_000);
    utimesSync(`${file}.lock`, old, old);
    updateSubscriptions((s) => void (s.model.workbuddy = "b"), file);
    expect(readSubscriptions(file).model.workbuddy).toBe("b");
    expect(existsSync(`${file}.lock`)).toBe(false);
  });

  it("starts empty, writes 0600, and requires a sign-in", async () => {
    expect(readSubscriptions()).toEqual({ model: {}, auth: {} });
    await expect(resolveActive()).rejects.toThrow(/添加官方 API Key/);
    writeSubscriptions({ model: {}, auth: {} });
    expect(statSync(process.env.DOC_STUDIO_SUBSCRIPTIONS!).mode & 0o777).toBe(0o600);
  });

  it("names the account from the plugin's sign-in", () => {
    expect(accountName({ type: "oauth", accountId: "张三 · 团队" })).toBe("张三 · 团队");
    expect(accountName({ type: "oauth", uid: "u1" })).toBe("u1");
    expect(accountName(undefined)).toBeUndefined();
  });
});

describe("streamed generate", () => {
  it("collects text, tool calls and the finish into one result", async () => {
    const usage = {
      inputTokens: { total: 3, noCache: 3, cacheRead: 0, cacheWrite: 0 },
      outputTokens: { total: 2, text: 2, reasoning: 0 },
    };
    const parts = [
      { type: "stream-start", warnings: [] },
      { type: "response-metadata", id: "r1", modelId: "m" },
      { type: "reasoning-start", id: "a" },
      { type: "reasoning-delta", id: "a", delta: "想" },
      { type: "text-start", id: "t" },
      { type: "text-delta", id: "t", delta: "你" },
      { type: "text-delta", id: "t", delta: "好" },
      { type: "text-end", id: "t" },
      { type: "tool-call", toolCallId: "c1", toolName: "excel_query", input: "{}" },
      { type: "finish", usage, finishReason: { unified: "tool-calls", raw: "tool_calls" } },
    ];
    const stream = new ReadableStream({
      start(c) {
        for (const p of parts) c.enqueue(p as never);
        c.close();
      },
    });
    const r = await collect(stream);
    expect(r.content).toEqual([
      { type: "reasoning", text: "想" },
      { type: "text", text: "你好" },
      { type: "tool-call", toolCallId: "c1", toolName: "excel_query", input: "{}" },
    ]);
    expect(r.finishReason.unified).toBe("tool-calls");
    expect(r.usage).toEqual(usage);
    expect(r.response?.id).toBe("r1");
  });

  it("throws a stream error", async () => {
    const stream = new ReadableStream({
      start(c) {
        c.enqueue({ type: "error", error: new Error("boom") } as never);
        c.close();
      },
    });
    await expect(collect(stream)).rejects.toThrow("boom");
  });
});

describe("WorkBuddy through its plugin", () => {
  it("signs a chat as WorkBuddy's client and serves generateText from the stream", async () => {
    updateSubscriptions((s) => {
      s.active = "workbuddy";
      s.model.workbuddy = "glm-5.3";
      s.auth.workbuddy = {
        type: "oauth",
        access: "acc-1",
        refresh: "ref-1",
        expires: Date.now() + 7 * 86400_000,
        uid: "u-1",
        domain: "",
        accountId: "测试账号",
      };
    });
    const chats: { url: string; headers: Headers; body: any }[] = [];
    globalThis.fetch = vi.fn(async (input: RequestInfo | URL, init?: RequestInit) => {
      const url = String(input instanceof Request ? input.url : input);
      if (url.endsWith("/v2/chat/completions")) {
        let raw = init?.body as string | Uint8Array;
        if (typeof raw !== "string") {
          const { gunzipSync } = await import("node:zlib");
          raw = gunzipSync(raw as Uint8Array).toString("utf8");
        }
        chats.push({ url, headers: new Headers(init?.headers), body: JSON.parse(raw) });
        return sse([
          { id: "x", object: "chat.completion.chunk", created: 0, model: "glm-5.3", choices: [{ index: 0, delta: { role: "assistant", content: "你好" } }] },
          { id: "x", object: "chat.completion.chunk", created: 0, model: "glm-5.3", choices: [{ index: 0, delta: {}, finish_reason: "stop" }] },
        ]);
      }
      // the plugin's side calls (model config, reports): not needed here
      return new Response(JSON.stringify({ code: 0, data: {} }), { status: 200, headers: { "content-type": "application/json" } });
    }) as typeof fetch;

    const active = await resolveActive();
    expect(active).toMatchObject({ id: "workbuddy", model: "glm-5.3" });
    const model = await createActiveModel(active);
    const res = await generateText({ model, system: "你是助手", prompt: "打个招呼" });
    expect(res.text).toBe("你好");

    expect(chats).toHaveLength(1);
    const [chat] = chats;
    expect(chat.url).toBe("https://copilot.tencent.com/v2/chat/completions");
    expect(chat.headers.get("authorization")).toBe("Bearer acc-1");
    expect(chat.headers.get("x-user-id")).toBe("u-1");
    expect(chat.headers.get("user-agent")).toMatch(/^WorkBuddy\//);
    expect(chat.body.stream).toBe(true);
    expect(chat.body.model).toBe("glm-5.3");
    expect(chat.body.messages[0].role).toBe("system");
  });
});
