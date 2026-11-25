import { generateText } from "ai";
import { statSync } from "node:fs";
import path from "node:path";
import { afterAll, beforeAll, describe, expect, it } from "vitest";
import { startFakeLlm } from "./fake-llm";
import { tmpDir } from "./helpers";

const dir = await tmpDir();
process.env.DOC_STUDIO_SETTINGS = path.join(dir, "settings.json");
// Isolate from a real config/defaults.json in the project (resolved from cwd otherwise).
process.env.DOC_STUDIO_DEFAULTS = path.join(dir, "no-defaults.json");
for (const k of ["ANTHROPIC_API_KEY", "DOC_STUDIO_PROVIDER", "DOC_STUDIO_BASE_URL", "DOC_STUDIO_API_KEY", "DOC_STUDIO_MODEL"]) delete process.env[k];

const { createLanguageModel, readSettings, resolveActiveModel, resolveProvider, writeSettings } = await import(
  "../agent/lib/model-config"
);
const { PRESETS } = await import("../agent/lib/model-presets");

let fake: Awaited<ReturnType<typeof startFakeLlm>>;
beforeAll(async () => (fake = await startFakeLlm("你好")));
afterAll(() => fake.close());

describe("model settings", () => {
  it("requires configuration, then resolves the active provider", () => {
    expect(() => resolveActiveModel()).toThrow(/尚未配置模型/);
    writeSettings({ activeProvider: "deepseek", providers: { deepseek: { apiKey: "sk-1" } } });
    expect(statSync(process.env.DOC_STUDIO_SETTINGS!).mode & 0o777).toBe(0o600);
    const r = resolveActiveModel();
    expect(r).toMatchObject({ kind: "openai-compatible", baseURL: "https://api.deepseek.com/v1", model: "deepseek-chat" });
    expect(readSettings().activeProvider).toBe("deepseek");
  });

  it("validates relay settings", () => {
    expect(() => resolveProvider("relay-openai", { apiKey: "k", model: "m" })).toThrow(/Base URL/);
    expect(() => resolveProvider("relay-openai", { apiKey: "k", baseURL: "relay.example.com", model: "m" })).toThrow(/http/);
    expect(() => resolveProvider("relay-openai", { baseURL: "https://x/v1", model: "m" })).toThrow(/API Key/);
    expect(() => resolveProvider("relay-openai", { apiKey: "k", baseURL: "https://x/v1" })).toThrow(/模型名称/);
    expect(resolveProvider("ollama", {}).apiKey).toBeUndefined(); // local, no key
    expect(resolveProvider("relay-anthropic", { apiKey: "k", baseURL: "https://x/v1/" }).baseURL).toBe("https://x/v1");
  });

  it("falls back to ANTHROPIC_API_KEY when nothing is active", () => {
    writeSettings({ providers: {} });
    process.env.ANTHROPIC_API_KEY = "sk-env";
    expect(resolveActiveModel()).toMatchObject({ providerId: "anthropic", source: "environment" });
    delete process.env.ANTHROPIC_API_KEY;
  });

  it("every preset builds a model instance", async () => {
    for (const p of PRESETS) {
      const r = resolveProvider(p.id, { apiKey: "k", baseURL: p.baseURL || "https://x/v1", model: p.defaultModel || "m" });
      const m = await createLanguageModel(r);
      expect(m.modelId).toBe(r.model);
    }
  });
});

describe("relays talk to the configured Base URL", () => {
  it("OpenAI-compatible relay", async () => {
    const m = await createLanguageModel(resolveProvider("relay-openai", { apiKey: "relay-key", baseURL: fake.baseURL, model: "gpt-x" }));
    const res = await generateText({ model: m, prompt: "hi" });
    expect(res.text).toBe("你好");
    const call = fake.calls.at(-1)!;
    expect(call.path).toBe("/v1/chat/completions");
    expect(call.auth).toBe("Bearer relay-key");
    expect(call.body.model).toBe("gpt-x");
  });

  it("Anthropic-format relay", async () => {
    const m = await createLanguageModel(resolveProvider("relay-anthropic", { apiKey: "ak", baseURL: fake.baseURL, model: "claude-x" }));
    const res = await generateText({ model: m, prompt: "hi" });
    expect(res.text).toBe("你好");
    const call = fake.calls.at(-1)!;
    expect(call.path).toBe("/v1/messages");
    expect(call.xApiKey).toBe("ak");
    expect(call.body.model).toBe("claude-x");
  });
});

describe("bundled defaults and env presets", () => {
  it("merges env < defaults.json < user settings field by field", async () => {
    const { writeFileSync } = await import("node:fs");
    const { effectiveSettings } = await import("../agent/lib/model-config");
    const defaultsPath = path.join(dir, "defaults.json");
    process.env.DOC_STUDIO_DEFAULTS = defaultsPath;
    writeSettings({ providers: {} });

    // env only
    process.env.DOC_STUDIO_PROVIDER = "relay-openai";
    process.env.DOC_STUDIO_BASE_URL = "https://env.example/v1";
    process.env.DOC_STUDIO_API_KEY = "env-key";
    process.env.DOC_STUDIO_MODEL = "env-model";
    expect(resolveActiveModel()).toMatchObject({ baseURL: "https://env.example/v1", apiKey: "env-key", model: "env-model" });

    // bundled defaults override env
    writeFileSync(
      defaultsPath,
      JSON.stringify({ activeProvider: "relay-openai", providers: { "relay-openai": { baseURL: fake.baseURL, apiKey: "preset-key", model: "preset-model" } } }),
    );
    expect(resolveActiveModel()).toMatchObject({ baseURL: fake.baseURL, apiKey: "preset-key", model: "preset-model" });

    // the user changes only the model; endpoint and key stay preset
    writeSettings({ providers: { "relay-openai": { model: "my-model", baseURL: "" } } });
    expect(resolveActiveModel()).toMatchObject({ baseURL: fake.baseURL, apiKey: "preset-key", model: "my-model" });
    expect(effectiveSettings().activeProvider).toBe("relay-openai");

    // the preset actually reaches the relay
    const m = await createLanguageModel(resolveActiveModel());
    expect((await generateText({ model: m, prompt: "hi" })).text).toBe("你好");
    expect(fake.calls.at(-1)!.auth).toBe("Bearer preset-key");

    // the user's own active provider wins
    writeSettings({ activeProvider: "deepseek", providers: { deepseek: { apiKey: "mine" } } });
    expect(resolveActiveModel().providerId).toBe("deepseek");

    for (const k of ["DOC_STUDIO_PROVIDER", "DOC_STUDIO_BASE_URL", "DOC_STUDIO_API_KEY", "DOC_STUDIO_MODEL"]) delete process.env[k];
  });

  it("reports a broken defaults.json instead of silently ignoring it", async () => {
    const { writeFileSync } = await import("node:fs");
    writeFileSync(process.env.DOC_STUDIO_DEFAULTS!, "{ not json");
    writeSettings({ providers: {} });
    expect(() => resolveActiveModel()).toThrow(/预置配置文件格式错误/);
  });
});
