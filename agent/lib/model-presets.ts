/** Provider presets shown in Settings. Pure data: shared by the agent, Electron main and the renderer. */

export type ProviderKind = "anthropic" | "openai" | "openai-compatible" | "google";

export type ProviderPreset = {
  id: string;
  label: string;
  group: "official" | "china" | "relay" | "local";
  kind: ProviderKind;
  /** Prefilled Base URL; empty means the SDK default. */
  baseURL: string;
  /** A Base URL must be entered (relays / custom endpoints). */
  requiresBaseURL?: boolean;
  needsKey: boolean;
  defaultModel: string;
  contextWindow: number;
  hint?: string;
};

export const PRESETS: ProviderPreset[] = [
  { id: "anthropic", label: "Anthropic", group: "official", kind: "anthropic", baseURL: "", needsKey: true, defaultModel: "claude-sonnet-5", contextWindow: 200_000 },
  { id: "openai", label: "OpenAI", group: "official", kind: "openai", baseURL: "", needsKey: true, defaultModel: "gpt-6-luna-fast", contextWindow: 128_000 },
  { id: "google", label: "Google Gemini", group: "official", kind: "google", baseURL: "", needsKey: true, defaultModel: "gemini-2.5-flash", contextWindow: 1_000_000 },
  { id: "deepseek", label: "DeepSeek", group: "china", kind: "openai-compatible", baseURL: "https://api.deepseek.com/v1", needsKey: true, defaultModel: "deepseek-chat", contextWindow: 64_000 },
  { id: "qwen", label: "通义千问（阿里云百炼）", group: "china", kind: "openai-compatible", baseURL: "https://dashscope.aliyuncs.com/compatible-mode/v1", needsKey: true, defaultModel: "qwen-plus", contextWindow: 128_000 },
  { id: "moonshot", label: "Kimi（月之暗面）", group: "china", kind: "openai-compatible", baseURL: "https://api.moonshot.cn/v1", needsKey: true, defaultModel: "kimi-latest", contextWindow: 128_000 },
  { id: "zhipu", label: "智谱 GLM", group: "china", kind: "openai-compatible", baseURL: "https://open.bigmodel.cn/api/paas/v4", needsKey: true, defaultModel: "glm-4-plus", contextWindow: 128_000 },
  { id: "openrouter", label: "OpenRouter", group: "relay", kind: "openai-compatible", baseURL: "https://openrouter.ai/api/v1", needsKey: true, defaultModel: "anthropic/claude-sonnet-5", contextWindow: 200_000 },
  {
    id: "relay-anthropic",
    label: "中转站（Anthropic 格式）",
    group: "relay",
    kind: "anthropic",
    baseURL: "",
    requiresBaseURL: true,
    needsKey: true,
    defaultModel: "claude-sonnet-5",
    contextWindow: 200_000,
    hint: "填写中转站提供的 Anthropic 兼容地址，通常以 /v1 结尾，如 https://relay.example.com/v1",
  },
  {
    id: "relay-openai",
    label: "中转站 / 自定义（OpenAI 格式）",
    group: "relay",
    kind: "openai-compatible",
    baseURL: "",
    requiresBaseURL: true,
    needsKey: true,
    defaultModel: "",
    contextWindow: 128_000,
    hint: "任何兼容 OpenAI Chat Completions 的服务（中转站、vLLM、One API 等），地址通常以 /v1 结尾",
  },
  { id: "ollama", label: "Ollama（本地）", group: "local", kind: "openai-compatible", baseURL: "http://localhost:11434/v1", needsKey: false, defaultModel: "qwen3", contextWindow: 64_000, hint: "需先运行 ollama serve，并选择支持工具调用的模型" },
];

export const GROUP_LABEL: Record<ProviderPreset["group"], string> = {
  official: "官方",
  china: "国内模型",
  relay: "中转 / 聚合",
  local: "本地",
};

export function presetById(id: string): ProviderPreset | undefined {
  return PRESETS.find((p) => p.id === id);
}
