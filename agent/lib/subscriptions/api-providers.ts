import type { ApiProvider } from "./store";

/**
 * Official model APIs the user can add with their own API key. All of them speak the OpenAI Chat Completions
 * protocol (`/chat/completions`, `/models`). `models` is a starting list shown before the vendor's own list is
 * fetched (or when it can't be), and added to that list (vendors leave some models out of it, such as 智谱's free
 * flash ones); any model name can also be typed in.
 */
export type ApiProviderInfo = {
  id: ApiProvider;
  label: string;
  /** Empty for "custom": the user enters it. */
  baseURL: string;
  /** Where to create an API key. */
  homepage: string;
  models: { id: string; context?: number }[];
  /** Shown under the model field, e.g. that 豆包 takes an endpoint id. */
  hint?: string;
};

export const API_PROVIDER_INFO: readonly ApiProviderInfo[] = [
  {
    id: "deepseek",
    label: "DeepSeek",
    baseURL: "https://api.deepseek.com/v1",
    homepage: "https://platform.deepseek.com/api_keys",
    models: [
      { id: "deepseek-v4-flash", context: 1_000_000 },
      { id: "deepseek-v4-pro", context: 1_000_000 },
    ],
  },
  {
    id: "qwen",
    label: "通义千问（阿里云百炼）",
    baseURL: "https://dashscope.aliyuncs.com/compatible-mode/v1",
    homepage: "https://bailian.console.aliyun.com/?tab=model#/api-key",
    models: [
      { id: "qwen3.8-max", context: 1_000_000 },
      { id: "qwen3.7-plus", context: 1_000_000 },
      { id: "qwen-plus" },
    ],
  },
  {
    id: "kimi",
    label: "Kimi（月之暗面）",
    baseURL: "https://api.moonshot.cn/v1",
    homepage: "https://platform.moonshot.cn/console/api-keys",
    models: [
      { id: "kimi-k2.6", context: 256_000 },
      { id: "kimi-k2.7-code", context: 256_000 },
    ],
  },
  {
    id: "zhipu",
    label: "智谱 GLM",
    baseURL: "https://open.bigmodel.cn/api/paas/v4",
    homepage: "https://bigmodel.cn/usercenter/proj-mgmt/apikeys",
    models: [
      { id: "glm-5.2", context: 200_000 },
      { id: "glm-5.1", context: 200_000 },
      { id: "glm-5-turbo", context: 200_000 },
      // Free, but not in the vendor's /models list.
      { id: "glm-4.7-flash", context: 200_000 },
    ],
  },
  {
    id: "doubao",
    label: "豆包（火山方舟）",
    baseURL: "https://ark.cn-beijing.volces.com/api/v3",
    homepage: "https://console.volcengine.com/ark/region:ark+cn-beijing/apiKey",
    models: [],
    hint: "填写火山方舟中的模型名或推理接入点 ID（ep- 开头）",
  },
  {
    id: "custom",
    label: "自定义（OpenAI 兼容接口）",
    baseURL: "",
    homepage: "",
    models: [],
    hint: "任何兼容 OpenAI Chat Completions 的接口，Base URL 一般以 /v1 结尾",
  },
];

export function apiProviderInfo(id: ApiProvider): ApiProviderInfo {
  return API_PROVIDER_INFO.find((p) => p.id === id) ?? API_PROVIDER_INFO[API_PROVIDER_INFO.length - 1]!;
}

/**
 * A usable Base URL: https, or http only to this computer (a local model server). Trailing slashes are dropped.
 * Throws with a message for the user otherwise.
 */
export function normalizeBaseURL(input: string): string {
  const raw = input.trim().replace(/\/+$/, "");
  let url: URL;
  try {
    url = new URL(raw);
  } catch {
    throw new Error("Base URL 格式不正确，例如 https://api.example.com/v1");
  }
  const local = ["localhost", "127.0.0.1", "[::1]"].includes(url.hostname);
  if (url.protocol !== "https:" && !(url.protocol === "http:" && local)) {
    throw new Error("Base URL 必须是 https 地址（本机的模型服务可以用 http://localhost）");
  }
  if (url.username || url.password || url.search || url.hash) throw new Error("Base URL 不能包含账号、查询参数或 #");
  return raw;
}

/** The key as shown in the UI: `sk-…a1b2`. */
export function keyHint(key: string): string {
  const k = key.trim();
  if (k.length <= 8) return "…" + k.slice(-2);
  return `${k.slice(0, 3)}…${k.slice(-4)}`;
}

/** Remove the API key (and bearer tokens) from text that may be shown or logged, such as an error body. */
export function redactKey(text: string, key?: string): string {
  let out = text.replace(/Bearer\s+[A-Za-z0-9._~+/=-]{8,}/g, "Bearer ***");
  if (key && key.length >= 6) out = out.split(key).join("***");
  return out;
}
