import type { LanguageModelV4 } from "@ai-sdk/provider";
import type { OwlpinAuth } from "./subscriptions/store";
import { timedFetch } from "./timed-fetch";

/**
 * The Owlpin account (cn-owlpin-payload). Signed-in users chat through the backend's OpenAI-compatible
 * proxy (`/api/llm/v1/chat/completions`): the free GLM-4.7-Flash, or paid models (Cloudflare Workers AI)
 * billed in Doc Studio credits (`/api/llm/v1/models`, `/api/llm/v1/balance`, redeem codes). The backend
 * holds the model keys; the app only ever sends the user's JWT.
 */

/** Backend base URL. Override with DOC_STUDIO_OWLPIN_API (e.g. http://localhost:6543 in development). */
export function owlpinApiBase(): string {
  return (process.env.DOC_STUDIO_OWLPIN_API?.trim() || "https://payload.owlpin.cn").replace(/\/+$/, "");
}

/** Sent with every request so the backend can tell where a sign-up or call came from. */
export const OWLPIN_CLIENT = "doc-studio";

/** The OAuth client the backend registers for this app (its browser sign-in page is /oauth/doc-studio). */
export const OWLPIN_OAUTH_CLIENT_ID = "doc-studio";

export const OWLPIN_LABEL = "Owlpin 账号";

export const FREE_MODEL = { id: "glm-4.7-flash", name: "GLM-4.7-Flash", contextWindow: 128_000 } as const;

/** Treat a sign-in as expired a minute early, so a request doesn't start with a token about to lapse. */
export function owlpinExpired(auth: Pick<OwlpinAuth, "exp">, now = Date.now()): boolean {
  return !auth.exp || auth.exp * 1000 - 60_000 <= now;
}

/** Whether an Owlpin model id is the free model (unset counts as free). */
export function isFreeOwlpinModel(id: string | undefined): boolean {
  return !id || id === FREE_MODEL.id;
}

/** A short display name: the free model's name, or the last segment of a paid id (`@cf/meta/llama-4-scout` → `llama-4-scout`). */
export function owlpinModelName(id: string | undefined): string {
  if (isFreeOwlpinModel(id)) return FREE_MODEL.name;
  return id!.split("/").filter(Boolean).pop() ?? id!;
}

/**
 * An AI SDK model through the Owlpin proxy, authenticated as the signed-in user: the free model (served by the
 * in-China chat service, no credits) or a paid model (Cloudflare Workers AI, billed in Doc Studio credits).
 * `Accept-Language` makes the proxy's errors (402 out of credits, 429 busy, …) come back in Chinese; the AI SDK
 * surfaces their `error.message`.
 */
export async function createOwlpinModel(auth: OwlpinAuth, modelId: string = FREE_MODEL.id): Promise<LanguageModelV4> {
  const { createOpenAICompatible } = await import("@ai-sdk/openai-compatible");
  // The provider name is our own, so eve attaches no vendor tools (web_search) to it.
  return createOpenAICompatible({
    name: "owlpin",
    baseURL: `${owlpinApiBase()}/api/llm/v1`,
    headers: { Authorization: `JWT ${auth.token}`, "X-Owlpin-Client": OWLPIN_CLIENT, "Accept-Language": "zh-CN" },
    includeUsage: true,
    fetch: timedFetch(),
  })(modelId) as LanguageModelV4;
}
