import type { LanguageModelV4 } from "@ai-sdk/provider";
import type { OwlpinAuth } from "./subscriptions/store";
import { timedFetch } from "./timed-fetch";

/**
 * The Owlpin account (cn-owlpin-payload). Signed-in users chat with GLM-4.7-Flash through the OpenAI-compatible
 * proxy (`/api/llm/v1/chat/completions`, served in China by cn-owlpin-chat) while their Doc Studio pass
 * (周卡 / 月卡, redeemed from codes; new accounts get a short trial) is active: `/api/llm/v1/pass`. The backend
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

export const OWLPIN_LABEL = "云鸮小助账号";

/**
 * The Owlpin account's model. The chat service picks the real model (GLM-4.7-Flash first, a relay's model when it's
 * busy) and ignores `id`, so the app only ever shows "Auto".
 */
export const OWLPIN_MODEL = { id: "glm-4.7-flash", name: "Auto", contextWindow: 128_000 } as const;

/** Treat a sign-in as expired a minute early, so a request doesn't start with a token about to lapse. */
export function owlpinExpired(auth: Pick<OwlpinAuth, "exp">, now = Date.now()): boolean {
  return !auth.exp || auth.exp * 1000 - 60_000 <= now;
}

/**
 * An AI SDK model through the Owlpin proxy, authenticated as the signed-in user. `Accept-Language` makes the
 * proxy's errors (402 no active pass, 429 busy, …) come back in Chinese; the AI SDK surfaces their `error.message`.
 */
export async function createOwlpinModel(auth: OwlpinAuth): Promise<LanguageModelV4> {
  const { createOpenAICompatible } = await import("@ai-sdk/openai-compatible");
  // The provider name is our own, so eve attaches no vendor tools (web_search) to it.
  return createOpenAICompatible({
    name: "owlpin",
    baseURL: `${owlpinApiBase()}/api/llm/v1`,
    headers: { Authorization: `JWT ${auth.token}`, "X-Owlpin-Client": OWLPIN_CLIENT, "Accept-Language": "zh-CN" },
    includeUsage: true,
    fetch: timedFetch(),
  })(OWLPIN_MODEL.id) as LanguageModelV4;
}
