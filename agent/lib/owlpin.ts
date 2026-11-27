import type { LanguageModelV4 } from "@ai-sdk/provider";
import type { OwlpinAuth } from "./subscriptions/store";

/**
 * The Owlpin account (cn-owlpin-payload). Signed-in users chat with the free GLM-4.7-Flash
 * through the backend's OpenAI-compatible proxy (`/api/llm/v1/chat/completions`), which holds
 * the Zhipu keys; the app only ever sends the user's JWT.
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

/** An AI SDK model for the free model, authenticated as the signed-in user. */
export async function createOwlpinModel(auth: OwlpinAuth): Promise<LanguageModelV4> {
  const { createOpenAICompatible } = await import("@ai-sdk/openai-compatible");
  // The provider name is our own, so eve attaches no vendor tools (web_search) to it.
  return createOpenAICompatible({
    name: "owlpin",
    baseURL: `${owlpinApiBase()}/api/llm/v1`,
    headers: { Authorization: `JWT ${auth.token}`, "X-Owlpin-Client": OWLPIN_CLIENT },
    includeUsage: true,
  })(FREE_MODEL.id) as LanguageModelV4;
}
