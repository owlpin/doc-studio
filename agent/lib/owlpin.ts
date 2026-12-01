import type { LanguageModelV4 } from "@ai-sdk/provider";
import { readSubscriptions, type OwlpinAuth } from "./subscriptions/store";
import { timedFetch } from "./timed-fetch";

/**
 * The Owlpin account, served by Owlpin Gateway (cn-owlpin-gateway): users sign in with OAuth in the browser,
 * then chat through its OpenAI-compatible API (`/v1/chat/completions`), paying with credits. The app sends
 * model `auto`: the gateway picks the model (whichever its admin marked as the default), so the app only ever
 * shows "Auto". The gateway holds the upstream keys; the app only ever sends the user's access token.
 */

export const OWLPIN_DEFAULT_API = "https://gateway.owlpin.cn";

/**
 * Gateway base URL. Override with DOC_STUDIO_OWLPIN_API (e.g. http://localhost:3100 in development). The
 * access token goes to this address, so only https, or http to this computer (localhost / 127.0.0.1 / ::1),
 * is honoured; anything else falls back to the default.
 */
export function owlpinApiBase(): string {
  const override = process.env.DOC_STUDIO_OWLPIN_API?.trim();
  return (override && allowedApiBase(override) ? override : OWLPIN_DEFAULT_API).replace(/\/+$/, "");
}

function allowedApiBase(value: string): boolean {
  let url: URL;
  try {
    url = new URL(value);
  } catch {
    return false;
  }
  if (url.username || url.password) return false;
  if (url.protocol === "https:") return true;
  return url.protocol === "http:" && ["localhost", "127.0.0.1", "[::1]"].includes(url.hostname);
}

/** The OAuth client the gateway registers for this app. */
export const OWLPIN_OAUTH_CLIENT_ID = "doc-studio";

/** `model` scope calls the model, `account` reads the credit balance. */
export const OWLPIN_SCOPE = "model account";

export const OWLPIN_LABEL = "Owlpin Gateway 账号";

/**
 * The Owlpin account's model. `auto` lets the gateway choose; its default models have at least this context
 * window (the gateway's docs require 128K), which is what compaction plans for.
 */
export const OWLPIN_MODEL = { id: "auto", name: "Auto", contextWindow: 128_000 } as const;

/**
 * A sign-in that can no longer be used. The access token itself expires every hour and the main process
 * refreshes it; only a missing refresh token means the user must sign in again (a refresh the gateway rejects
 * removes the record altogether).
 */
export function owlpinExpired(auth: Pick<OwlpinAuth, "refresh">): boolean {
  return !auth.refresh;
}

/** Waiting for the main process to refresh: how long, and how often the file is re-read. */
const REFRESH_WAIT_MS = 5_000;
const REFRESH_POLL_MS = 250;

/** The gateway holds the response until the model's first words, and may try a few upstreams before that. */
const OWLPIN_FIRST_BYTE_MS = 180_000;

/**
 * Sends the current access token and, on a 401, waits briefly for the main process to put a refreshed one in
 * the subscriptions file, then retries once. This process never refreshes itself: refresh tokens rotate, and
 * two processes refreshing at once would replay one and get the whole session revoked.
 */
export function owlpinFetch(
  initial: OwlpinAuth,
  base: typeof fetch = fetch,
  { waitMs = REFRESH_WAIT_MS, pollMs = REFRESH_POLL_MS }: { waitMs?: number; pollMs?: number } = {},
): typeof fetch {
  let access = initial.access;
  const send = (input: Parameters<typeof fetch>[0], init: RequestInit | undefined, token: string) => {
    const headers = new Headers(init?.headers);
    headers.set("Authorization", `Bearer ${token}`);
    return base(input, { ...init, headers });
  };
  return async (input, init) => {
    // An access token that already lapsed (the machine slept, say): give the main process a moment first.
    const current = readSubscriptions().owlpin;
    if (current?.access && current.access !== access) access = current.access;
    else if (current && current.expires <= Date.now()) access = (await newerAccess(access, waitMs, pollMs)) ?? access;

    const res = await send(input, init, access);
    if (res.status !== 401) return res;
    const fresh = await newerAccess(access, waitMs, pollMs);
    if (!fresh) return res;
    await res.body?.cancel().catch(() => {});
    access = fresh;
    return send(input, init, fresh);
  };
}

/** A different access token than `old` once the main process has written one, or null after `waitMs`. */
async function newerAccess(old: string, waitMs: number, pollMs: number): Promise<string | null> {
  const deadline = Date.now() + waitMs;
  for (;;) {
    const auth = readSubscriptions().owlpin;
    if (auth?.access && auth.access !== old) return auth.access;
    if (!auth || Date.now() >= deadline) return null;
    await new Promise((r) => setTimeout(r, pollMs));
  }
}

/** An AI SDK model through Owlpin Gateway, authenticated as the signed-in user. */
export async function createOwlpinModel(auth: OwlpinAuth): Promise<LanguageModelV4> {
  const { createOpenAICompatible } = await import("@ai-sdk/openai-compatible");
  // The provider name is our own, so eve attaches no vendor tools (web_search) to it.
  return createOpenAICompatible({
    name: "owlpin",
    baseURL: `${owlpinApiBase()}/v1`,
    includeUsage: true,
    fetch: timedFetch(owlpinFetch(auth), { firstByteMs: OWLPIN_FIRST_BYTE_MS }),
  })(OWLPIN_MODEL.id) as LanguageModelV4;
}
