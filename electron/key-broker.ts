import { timingSafeEqual } from "node:crypto";

/**
 * The loopback endpoint the agent fetches API keys from (`GET /key/<profile id>`), as a pure function so it can be
 * tested without Electron. Every request must carry the per-launch token; only ids of configured profiles that
 * have a key are answered.
 */
export function brokerResponse(
  req: { method?: string; url?: string; authorization?: string },
  token: string,
  lookup: (id: string) => string | undefined,
): { status: number; body: Record<string, unknown> } {
  if (!tokenMatches(req.authorization, token)) return { status: 401, body: { error: "unauthorized" } };
  const m = /^\/key\/(api_[a-z0-9]{6,32})$/.exec(req.url ?? "");
  if (req.method !== "GET" || !m) return { status: 404, body: { error: "not found" } };
  const key = lookup(m[1]!);
  if (!key) return { status: 404, body: { error: "no key" } };
  return { status: 200, body: { key } };
}

function tokenMatches(header: string | undefined, token: string): boolean {
  const given = /^Bearer (.+)$/.exec(header ?? "")?.[1];
  if (!given || !token) return false;
  const a = Buffer.from(given);
  const b = Buffer.from(token);
  return a.length === b.length && timingSafeEqual(a, b);
}
