import { timingSafeEqual } from "node:crypto";
import { extractBearerToken, withAuthChallenges, type AuthFn } from "eve/channels/auth";

/**
 * Accepts requests carrying the per-launch token that the Electron main process
 * generates and passes to `eve start` as DOC_STUDIO_TOKEN. Skips (returns null)
 * when no token is configured, so `localDev()` can handle `eve dev`.
 */
export function desktopToken(): AuthFn<Request> {
  return withAuthChallenges(
    (request) => {
      const expected = process.env.DOC_STUDIO_TOKEN;
      if (!expected) return null;
      const given = extractBearerToken(request.headers.get("authorization"));
      if (!given) return null;
      const a = Buffer.from(given);
      const b = Buffer.from(expected);
      if (a.length !== b.length || !timingSafeEqual(a, b)) return null;
      return {
        authenticator: "doc-studio-desktop",
        principalId: "desktop-user",
        principalType: "user",
        attributes: {},
      };
    },
    [{ scheme: "Bearer" }],
  );
}
