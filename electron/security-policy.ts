// Pure security rules for the main process (no electron import, so they're unit-testable):
// the renderer's Content-Security-Policy, which URLs count as the app, and which environment
// variables a packaged build ignores.

/**
 * CSP for the packaged renderer (sent as a header by the app:// protocol handler). Dev runs under Vite,
 * whose HMR needs inline/eval scripts and a websocket, so it gets none.
 * - style 'unsafe-inline': React style props, Radix and Glide Data Grid set inline styles.
 * - img data:/blob:: embedded document images and chart exports; remote images are never loaded.
 * - worker blob:: some libraries spin up workers from blob URLs.
 */
export const RENDERER_CSP = [
  "default-src 'self'",
  "script-src 'self'",
  "style-src 'self' 'unsafe-inline'",
  "img-src 'self' data: blob:",
  "font-src 'self' data:",
  "connect-src 'self'",
  "worker-src 'self' blob:",
  "media-src 'none'",
  "frame-src 'none'",
  "object-src 'none'",
  "base-uri 'none'",
  "form-action 'none'",
  "frame-ancestors 'none'",
].join("; ");

/** True when `url` is on the same scheme + host (+ port) as `appUrl` (`app://doc-studio/` or the dev server). */
export function isAppUrl(url: string | null | undefined, appUrl: string): boolean {
  if (!url) return false;
  try {
    const u = new URL(url);
    const a = new URL(appUrl);
    // Custom schemes have an opaque `origin` ("null") in WHATWG URL: compare protocol and host instead.
    return u.protocol === a.protocol && u.host === a.host && u.username === "" && u.password === "";
  } catch {
    return false;
  }
}

/** DOC_STUDIO_* variables a packaged build still honours: chart rendering tweaks with no security impact. */
export const PACKAGED_ENV_ALLOW = new Set(["DOC_STUDIO_CHART_FONT", "DOC_STUDIO_CHART_IMAGES"]);

/** Names that are dev/test overrides: ignored (removed) in packaged builds. */
export function isDevOverride(name: string): boolean {
  return name.startsWith("DOC_STUDIO_") && !PACKAGED_ENV_ALLOW.has(name);
}

/** Variables that would change how the eve server (Node/Nitro) runs, never inherited by a packaged build. */
const CHILD_ENV_DROP = new Set(["EVE_DEV", "VERCEL", "VERCEL_ENV", "NODE_OPTIONS", "NODE_DEBUG", "ELECTRON_RUN_AS_NODE"]);

/**
 * The environment the eve server is started with: the parent's, then `env` (what main sets on purpose).
 * Packaged, dev/test overrides inherited from the shell are dropped first.
 */
export function childEnv(parent: NodeJS.ProcessEnv, env: Record<string, string>, packaged: boolean): Record<string, string> {
  const out: Record<string, string> = {};
  for (const [k, v] of Object.entries(parent)) {
    if (v === undefined) continue;
    if (packaged && (CHILD_ENV_DROP.has(k) || isDevOverride(k))) continue;
    out[k] = v;
  }
  return { ...out, ...env };
}
