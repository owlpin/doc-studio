/**
 * The first-launch guide (welcome dialog, then a highlighted tour): shown once per install, to
 * people starting with an empty workspace. Bump `ONBOARDING_VERSION` to show a revised guide again.
 */

const KEY = "doc-studio.onboarding";
export const ONBOARDING_VERSION = 1;

type KV = Pick<Storage, "getItem" | "setItem" | "removeItem">;

function defaultStorage(): KV | undefined {
  try {
    return globalThis.localStorage;
  } catch {
    return undefined;
  }
}

/** Show the guide: not seen in this version, and nothing in the workspace yet (an existing user isn't interrupted). */
export function shouldShowOnboarding(docCount: number, storage: KV | undefined = defaultStorage()): boolean {
  if (!storage || docCount > 0) return false;
  try {
    const v = JSON.parse(storage.getItem(KEY) ?? "null") as { version?: unknown } | null;
    return !(v && typeof v.version === "number" && v.version >= ONBOARDING_VERSION);
  } catch {
    // Unreadable storage: don't risk showing it on every launch.
    return false;
  }
}

/** The guide was finished or skipped. */
export function markOnboardingDone(storage: KV | undefined = defaultStorage()) {
  try {
    storage?.setItem(KEY, JSON.stringify({ version: ONBOARDING_VERSION }));
  } catch {
    // a convenience only
  }
}
