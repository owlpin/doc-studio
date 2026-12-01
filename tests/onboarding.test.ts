import { describe, expect, it } from "vitest";
import { markOnboardingDone, ONBOARDING_VERSION, shouldShowOnboarding } from "../app/lib/onboarding";

function memoryStorage(init: Record<string, string> = {}) {
  const m = new Map(Object.entries(init));
  return {
    getItem: (k: string) => m.get(k) ?? null,
    setItem: (k: string, v: string) => void m.set(k, v),
    removeItem: (k: string) => void m.delete(k),
  };
}

describe("first-launch guide", () => {
  it("shows once on an empty workspace", () => {
    const s = memoryStorage();
    expect(shouldShowOnboarding(0, s)).toBe(true);
    markOnboardingDone(s);
    expect(shouldShowOnboarding(0, s)).toBe(false);
  });

  it("does not interrupt someone who already has documents", () => {
    expect(shouldShowOnboarding(3, memoryStorage())).toBe(false);
  });

  it("shows again for a newer guide version", () => {
    const s = memoryStorage({ "doc-studio.onboarding": JSON.stringify({ version: ONBOARDING_VERSION - 1 }) });
    expect(shouldShowOnboarding(0, s)).toBe(true);
  });

  it("stays hidden when storage is missing or broken", () => {
    expect(shouldShowOnboarding(0, undefined)).toBe(false);
    const throwing = {
      getItem: () => {
        throw new Error("denied");
      },
      setItem: () => {
        throw new Error("denied");
      },
      removeItem: () => {},
    };
    expect(shouldShowOnboarding(0, throwing)).toBe(false);
    expect(() => markOnboardingDone(throwing)).not.toThrow();
  });
});
