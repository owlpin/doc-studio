import { defineConfig } from "vitest/config";

// Kept separate from vite.config.ts: loading eveVite() in serve mode would start an eve dev server.
export default defineConfig({
  // DOC_STUDIO_DRAFTS_ONLY: the agent's shared draft services keep changes in the draft instead of
  // saving each one (tests/history.test.ts covers saving), so tests can inspect the draft itself.
  test: { include: ["tests/**/*.test.ts"], environment: "node", testTimeout: 30_000, env: { DOC_STUDIO_DRAFTS_ONLY: "1" } },
});
