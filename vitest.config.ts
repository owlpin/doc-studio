import path from "node:path";
import { defineConfig } from "vitest/config";

// Kept separate from vite.config.ts: loading eveVite() in serve mode would start an eve dev server.
export default defineConfig({
  // The app's own alias (vite.config.ts), for tests that load its components.
  resolve: { alias: { "@": path.resolve(import.meta.dirname, "app") } },
  // DOC_STUDIO_DRAFTS_ONLY: the agent's shared draft services keep changes in the draft instead of
  // saving each one (tests/history.test.ts covers saving), so tests can inspect the draft itself.
  test: { include: ["tests/**/*.test.ts"], environment: "node", testTimeout: 30_000, env: { DOC_STUDIO_DRAFTS_ONLY: "1" } },
});
