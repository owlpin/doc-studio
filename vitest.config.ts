import { defineConfig } from "vitest/config";

// Kept separate from vite.config.ts: loading eveVite() in serve mode would start an eve dev server.
export default defineConfig({
  test: { include: ["tests/**/*.test.ts"], environment: "node", testTimeout: 30_000 },
});
