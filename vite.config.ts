import path from "node:path";
import tailwindcss from "@tailwindcss/vite";
import react from "@vitejs/plugin-react";
import { eveVite } from "eve/vite";
import { defineConfig } from "vite";

// Renderer lives in app/; the eve project (agent/) is the repo root.
// In dev, eveVite() starts `eve dev` and proxies /eve/v1/* on the Vite origin.
export default defineConfig({
  root: "app",
  plugins: [react(), tailwindcss(), eveVite({ eveRoot: ".." })],
  resolve: { alias: { "@": path.resolve(import.meta.dirname, "app") } },
  server: { port: 5173, strictPort: true },
  // Loaded from local disk in the desktop app; echarts and the grid are already lazy chunks.
  build: { outDir: "../dist/renderer", emptyOutDir: true, chunkSizeWarningLimit: 1200 },
});
