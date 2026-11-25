import { defineAgent } from "eve";
import { anthropic } from "eve/models/anthropic";

export default defineAgent({
  // Reads ANTHROPIC_API_KEY. Desktop: the Electron main process injects the key and
  // DOC_STUDIO_MODEL from Settings into the eve server environment.
  model: anthropic(process.env.DOC_STUDIO_MODEL || undefined),
  // Spreadsheet content fills context quickly; compact earlier than the 0.9 default.
  compaction: { threshold: 0.75 },
});
