import { defineAgent } from "eve";
import { defineDynamic } from "eve/models";
import { createLanguageModel, resolveActiveModel } from "./lib/model-config";

export default defineAgent({
  // Resolved before every model call from the Settings file (provider, Base URL for
  // relays, API key, model), so changes apply on the next message in dev and production.
  model: defineDynamic(async () => {
    const resolved = resolveActiveModel();
    return {
      model: await createLanguageModel(resolved),
      modelContextWindowTokens: resolved.contextWindow,
    };
  }),
  // Spreadsheet content fills context quickly; compact earlier than the 0.9 default.
  compaction: { threshold: 0.75 },
});
