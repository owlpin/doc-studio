import { defineAgent } from "eve";
import { defineDynamic } from "eve/models";
import { createActiveModel, resolveActive } from "./lib/subscriptions/host";

export default defineAgent({
  // Resolved before every model call from the subscriptions file (the Owlpin account's free
  // model, or the signed-in WorkBuddy / 千问办公 subscription and its chosen model), so
  // changes made in Settings apply on the next message in dev and production, with no restart.
  model: defineDynamic(async () => {
    const active = await resolveActive();
    return {
      model: await createActiveModel(active),
      modelContextWindowTokens: active.contextWindow,
    };
  }),
  // Spreadsheet content fills context quickly; compact earlier than the 0.9 default.
  compaction: { threshold: 0.75 },
  // Ship resvg unbundled so its index_bg.wasm sits next to it (chart pictures in Word reports).
  build: { externalDependencies: ["@resvg/resvg-wasm"] },
});
