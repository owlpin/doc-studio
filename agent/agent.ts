import { defineAgent } from "eve";
import { defineDynamic } from "eve/models";
import { createSubscriptionModel, resolveActive } from "./lib/subscriptions/host";

export default defineAgent({
  // Resolved before every model call from the subscriptions file (the signed-in
  // WorkBuddy / 千问办公 account and the chosen model), so changes made in Settings
  // apply on the next message in dev and production, with no restart.
  model: defineDynamic(async () => {
    const active = await resolveActive();
    return {
      model: await createSubscriptionModel(active.id, active.model),
      modelContextWindowTokens: active.contextWindow,
    };
  }),
  // Spreadsheet content fills context quickly; compact earlier than the 0.9 default.
  compaction: { threshold: 0.75 },
});
