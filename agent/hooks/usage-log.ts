import { defineHook } from "eve/hooks";

/**
 * Logs the tokens each model answer spent, to measure prompt size and how much the provider's
 * prefix cache saves. Off unless DOC_STUDIO_LOG_USAGE=1 (e.g. `DOC_STUDIO_LOG_USAGE=1 npx eve dev`).
 */
export default defineHook({
  events: {
    async "usage.recorded"(event, ctx) {
      if (process.env.DOC_STUDIO_LOG_USAGE !== "1") return;
      const { owner, kind, usage } = event.data;
      const by = owner ? ("runId" in owner ? "run" : "callId" in owner ? "call" : "compaction") : "other";
      const cached = usage.inputTokens ? Math.round((usage.cacheReadTokens / usage.inputTokens) * 100) : 0;
      console.info(
        `[usage] session=${ctx.session.id} ${kind}/${by} in=${usage.inputTokens} cached=${usage.cacheReadTokens} (${cached}%) out=${usage.outputTokens}`,
      );
    },
  },
});
