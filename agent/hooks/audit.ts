import { call } from "eve/events";
import { defineHook } from "eve/hooks";
import { store } from "../lib/context";
import { rememberCreated } from "../lib/edit-scope";

const WRITING_TOOLS = new Set(["excel_transform", "excel_edit", "excel_format", "excel_sheets", "excel_lookup", "excel_pivot", "excel_save_version", "excel_write", "excel_chart", "report_generate", "word_edit", "word_format", "word_save_version", "word_create"]);

/** Append every document-producing tool call to <workspace>/audit.jsonl. */
export default defineHook({
  events: {
    async "call.settled"(event, ctx) {
      const observed = call(ctx.view, event.data.callId);
      if (!observed || !WRITING_TOOLS.has(observed.name)) return;
      const output = (observed.output ?? {}) as Record<string, unknown>;
      // Documents this session created: the agent may keep filling them in without review.
      rememberCreated(
        ctx.session.id,
        [output.newDocId, output.workbookDocId, observed.name === "report_generate" ? output.docId : undefined, ...(Array.isArray(output.files) ? output.files.map((f) => (f as { docId?: string })?.docId) : [])].filter(
          (id): id is string => typeof id === "string",
        ),
      );
      try {
        await store().audit({
          sessionId: ctx.session.id,
          callId: event.data.callId,
          tool: observed.name,
          state: observed.state,
          input: observed.input,
          producedDocIds: [
            output.newDocId,
            output.docId,
            output.workbookDocId,
            // excel_write split into files
            ...(Array.isArray(output.files) ? output.files.map((f) => (f as { docId?: string })?.docId) : []),
          ].filter(Boolean),
        });
      } catch (error) {
        // Auditing must never fail the user's turn.
        console.warn("[doc-studio] audit write failed", error);
      }
    },
  },
});
