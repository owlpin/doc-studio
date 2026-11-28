import type { EveMessage, EveMessagePart } from "eve/react";

/** Tool states in which the call's card shows itself as running. */
export const RUNNING_TOOL_STATES: ReadonlySet<string> = new Set(["streaming", "requested", "running", "blocked", "approval"]);

/** What the end of the conversation should say while a turn works and nothing on screen moves. */
export type Pending = { label: string } | null;

/** Parts the chat draws (control calls and hidden tools render nothing). */
function visible(part: EveMessagePart): boolean {
  if (part.type === "tool") return part.kind !== "control" && !part.hidden;
  return part.type === "text" || part.type === "reasoning";
}

/**
 * The "thinking" line under the conversation: shown while a turn works and nothing on screen shows
 * progress (no text streaming in, no tool card spinning), so a sent message never sits there silent.
 */
export function pendingIndicator(
  messages: readonly EveMessage[],
  opts: { working: boolean; waitingOnUser: boolean },
): Pending {
  if (!opts.working || opts.waitingOnUser) return null;
  const last = messages.at(-1);
  const part = last?.role === "assistant" ? last.parts.filter(visible).at(-1) : undefined;
  if (!part) return { label: "正在思考…" };
  if ((part.type === "text" || part.type === "reasoning") && part.state === "streaming") return null;
  if (part.type === "tool") {
    if (RUNNING_TOOL_STATES.has(part.state)) return null;
    if (part.state === "completed") return { label: "正在处理结果…" };
  }
  return { label: "正在思考…" };
}
