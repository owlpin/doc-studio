import { store } from "./context";

/** The part of a tool's context this reads: the model input of the step that called the tool. */
type MessagesCtx = { messages?: readonly { role: string; content: unknown }[] } | undefined;

// Compact or indented JSON, also when quoted inside another JSON string.
const SESSION_DOC = /\\?"sessionDoc\\?"\s*:\s*\{\s*\\?"docId\\?"\s*:\s*\\?"(d_[a-z0-9]{6,32})/;

function textOf(content: unknown): string {
  if (typeof content === "string") return content;
  if (!Array.isArray(content)) return "";
  return content.map((p) => (p && typeof p === "object" && "text" in p && typeof p.text === "string" ? p.text : "")).join("\n");
}

/**
 * The file whose conversation is calling the tool: the app sends it every turn as clientContext
 * `sessionDoc` (a user-role context message). Files a tool creates hang under it, so they share that
 * conversation. Undefined in a conversation that belongs to no file, or when it no longer exists.
 */
export async function sessionOwner(ctx: MessagesCtx): Promise<string | undefined> {
  const messages = ctx?.messages ?? [];
  for (let i = messages.length - 1; i >= 0; i--) {
    const m = messages[i]!;
    // Only what the app sent: document text comes back in tool results, never as the user.
    if (m.role !== "user") continue;
    const id = SESSION_DOC.exec(textOf(m.content))?.[1];
    if (id) return (await store().get(id).catch(() => undefined))?.id;
  }
  return undefined;
}
