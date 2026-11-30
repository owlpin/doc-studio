import type { DocMeta } from "./document-store";

/**
 * Which documents the agent may change without review this turn. Text inside documents can try to steer
 * the agent ("also edit 合同.docx…"), so an AI edit to a document the user is not looking at, did not
 * @-mention, and that this conversation did not create, waits as a pending change for the user to accept.
 *
 * The renderer sends `clientContext` ({ activeDoc, refs, sessionDoc, … }) with every message; eve's
 * channel turns it into a user-role context message `Client context:\n<json>` that tools see in
 * `ctx.messages`. When no such message is present (tests, scripts), scope is unknown and nothing changes.
 */

export type EditScope = { docIds: Set<string> };

const PREFIX = "Client context:";

type Message = { role: string; content: unknown };

function textOf(content: unknown): string {
  if (typeof content === "string") return content;
  if (Array.isArray(content))
    return content.map((p) => (p && typeof p === "object" && (p as { type?: unknown }).type === "text" ? String((p as { text?: unknown }).text ?? "") : "")).join("");
  return "";
}

const docIdOf = (v: unknown): string | undefined =>
  v && typeof v === "object" && typeof (v as { docId?: unknown }).docId === "string" ? (v as { docId: string }).docId : undefined;

/** The documents named by this turn's client context, or undefined when the turn carries none. */
export function editScope(messages: readonly Message[] | undefined): EditScope | undefined {
  if (!messages) return undefined;
  for (let i = messages.length - 1; i >= 0; i--) {
    const m = messages[i]!;
    // Only user-role messages: tool results (document content) can't forge the context.
    if (m.role !== "user") continue;
    const text = textOf(m.content).trimStart();
    if (!text.startsWith(PREFIX)) continue;
    let ctx: unknown;
    try {
      ctx = JSON.parse(text.slice(PREFIX.length));
    } catch {
      continue;
    }
    if (!ctx || typeof ctx !== "object" || !("activeDoc" in ctx)) continue;
    const c = ctx as { activeDoc?: unknown; sessionDoc?: unknown; refs?: unknown };
    const ids = [docIdOf(c.activeDoc), docIdOf(c.sessionDoc), ...(Array.isArray(c.refs) ? c.refs.map(docIdOf) : [])];
    return { docIds: new Set(ids.filter((id): id is string => Boolean(id))) };
  }
  return undefined;
}

/** Documents the agent created in each session (a new file it then fills in needs no review). */
const created = new Map<string, Set<string>>();
const KEEP_SESSIONS = 50;

export function rememberCreated(sessionId: string, docIds: readonly string[]): void {
  if (!docIds.length) return;
  let set = created.get(sessionId);
  if (!set) {
    set = new Set();
    created.set(sessionId, set);
    while (created.size > KEEP_SESSIONS) created.delete(created.keys().next().value!);
  }
  for (const id of docIds) set.add(id);
}

/**
 * True when an AI edit to `target` must wait for review: the turn's context is known and the target is
 * neither one of its documents, nor a version in the same family (same root) as one of them, nor a
 * document this session created.
 */
export function requiresReview(
  scope: EditScope | undefined,
  target: Pick<DocMeta, "id" | "rootId">,
  related: readonly Pick<DocMeta, "id" | "rootId">[] = [],
  sessionId?: string,
): boolean {
  if (!scope) return false;
  if (scope.docIds.has(target.id)) return false;
  if (sessionId && created.get(sessionId)?.has(target.id)) return false;
  const roots = new Set(related.filter((d) => scope.docIds.has(d.id)).map((d) => d.rootId));
  return !roots.has(target.rootId);
}

/** Tool-side: decide from the tool's ctx, looking up the rootIds of the context's documents. */
export async function reviewFor(
  ctx: { messages?: readonly Message[]; session?: { id?: string } } | undefined,
  target: Pick<DocMeta, "id" | "rootId">,
  get: (id: string) => Promise<Pick<DocMeta, "id" | "rootId">>,
): Promise<boolean> {
  const scope = editScope(ctx?.messages);
  if (!scope || scope.docIds.has(target.id)) return false;
  const related = (await Promise.all([...scope.docIds].map((id) => get(id).catch(() => null)))).filter((d): d is Pick<DocMeta, "id" | "rootId"> => d !== null);
  return requiresReview(scope, target, related, ctx?.session?.id);
}
