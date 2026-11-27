import { describe, expect, it, vi } from "vitest";
import { sessionGone } from "../app/lib/saved-session";

const respond = (status: number) => vi.fn(async () => new Response(status === 200 ? "" : '{"error":"Session not found."}', { status })) as unknown as typeof fetch;

describe("sessionGone", () => {
  it("is true only when the server says the session does not exist", async () => {
    expect(await sessionGone("s1", respond(404))).toBe(true);
    expect(await sessionGone("s1", respond(200))).toBe(false);
    expect(await sessionGone("s1", respond(503))).toBe(false);
  });

  it("keeps the session when the server can't be reached", async () => {
    const offline = vi.fn(async () => {
      throw new TypeError("fetch failed");
    }) as unknown as typeof fetch;
    expect(await sessionGone("s1", offline)).toBe(false);
  });

  it("asks for the session's stream", async () => {
    const f = respond(404);
    await sessionGone("wrun_1/x", f);
    expect((f as unknown as { mock: { calls: unknown[][] } }).mock.calls[0][0]).toBe("/eve/v1/session/wrun_1%2Fx/stream");
  });
});
