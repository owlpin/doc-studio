import { describe, expect, it } from "vitest";
import { timedFetch } from "../agent/lib/timed-fetch";

const enc = new TextEncoder();

/** A fetch whose response sends `chunks`, each after its delay; `headersAfter` delays the response itself. */
function fakeFetch(opts: { headersAfter?: number; chunks?: [number, string][] }): typeof fetch {
  return (_input, init) =>
    new Promise((resolve, reject) => {
      const signal = init?.signal;
      signal?.addEventListener("abort", () => reject(signal.reason));
      setTimeout(() => {
        const body = new ReadableStream<Uint8Array>({
          async start(ctrl) {
            for (const [delay, text] of opts.chunks ?? []) {
              await new Promise((r) => setTimeout(r, delay));
              if (signal?.aborted) return;
              ctrl.enqueue(enc.encode(text));
            }
            ctrl.close();
          },
        });
        resolve(new Response(body, { status: 200 }));
      }, opts.headersAfter ?? 0);
    });
}

describe("timedFetch", () => {
  it("passes a timely stream through", async () => {
    const f = timedFetch(fakeFetch({ chunks: [[5, "a"], [5, "b"]] }), { firstByteMs: 50, idleMs: 50 });
    expect(await (await f("http://x")).text()).toBe("ab");
  });

  it("fails as a retryable network error when headers never come", async () => {
    const f = timedFetch(fakeFetch({ headersAfter: 200 }), { firstByteMs: 20, idleMs: 50 });
    const err = await f("http://x").catch((e) => e);
    expect(err).toBeInstanceOf(TypeError);
    expect(err.message).toBe("fetch failed");
    expect(err.cause.message).toContain("没有响应");
  });

  it("errors the body when the stream stalls", async () => {
    const f = timedFetch(fakeFetch({ chunks: [[5, "a"], [200, "b"]] }), { firstByteMs: 50, idleMs: 30 });
    const res = await f("http://x");
    await expect(res.text()).rejects.toThrow("模型响应超时");
  });

  it("does not time out a long stream that keeps flowing", async () => {
    const chunks = Array.from({ length: 10 }, () => [10, "x"] as [number, string]);
    const f = timedFetch(fakeFetch({ chunks }), { firstByteMs: 50, idleMs: 30 });
    expect(await (await f("http://x")).text()).toBe("x".repeat(10));
  });

  it("forwards the caller's cancel", async () => {
    const ctl = new AbortController();
    const f = timedFetch(fakeFetch({ headersAfter: 100 }), { firstByteMs: 1000, idleMs: 1000 });
    const p = f("http://x", { signal: ctl.signal });
    ctl.abort();
    await expect(p).rejects.toMatchObject({ name: "AbortError" });
  });
});
