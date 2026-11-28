/**
 * Timeouts for model requests. The AI SDK sets none, so an endpoint that never answers, or a stream
 * that stalls midway, would leave the turn spinning until the user cancels it.
 *
 * - No response headers within `firstByteMs`: fails as a network error ("fetch failed"), which the
 *   AI SDK treats as retryable and retries on its own.
 * - No body chunk for `idleMs` once the response started: the body errors with a Chinese message
 *   that surfaces in the conversation.
 *
 * There is deliberately no cap on total duration: long documents legitimately stream for minutes.
 */
export const FIRST_BYTE_TIMEOUT_MS = 60_000;
export const STREAM_IDLE_TIMEOUT_MS = 90_000;

export function timedFetch(
  base: typeof fetch = fetch,
  { firstByteMs = FIRST_BYTE_TIMEOUT_MS, idleMs = STREAM_IDLE_TIMEOUT_MS }: { firstByteMs?: number; idleMs?: number } = {},
): typeof fetch {
  return async (input, init) => {
    // Our own controller, so a timeout closes the connection; the caller's cancel still flows through.
    const ctl = new AbortController();
    const outer = init?.signal;
    const onOuterAbort = () => ctl.abort(outer?.reason);
    if (outer?.aborted) ctl.abort(outer.reason);
    else outer?.addEventListener("abort", onOuterAbort, { once: true });

    let timer: ReturnType<typeof setTimeout> | undefined;
    const timeout = new Promise<never>((_, reject) => {
      timer = setTimeout(() => {
        const err = new TypeError("fetch failed", { cause: new Error(`模型 ${firstByteMs / 1000} 秒内没有响应`) });
        ctl.abort(err);
        reject(err);
      }, firstByteMs);
    });

    let res: Response;
    try {
      // Raced as well as aborted: a plugin-supplied fetch might ignore the signal.
      res = await Promise.race([base(input, { ...init, signal: ctl.signal }), timeout]);
    } catch (e) {
      outer?.removeEventListener("abort", onOuterAbort);
      throw e;
    } finally {
      clearTimeout(timer);
    }
    if (!res.body) {
      outer?.removeEventListener("abort", onOuterAbort);
      return res;
    }
    const body = withIdleTimeout(res.body, idleMs, (err) => ctl.abort(err), () => outer?.removeEventListener("abort", onOuterAbort));
    return new Response(body, { status: res.status, statusText: res.statusText, headers: res.headers });
  };
}

function withIdleTimeout(
  body: ReadableStream<Uint8Array>,
  idleMs: number,
  abort: (err: Error) => void,
  done: () => void,
): ReadableStream<Uint8Array> {
  const reader = body.getReader();
  let timer: ReturnType<typeof setTimeout> | undefined;
  let finished = false;
  const finish = () => {
    clearTimeout(timer);
    if (!finished) done();
    finished = true;
  };
  return new ReadableStream<Uint8Array>({
    async pull(ctrl) {
      timer = setTimeout(() => {
        const err = new Error(`模型响应超时：${idleMs / 1000} 秒没有新内容，请重试`);
        finished || ctrl.error(err);
        finish();
        abort(err);
        reader.cancel(err).catch(() => {});
      }, idleMs);
      try {
        const { done: end, value } = await reader.read();
        if (finished) return;
        if (end) {
          finish();
          ctrl.close();
        } else ctrl.enqueue(value);
      } catch (e) {
        if (!finished) ctrl.error(e);
        finish();
      } finally {
        clearTimeout(timer);
      }
    },
    cancel(reason) {
      finish();
      return reader.cancel(reason);
    },
  });
}
