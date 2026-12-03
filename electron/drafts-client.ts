import { Worker } from "node:worker_threads";
import type { DraftsApi } from "./drafts-worker";

type Pending = { resolve: (v: unknown) => void; reject: (e: Error) => void; timer: NodeJS.Timeout };

/**
 * How long one call may take before the worker counts as stuck. Generous: a large workbook takes seconds
 * to parse and tens of seconds to write. Calls that write whole files get longer.
 */
const DEFAULT_TIMEOUT_MS = 120_000;
const SLOW_TIMEOUT_MS = 300_000;
const SLOW: ReadonlySet<keyof DraftsApi> = new Set<keyof DraftsApi>(["render", "restoreBackup", "undo", "redo", "compare", "overwriteIfNoDraft", "flush", "flushAll", "draftVersion", "sheetCsv"]);

export const timeoutFor = (method: keyof DraftsApi) => (SLOW.has(method) ? SLOW_TIMEOUT_MS : DEFAULT_TIMEOUT_MS);

/** Main-process handle to the drafts worker; restarts it if it dies or gets stuck. */
export class DraftsClient {
  private worker: Worker | undefined;
  private seq = 0;
  private pending = new Map<number, Pending>();

  constructor(
    private readonly root: string,
    private readonly timeoutMs: (method: keyof DraftsApi) => number = timeoutFor,
  ) {}

  private ensure(): Worker {
    if (this.worker) return this.worker;
    const w = new Worker(new URL("./drafts-worker.mjs", import.meta.url), { workerData: { root: this.root } });
    w.on("message", ({ id, ok, value, message }: { id: number; ok: boolean; value?: unknown; message?: string }) => {
      const p = this.pending.get(id);
      if (!p) return;
      this.pending.delete(id);
      clearTimeout(p.timer);
      if (ok) p.resolve(value);
      else p.reject(new Error(message));
    });
    const fail = (error: Error) => {
      if (this.worker !== w) return;
      this.abandon(new Error(`文档处理进程异常退出：${error.message}`));
    };
    w.on("error", fail);
    w.on("exit", (code) => fail(new Error(`exit ${code}`)));
    this.worker = w;
    return w;
  }

  /** Drops the current worker and fails every call waiting on it; the next call starts a fresh worker. */
  private abandon(error: Error) {
    const w = this.worker;
    this.worker = undefined;
    for (const p of this.pending.values()) {
      clearTimeout(p.timer);
      p.reject(error);
    }
    this.pending.clear();
    void w?.terminate().catch(() => {});
  }

  call<K extends keyof DraftsApi>(method: K, ...args: Parameters<DraftsApi[K]>): Promise<Awaited<ReturnType<DraftsApi[K]>>> {
    const w = this.ensure();
    const id = ++this.seq;
    return new Promise((resolve, reject) => {
      // A stuck worker (an endless parse, a deadlock) would otherwise hang this and every later call.
      const timer = setTimeout(() => {
        if (this.worker === w && this.pending.has(id)) this.abandon(new Error("处理超时，请重试"));
      }, this.timeoutMs(method));
      timer.unref?.();
      this.pending.set(id, { resolve: resolve as (v: unknown) => void, reject, timer });
      w.postMessage({ id, method, args });
    });
  }

  stop() {
    this.abandon(new Error("文档处理已停止"));
  }
}
