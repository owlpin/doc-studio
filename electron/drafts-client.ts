import { Worker } from "node:worker_threads";
import type { DraftsApi } from "./drafts-worker";

type Pending = { resolve: (v: unknown) => void; reject: (e: Error) => void };

/** Main-process handle to the drafts worker; restarts it if it dies. */
export class DraftsClient {
  private worker: Worker | undefined;
  private seq = 0;
  private pending = new Map<number, Pending>();

  constructor(private readonly root: string) {}

  private ensure(): Worker {
    if (this.worker) return this.worker;
    const w = new Worker(new URL("./drafts-worker.mjs", import.meta.url), { workerData: { root: this.root } });
    w.on("message", ({ id, ok, value, message }: { id: number; ok: boolean; value?: unknown; message?: string }) => {
      const p = this.pending.get(id);
      if (!p) return;
      this.pending.delete(id);
      if (ok) p.resolve(value);
      else p.reject(new Error(message));
    });
    const fail = (error: Error) => {
      if (this.worker !== w) return;
      this.worker = undefined;
      for (const p of this.pending.values()) p.reject(new Error(`表格处理进程异常退出：${error.message}`));
      this.pending.clear();
    };
    w.on("error", fail);
    w.on("exit", (code) => fail(new Error(`exit ${code}`)));
    this.worker = w;
    return w;
  }

  call<K extends keyof DraftsApi>(method: K, ...args: Parameters<DraftsApi[K]>): Promise<Awaited<ReturnType<DraftsApi[K]>>> {
    const w = this.ensure();
    const id = ++this.seq;
    return new Promise((resolve, reject) => {
      this.pending.set(id, { resolve: resolve as (v: unknown) => void, reject });
      w.postMessage({ id, method, args });
    });
  }

  stop() {
    void this.worker?.terminate();
    this.worker = undefined;
  }
}
