import { mkdir, readdir, readFile, rename, rm, stat, writeFile } from "node:fs/promises";
import path from "node:path";
import type { DraftFile, DraftOp } from "./ops";

const ID_PATTERN = /^d_[a-z0-9]{6,32}$/;
const LOCK_STALE_MS = 15_000;
const LOCK_TIMEOUT_MS = 10_000;
/** Parsed drafts kept per process (a draft with large cell writes can be tens of MB of JSON). */
const KEEP_PARSED = 8;

/**
 * Drafts live at `<workspace>/drafts/<docId>.json`. Both the Electron main process (manual
 * edits) and the eve server (agent tools) write them, so updates take a directory lock.
 */
export class DraftStore<Op = DraftOp> {
  readonly dir: string;
  /** docId -> parsed draft and the file identity it was parsed from (inode:size:mtime). */
  private readonly parsed = new Map<string, { stamp: string; draft: DraftFile<Op> }>();

  constructor(workspaceRoot: string) {
    this.dir = path.join(path.resolve(workspaceRoot), "drafts");
  }

  file(docId: string): string {
    if (!ID_PATTERN.test(docId)) throw new Error(`无效的文档 ID：${docId}`);
    return path.join(this.dir, `${docId}.json`);
  }

  /**
   * The draft, re-parsed only when the file changed. Both processes write drafts by renaming a new
   * file into place, so the inode, size and mtime identify a version. Treat the result as read-only:
   * it is shared with later reads (update() works on its own fresh copy).
   */
  async read(docId: string): Promise<DraftFile<Op> | null> {
    const file = this.file(docId);
    const st = await stat(file).catch((error: NodeJS.ErrnoException) => {
      if (error.code === "ENOENT") return null;
      throw error;
    });
    if (!st) {
      this.parsed.delete(docId);
      return null;
    }
    const stamp = `${st.ino}:${st.size}:${st.mtimeMs}`;
    const hit = this.parsed.get(docId);
    if (hit?.stamp === stamp) return hit.draft;
    const draft = await this.parse(file);
    if (!draft) return null;
    this.parsed.delete(docId);
    this.parsed.set(docId, { stamp, draft });
    while (this.parsed.size > KEEP_PARSED) this.parsed.delete(this.parsed.keys().next().value!);
    return draft;
  }

  private async parse(file: string): Promise<DraftFile<Op> | null> {
    try {
      return JSON.parse(await readFile(file, "utf8")) as DraftFile<Op>;
    } catch (error) {
      if ((error as NodeJS.ErrnoException).code === "ENOENT") return null;
      throw error;
    }
  }

  /** Read-modify-write under the lock. An emptied draft (no entries, nothing to redo) is deleted. */
  async update<T>(docId: string, fn: (draft: DraftFile<Op>) => T | Promise<T>): Promise<T> {
    return this.withLock(docId, async () => {
      // A fresh parse, not the shared cached object: fn mutates it.
      // A new draft starts from the clock, not 0: emptied drafts are deleted, and restarting at 1
      // would reuse a version another process still has cached (it caches by version).
      const draft: DraftFile<Op> = (await this.parse(this.file(docId))) ?? { baseDocId: docId, version: Date.now(), entries: [], redo: [] };
      const result = await fn(draft);
      draft.version++;
      const file = this.file(docId);
      if (draft.entries.length === 0 && draft.redo.length === 0) {
        await rm(file, { force: true });
      } else {
        const tmp = `${file}.${process.pid}.tmp`;
        await writeFile(tmp, JSON.stringify(draft));
        await rename(tmp, file);
      }
      return result;
    });
  }

  async remove(docId: string): Promise<void> {
    await this.withLock(docId, () => rm(this.file(docId), { force: true }));
  }

  /** docId -> counts, for the document list's "unsaved" markers. */
  async summary(): Promise<Record<string, { changes: number; pending: number }>> {
    let names: string[];
    try {
      names = await readdir(this.dir);
    } catch {
      return {};
    }
    const out: Record<string, { changes: number; pending: number }> = {};
    for (const n of names) {
      const id = n.replace(/\.json$/, "");
      if (!n.endsWith(".json") || !ID_PATTERN.test(id)) continue;
      const d = await this.read(id).catch(() => null);
      if (!d || d.entries.length === 0) continue;
      out[id] = { changes: d.entries.length, pending: d.entries.filter((e) => e.status === "pending").length };
    }
    return out;
  }

  private async withLock<T>(docId: string, fn: () => Promise<T>): Promise<T> {
    await mkdir(this.dir, { recursive: true });
    const lock = `${this.file(docId)}.lock`;
    const started = Date.now();
    for (;;) {
      try {
        await mkdir(lock);
        break;
      } catch (error) {
        if ((error as NodeJS.ErrnoException).code !== "EEXIST") throw error;
        const age = await stat(lock).then((s) => Date.now() - s.mtimeMs, () => 0);
        if (age > LOCK_STALE_MS) {
          await rm(lock, { recursive: true, force: true });
          continue;
        }
        if (Date.now() - started > LOCK_TIMEOUT_MS) throw new Error("草稿正被另一个操作占用，请稍后重试");
        await new Promise((r) => setTimeout(r, 25));
      }
    }
    try {
      return await fn();
    } finally {
      await rm(lock, { recursive: true, force: true });
    }
  }
}
