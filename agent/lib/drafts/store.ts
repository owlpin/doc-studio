import { randomBytes } from "node:crypto";
import { mkdir, readdir, readFile, rename, rm, stat, utimes, writeFile } from "node:fs/promises";
import path from "node:path";
import { isEmptyDraft } from "./history";
import type { DraftFile, DraftOp } from "./ops";

const ID_PATTERN = /^d_[a-z0-9]{6,32}$/;
const LOCK_STALE_MS = 15_000;
const LOCK_TIMEOUT_MS = 10_000;
/** A held lock is touched this often, so a long operation is never mistaken for a stale lock. */
const LOCK_HEARTBEAT_MS = 3_000;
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

  /** Read-modify-write under the lock. An emptied draft (no entries, nothing to undo or redo) is deleted. */
  async update<T>(docId: string, fn: (draft: DraftFile<Op>) => T | Promise<T>): Promise<T> {
    return this.withLock(docId, async () => {
      // A fresh parse, not the shared cached object: fn mutates it.
      // A new draft starts from the clock, not 0: emptied drafts are deleted, and restarting at 1
      // would reuse a version another process still has cached (it caches by version).
      const draft: DraftFile<Op> = (await this.parse(this.file(docId))) ?? { baseDocId: docId, version: Date.now(), entries: [], redo: [] };
      const result = await fn(draft);
      draft.version++;
      const file = this.file(docId);
      if (isEmptyDraft(draft)) {
        await rm(file, { force: true });
      } else {
        const tmp = `${file}.${process.pid}.${randomBytes(4).toString("hex")}.tmp`;
        await writeFile(tmp, JSON.stringify(draft));
        await rename(tmp, file);
      }
      return result;
    });
  }

  async remove(docId: string): Promise<void> {
    await this.withLock(docId, () => rm(this.file(docId), { force: true }));
  }

  /**
   * Remove the draft only if it is still at `version` (what a save was written from). Returns
   * false and keeps the draft when it changed meanwhile, so changes made during a save survive.
   */
  async removeIfUnchanged(docId: string, version: number | undefined, beforeRemove?: () => Promise<void>): Promise<boolean> {
    return this.withLock(docId, async () => {
      const current = await this.parse(this.file(docId));
      if (current && current.version !== version) return false;
      if (!beforeRemove) {
        await rm(this.file(docId), { force: true });
        return true;
      }
      // beforeRemove replaces the document under this draft: until the draft is gone too, the
      // pair on disk is inconsistent. Readers see the marker and wait (see isReplacing()).
      const marker = `${this.file(docId)}.replacing`;
      await writeFile(marker, "");
      try {
        await beforeRemove();
        await rm(this.file(docId), { force: true });
      } finally {
        await rm(marker, { force: true });
      }
      return true;
    });
  }

  /**
   * Whether a removeIfUnchanged() is replacing the document right now (its file may already be
   * new while the old draft is still there). A marker left by a crashed process is ignored once
   * the lock it was made under is gone.
   */
  async isReplacing(docId: string): Promise<boolean> {
    const exists = (p: string) =>
      stat(p).then(
        () => true,
        () => false,
      );
    return (await exists(`${this.file(docId)}.replacing`)) && (await exists(`${this.file(docId)}.lock`));
  }

  /** Run `fn` under the draft's lock without changing the draft (e.g. a consistent read). */
  locked<T>(docId: string, fn: () => Promise<T>): Promise<T> {
    return this.withLock(docId, fn);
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
    const owner = path.join(lock, "owner");
    const token = `${process.pid}:${randomBytes(6).toString("hex")}`;
    const started = Date.now();
    for (;;) {
      try {
        await mkdir(lock);
        await writeFile(owner, token);
        break;
      } catch (error) {
        if ((error as NodeJS.ErrnoException).code !== "EEXIST") throw error;
        const age = await lockAge(lock);
        if (age > LOCK_STALE_MS) {
          await breakStaleLock(lock);
          continue;
        }
        if (Date.now() - started > LOCK_TIMEOUT_MS) throw new Error("草稿正被另一个操作占用，请稍后重试");
        await new Promise((r) => setTimeout(r, 25));
      }
    }
    const heartbeat = setInterval(() => {
      const now = new Date();
      void utimes(lock, now, now).catch(() => {});
    }, LOCK_HEARTBEAT_MS);
    heartbeat.unref?.();
    try {
      return await fn();
    } finally {
      clearInterval(heartbeat);
      // Only release our own lock: if it was taken over, the new holder's lock stays.
      const held = await readFile(owner, "utf8").catch(() => "");
      if (held === token) await rm(lock, { recursive: true, force: true });
    }
  }
}

async function lockAge(lock: string): Promise<number> {
  return stat(lock).then((s) => Date.now() - s.mtimeMs, () => 0);
}

/**
 * Move a stale lock aside (rename is atomic: of several waiters only one gets it), then delete
 * it. If what was moved turns out to be fresh (another waiter re-created the lock in between),
 * put it back.
 */
async function breakStaleLock(lock: string) {
  const grave = `${lock}.${randomBytes(4).toString("hex")}.stale`;
  try {
    await rename(lock, grave);
  } catch {
    return; // already gone or taken by another waiter
  }
  if ((await lockAge(grave)) > LOCK_STALE_MS) {
    await rm(grave, { recursive: true, force: true });
    return;
  }
  await rename(grave, lock).catch(() => rm(grave, { recursive: true, force: true }));
}
