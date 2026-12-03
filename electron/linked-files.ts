// Imported documents bound to their original file (see DocLink in document-store.ts): follow
// renames, pull in edits made outside (Word, Excel, WPS…), and write saves back. The workspace file
// stays the snapshot every reader uses; this keeps it and the original in step. No Electron imports,
// so the logic can be tested in Node.
import { watch, type BigIntStats, type FSWatcher } from "node:fs";
import { readdir, readFile, stat, writeFile } from "node:fs/promises";
import path from "node:path";
import { fileSignature, type DocChange, type DocLink, type DocMeta, type DocumentStore } from "../agent/lib/document-store";

export type LinkedFilesDeps = {
  store: DocumentStore;
  /** Draft version, or null without unsaved changes. */
  draftVersion: (docId: string) => Promise<number | null>;
  /** Replace the snapshot with `sourcePath` (old one backed up) only while there is no draft; null when there is. */
  overwriteIfNoDraft: (docId: string, sourcePath: string, change: Omit<DocChange, "at">) => Promise<DocMeta | null>;
  /** Throws when the file can't be read as its type (e.g. still being written). */
  validate: (filePath: string) => Promise<void>;
  /** The snapshot was replaced by the original's new content. */
  onSynced: (docId: string) => void;
  onError?: (message: string) => void;
  timing?: { debounceMs: number; settleMs: number; retries: number };
};

/** Saving would overwrite edits made to the original outside the app. */
export class LinkConflictError extends Error {
  constructor(name: string) {
    super(`「${name}」刚在别处被修改过，正在同步，请稍后再试`);
  }
}

export class LinkedFiles {
  private readonly timing: NonNullable<LinkedFilesDeps["timing"]>;
  /** One watcher per folder holding bound originals. */
  private readonly watchers = new Map<string, FSWatcher>();
  private readonly timers = new Map<string, NodeJS.Timeout>();
  /** Work on one document runs one step at a time (checks, saves, relocations). */
  private readonly queues = new Map<string, Promise<unknown>>();
  private closed = false;

  constructor(private readonly deps: LinkedFilesDeps) {
    this.timing = deps.timing ?? { debounceMs: 400, settleMs: 300, retries: 3 };
  }

  /** Watch every bound document's folder and check them all (saves and renames made while closed). */
  async start(): Promise<void> {
    await this.checkAll();
  }

  /** A newly bound document. */
  async track(docId: string): Promise<void> {
    await this.check(docId);
    this.rewatch((await this.deps.store.list()).flatMap((d) => (d.link ? [d.link] : [])));
  }

  /** Check every bound document now (app start, window focus). */
  async checkAll(): Promise<void> {
    const linked = (await this.deps.store.list()).filter((d) => d.link);
    await Promise.all(linked.map((d) => this.check(d.id).catch((e) => this.deps.onError?.((e as Error).message))));
    this.rewatch(linked.map((d) => d.link!));
  }

  /** Look at a document's original: follow a rename, mark it missing, or pull in its new content. */
  check(docId: string): Promise<void> {
    return this.serial(docId, () => this.checkNow(docId));
  }

  /**
   * Fail with LinkConflictError when the original changed since the snapshot was last synced (only
   * possible while the document had unsaved changes), and when it can't be found. Call before saving.
   */
  assertInSync(docId: string): Promise<void> {
    return this.serial(docId, async () => {
      const meta = await this.deps.store.get(docId);
      if (!meta.link) return;
      const link = await this.locate(meta);
      if (!link) throw new Error(missingMessage(meta.name));
      if ((await fileSignature(link.path)) !== link.sig) throw new LinkConflictError(meta.name);
    });
  }

  /** Write the snapshot back to the original (after a save). In place, so the file keeps its id, tags and permissions. */
  pushOut(docId: string): Promise<DocMeta> {
    return this.serial(docId, () => this.pushNow(docId));
  }

  private async pushNow(docId: string): Promise<DocMeta> {
    const { store } = this.deps;
    const meta = await store.get(docId);
    if (!meta.link) return meta;
    const link = await this.locate(meta);
    if (!link) {
      await store.writeLink(docId, { ...meta.link, missing: true, unpushed: true });
      throw new Error(`已保存在 Doc Studio 中，但${missingMessage(meta.name)}`);
    }
    try {
      await writeFile(link.path, await readFile(store.filePath(meta)));
    } catch (e) {
      // E.g. open in Excel on Windows (locked): retried at the next check once it's free.
      await store.writeLink(docId, { ...link, unpushed: true });
      throw new Error(`已保存在 Doc Studio 中，但没能写入原文件「${meta.name}」（${(e as Error).message}）。关闭正在使用它的程序后会自动写入`);
    }
    const st = await stat(link.path, { bigint: true });
    await store.writeLink(docId, { ...stampOf(link.path, st), sig: await fileSignature(store.filePath(meta)) });
    return store.get(docId);
  }

  /** Bind a document whose original went missing to `file` (same type); its content is pulled in. */
  relocate(docId: string, file: string): Promise<DocMeta> {
    return this.serial(docId, async () => {
      const meta = await this.deps.store.get(docId);
      if (!meta.link) throw new Error("这个文档没有关联电脑上的文件");
      if (path.extname(file).slice(1).toLowerCase() !== meta.ext) throw new Error(`请选择 .${meta.ext} 文件`);
      const other = await this.deps.store.findLinked(file);
      if (other && other.id !== docId) throw new Error(`「${other.name}」已经关联了这个文件`);
      const st = await stat(file, { bigint: true });
      if (!st.isFile()) throw new Error("不是文件");
      // The old sig: a different file is pulled in like an outside edit.
      await this.deps.store.writeLink(docId, { ...stampOf(file, st), size: -1, sig: meta.link.sig });
      await this.checkNow(docId);
      this.rewatch((await this.deps.store.list()).flatMap((d) => (d.link ? [d.link] : [])));
      return this.deps.store.get(docId);
    });
  }

  /**
   * Bind a document that lives only in the app (e.g. a file the AI made) to `file`, which holds the same
   * content (just saved there): from now on it is kept in step with that file, like an import.
   */
  bind(docId: string, file: string): Promise<DocMeta> {
    return this.serial(docId, async () => {
      const meta = await this.deps.store.get(docId);
      if (meta.link || meta.backupOf || meta.external) return meta;
      const other = await this.deps.store.findLinked(file);
      if (other && other.id !== docId) return meta; // that file already belongs to another document
      const st = await stat(file, { bigint: true });
      await this.deps.store.writeLink(docId, { ...stampOf(file, st), sig: await fileSignature(file) });
      this.rewatch((await this.deps.store.list()).flatMap((d) => (d.link ? [d.link] : [])));
      return this.deps.store.get(docId);
    });
  }

  close(): void {
    this.closed = true;
    for (const w of this.watchers.values()) w.close();
    this.watchers.clear();
    for (const t of this.timers.values()) clearTimeout(t);
    this.timers.clear();
  }

  /** Wait for pending work (tests). */
  async idle(): Promise<void> {
    while (this.timers.size) await sleep(10);
    await Promise.all([...this.queues.values()].map((q) => q.catch(() => {})));
  }

  // ---- internals ----

  private serial<T>(docId: string, fn: () => Promise<T>): Promise<T> {
    const prev = this.queues.get(docId) ?? Promise.resolve();
    const run = prev.catch(() => {}).then(fn);
    const tail = run.catch(() => {});
    this.queues.set(docId, tail);
    void tail.then(() => {
      if (this.queues.get(docId) === tail) this.queues.delete(docId);
    });
    return run;
  }

  /**
   * The original's current link: at its path (a client that saves by renaming a temp file over it gives
   * it a new file id), or renamed within its folder (same file id). Updates link.json; null when missing.
   */
  private async locate(meta: DocMeta): Promise<DocLink | null> {
    const link = meta.link!;
    let file: string | null = link.path;
    let st = await statFile(file);
    if (!st) {
      file = await findById(path.dirname(link.path), link, meta.ext);
      st = file ? await statFile(file) : null;
    }
    if (!st || !file) return null;
    const next: DocLink = { ...link, path: file, dev: String(st.dev), ino: String(st.ino), missing: false };
    if (next.path !== link.path || next.dev !== link.dev || next.ino !== link.ino || link.missing) await this.deps.store.writeLink(meta.id, next);
    return next;
  }

  private async checkNow(docId: string, attempt = 0): Promise<void> {
    const { store } = this.deps;
    const meta = await store.get(docId).catch(() => null);
    if (!meta?.link) return;
    const link = await this.locate(meta);
    if (!link) {
      if (meta.link.missing) return;
      // A client saving by delete-then-rename leaves a moment with no file: look again before saying so.
      if (attempt < 1) {
        await sleep(this.timing.settleMs * 3);
        return this.checkNow(docId, attempt + 1);
      }
      await store.writeLink(docId, { ...meta.link, missing: true });
      return;
    }
    const st = await statFile(link.path);
    if (!st) return;
    // A change saved here (autosave, undo, a save that couldn't be written yet): write it to the original
    // while the original is as it was. When the original changed too, it is pulled in below: the
    // change made here stays in the history.
    const ahead = link.unpushed || (await fileSignature(store.filePath(meta))) !== link.sig;
    if (ahead && (await fileSignature(link.path)) === link.sig) {
      // A retry is quiet: the user was told when the write first failed.
      await this.pushNow(docId).catch((e) => {
        if (!link.unpushed) throw e;
      });
      return;
    }
    const changed = Number(st.size) !== link.size || Number(st.mtimeMs) !== link.mtimeMs;
    if (!changed && !link.stale) return;
    if (changed) {
      // Still being written: wait until size and mtime hold still.
      await sleep(this.timing.settleMs);
      const again = await statFile(link.path);
      if (!again || again.size !== st.size || again.mtimeMs !== st.mtimeMs) return this.checkNow(docId, attempt);
    }
    const sig = await fileSignature(link.path);
    const seen = { ...link, size: Number(st.size), mtimeMs: Number(st.mtimeMs) };
    if (sig === link.sig) {
      // Touched, not changed (or changed back).
      await store.writeLink(docId, { ...seen, stale: false });
      return;
    }
    try {
      await this.deps.validate(link.path);
    } catch (e) {
      if (attempt < this.timing.retries) {
        await sleep(this.timing.settleMs * 2);
        return this.checkNow(docId, attempt + 1);
      }
      // Remembered as seen: not retried until it changes again.
      await store.writeLink(docId, seen);
      throw new Error(`「${meta.name}」读取失败（${(e as Error).message}），没有同步到 Doc Studio`);
    }
    const synced = await this.deps.overwriteIfNoDraft(docId, link.path, { kind: "original", summary: "电脑上的原文件被修改" });
    if (!synced) {
      // Unsaved changes were made against the old content: keep both; saving asks first.
      await store.writeLink(docId, { ...seen, stale: true });
      return;
    }
    // An unwritten save was overwritten by the outside edit: it stays in the backups.
    await store.writeLink(docId, { ...seen, sig: await fileSignature(store.filePath(synced)), stale: false, unpushed: false });
    this.deps.onSynced(docId);
  }

  /** Watch exactly the folders that hold bound originals. */
  private rewatch(links: DocLink[]) {
    if (this.closed) return;
    const dirs = new Set(links.map((l) => path.dirname(l.path)));
    for (const [dir, w] of this.watchers)
      if (!dirs.has(dir)) {
        w.close();
        this.watchers.delete(dir);
      }
    for (const dir of dirs) {
      if (this.watchers.has(dir)) continue;
      try {
        const w = watch(dir, () => this.schedule(dir));
        // The folder went away: its documents show as missing at the next check.
        w.on("error", () => {
          w.close();
          this.watchers.delete(dir);
          this.schedule(dir);
        });
        this.watchers.set(dir, w);
      } catch {
        // Folder gone already: checkAll marks its documents missing.
      }
    }
  }

  /** Check the documents in `dir` once its events settle. */
  private schedule(dir: string) {
    if (this.closed) return;
    clearTimeout(this.timers.get(dir));
    this.timers.set(
      dir,
      setTimeout(() => {
        this.timers.delete(dir);
        void (async () => {
          const docs = (await this.deps.store.list()).filter((d) => d.link && path.dirname(d.link.path) === dir);
          await Promise.all(docs.map((d) => this.check(d.id).catch((e) => this.deps.onError?.((e as Error).message))));
          // A rename may have moved nothing out of this folder, but a relocate may have: keep the set right.
          this.rewatch((await this.deps.store.list()).flatMap((d) => (d.link ? [d.link] : [])));
        })();
      }, this.timing.debounceMs),
    );
  }
}

function missingMessage(name: string) {
  return `找不到「${name}」的原文件（可能被移走或删除了），请先重新定位`;
}

async function statFile(file: string): Promise<BigIntStats | null> {
  const st = await stat(file, { bigint: true }).catch(() => null);
  return st?.isFile() ? st : null;
}

/** The file in `dir` with the link's file id (a rename keeps it), of the same type. */
async function findById(dir: string, link: DocLink, ext: string): Promise<string | null> {
  for (const name of await readdir(dir).catch(() => [] as string[])) {
    if (path.extname(name).slice(1).toLowerCase() !== ext) continue;
    const st = await statFile(path.join(dir, name));
    if (st && String(st.ino) === link.ino && String(st.dev) === link.dev) return path.join(dir, name);
  }
  return null;
}

/** The link fields that describe the file as it is now. */
function stampOf(file: string, st: BigIntStats): Omit<DocLink, "sig"> {
  return { path: file, dev: String(st.dev), ino: String(st.ino), size: Number(st.size), mtimeMs: Number(st.mtimeMs) };
}

const sleep = (ms: number) => new Promise((r) => setTimeout(r, ms));
