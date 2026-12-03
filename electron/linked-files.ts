// Imported documents bound to their original file (see DocLink in document-store.ts): follow
// renames, pull in edits made outside (Word, Excel, WPS…), and write the working copy back when the
// user saves. The workspace file is the copy every reader uses (the AI's edits go there); the original
// is only written by save(), and only while it still holds what the copy was last synced with.
// No Electron imports, so the logic can be tested in Node.
import { watch, type BigIntStats, type FSWatcher } from "node:fs";
import { readdir, readFile, stat, writeFile } from "node:fs/promises";
import path from "node:path";
import { fileSignature, type DocChange, type DocLink, type DocMeta, type DocumentStore } from "../agent/lib/document-store";

export type LinkedFilesDeps = {
  store: DocumentStore;
  /** Draft version, or null without unsaved changes. */
  draftVersion: (docId: string) => Promise<number | null>;
  /**
   * Replace the copy with `sourcePath` (old one backed up) only while there is no draft and, with
   * `ifSig`, while the copy still has that signature; null otherwise.
   */
  overwriteIfNoDraft: (docId: string, sourcePath: string, change: Omit<DocChange, "at">, ifSig?: string) => Promise<DocMeta | null>;
  /** Throws when the file can't be read as its type (e.g. still being written). */
  validate: (filePath: string) => Promise<void>;
  /** The copy was replaced by the original's new content. */
  onSynced: (docId: string) => void;
  /** An outside edit was pulled in on its own (the copy had nothing unsaved): worth telling the user. */
  onAutoUpdated?: (docId: string) => void;
  onError?: (message: string) => void;
  timing?: { debounceMs: number; settleMs: number; retries: number };
};

/** Saving would overwrite edits made to the original outside the app. */
export class LinkConflictError extends Error {
  static readonly code = "LINK_CONFLICT";
  constructor(name: string) {
    // The code travels in the message: IPC keeps only the message of an error.
    super(`[${LinkConflictError.code}] 「${name}」在你上次保存后被别处修改过`);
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
   * Write the working copy to the original, in place (the file keeps its id, tags and permissions).
   * Refused with LinkConflictError when the original changed since the copy was last synced with it;
   * with `force` it is saved over anyway, after its content is kept in the document's history.
   */
  save(docId: string, opts: { force?: boolean } = {}): Promise<DocMeta> {
    return this.serial(docId, () => this.saveNow(docId, opts.force === true));
  }

  private async saveNow(docId: string, force: boolean): Promise<DocMeta> {
    const { store } = this.deps;
    const meta = await store.get(docId);
    if (!meta.link) return meta;
    const link = await this.locate(meta);
    if (!link) {
      await store.writeLink(docId, { ...meta.link, missing: true });
      throw new Error(missingMessage(meta.name));
    }
    if ((await fileSignature(link.path)) !== link.sig) {
      if (!force) throw new LinkConflictError(meta.name);
      await store.keepCopy(docId, link.path, "保存前电脑上的原文件（已被覆盖）");
    }
    const copy = store.filePath(meta);
    try {
      await writeFile(link.path, await readFile(copy));
    } catch (e) {
      // E.g. open in Excel on Windows (locked).
      throw new Error(`没能写入原文件「${meta.name}」（${(e as Error).message}）。如果它正在 Excel / Word / WPS 中打开，请先关闭再保存`);
    }
    const st = await stat(link.path, { bigint: true });
    await store.writeLink(docId, { ...stampOf(link.path, st), sig: await fileSignature(copy) });
    return store.get(docId);
  }

  /**
   * 更新副本: replace the working copy with the original's current content (the copy's unsaved
   * changes stay in its history). Refused while the AI has changes waiting to be accepted.
   */
  pullOriginal(docId: string): Promise<DocMeta> {
    return this.serial(docId, async () => {
      const { store } = this.deps;
      const meta = await store.get(docId);
      if (!meta.link) return meta;
      const link = await this.locate(meta);
      if (!link) {
        await store.writeLink(docId, { ...meta.link, missing: true });
        throw new Error(missingMessage(meta.name));
      }
      await this.deps.validate(link.path).catch((e) => {
        throw new Error(`「${meta.name}」读取失败（${(e as Error).message}），请稍后再试`);
      });
      const st = await stat(link.path, { bigint: true });
      const synced = await this.deps.overwriteIfNoDraft(docId, link.path, { kind: "original", summary: "更新为电脑上的原文件" });
      if (!synced) throw new Error("有待确认的 AI 修改：请先在预览中接受或拒绝，再更新副本");
      await store.writeLink(docId, { ...stampOf(link.path, st), sig: await fileSignature(store.filePath(synced)) });
      this.deps.onSynced(docId);
      return store.get(docId);
    });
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
    // The copy is ahead of the original when it changed here since they were last synced (AI edits,
    // undo…): it is written there only when the user saves.
    const ahead = (await fileSignature(store.filePath(meta))) !== link.sig;
    const changed = Number(st.size) !== link.size || Number(st.mtimeMs) !== link.mtimeMs;
    if (!changed) {
      if (ahead !== !!link.unsaved) await store.writeLink(docId, { ...link, unsaved: ahead });
      if (!link.outsideChanged || ahead) return;
      // Marked as changed outside while the copy had unsaved changes, which are gone now (undone): pull it in below.
    } else {
      // Still being written: wait until size and mtime hold still.
      await sleep(this.timing.settleMs);
      const again = await statFile(link.path);
      if (!again || again.size !== st.size || again.mtimeMs !== st.mtimeMs) return this.checkNow(docId, attempt);
    }
    const sig = await fileSignature(link.path);
    const seen = { ...link, size: Number(st.size), mtimeMs: Number(st.mtimeMs), unsaved: ahead };
    if (sig === link.sig) {
      // Touched, not changed (or changed back).
      await store.writeLink(docId, { ...seen, outsideChanged: false });
      return;
    }
    if (ahead) {
      // Both changed: keep both; the user picks (update the copy, or save over the original).
      await store.writeLink(docId, { ...seen, outsideChanged: true });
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
    // Only while the copy is still as synced: an AI edit saved meanwhile must not be replaced.
    const synced = await this.deps.overwriteIfNoDraft(docId, link.path, { kind: "original", summary: "电脑上的原文件被修改" }, link.sig);
    if (!synced) {
      // AI changes made against the old content (waiting to be accepted, or saved just now): keep both.
      await store.writeLink(docId, { ...seen, outsideChanged: true });
      return;
    }
    await store.writeLink(docId, { ...seen, sig: await fileSignature(store.filePath(synced)), outsideChanged: false, unsaved: false });
    this.deps.onSynced(docId);
    this.deps.onAutoUpdated?.(docId);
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
