// Imported documents bound to their original file (see DocLink in document-store.ts): follow
// renames, pull in edits made outside (Word, Excel, WPS…), and write the working copy back when the
// user saves. The workspace file is the copy every reader uses (the AI's edits go there); the original
// is only written by save(), and only while it still holds what the copy was last synced with. A copy
// that changed type (.xls kept as .xlsx) is saved as a new file next to the original, which stays.
// No Electron imports, so the logic can be tested in Node.
import { watch, type BigIntStats, type FSWatcher } from "node:fs";
import { copyFile, mkdir, readdir, readFile, rm, stat, writeFile } from "node:fs/promises";
import path from "node:path";
import { dataSignature as signatureOf, fileSignature, type DocChange, type DocLink, type DocMeta, type DocumentStore } from "../agent/lib/document-store";

export type LinkedFilesDeps = {
  store: DocumentStore;
  /** Draft version, or null without unsaved changes. */
  draftVersion: (docId: string) => Promise<number | null>;
  /**
   * Replace the copy with `sourcePath` (old one backed up) only while there is no draft and, with
   * `ifSig`, while the copy still has that signature; null otherwise. `ext`: the type of `sourcePath`,
   * which the copy takes (an original .xls pulled into a copy kept as .xlsx).
   */
  overwriteIfNoDraft: (
    docId: string,
    sourcePath: string,
    change: Omit<DocChange, "at">,
    ifSig: string | undefined,
    ext: string,
  ) => Promise<DocMeta | null>;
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

  /**
   * Watch every bound document's folder and check them all (saves and renames made while closed),
   * after recovering from saves cut short (the app quit or crashed while writing an original).
   */
  async start(): Promise<void> {
    await this.recoverSaves().catch((e) => this.deps.onError?.((e as Error).message));
    await this.checkAll();
  }

  /** A newly bound document. */
  async track(docId: string): Promise<void> {
    await this.check(docId);
    this.rewatch((await this.deps.store.list()).flatMap((d) => (d.link ? [d.link] : [])));
  }

  /**
   * Bind a document not bound to any file to `file`, which was just written with its content (另存为):
   * from now on it saves there, like an imported file.
   */
  bind(docId: string, file: string): Promise<DocMeta> {
    return this.serial(docId, async () => {
      const { store } = this.deps;
      const meta = await store.get(docId);
      if (meta.link) return meta;
      const st = await stat(file, { bigint: true });
      await store.writeLink(docId, { ...stampOf(file, st), sig: await fileSignature(file) });
      this.rewatch((await store.list()).flatMap((d) => (d.link ? [d.link] : [])));
      return store.get(docId);
    });
  }

  /**
   * Check every bound document now (app start, window focus); a call while a check-all runs joins it.
   * One document at a time: on macOS a first look into Downloads / Desktop / Documents waits for the user to
   * answer the system's permission prompt, holding one of libuv's 4 threads that every async fs call of the
   * main process shares. Checked all at once, a few originals there held them all and the app hung, a blank
   * window, until the prompts were answered.
   */
  checkAll(): Promise<void> {
    this.checking ??= (async () => {
      const linked = (await this.deps.store.list()).filter((d) => d.link);
      for (const d of linked) await this.check(d.id).catch((e) => this.deps.onError?.((e as Error).message));
      this.rewatch(linked.map((d) => d.link!));
    })().finally(() => {
      this.checking = null;
    });
    return this.checking;
  }
  private checking: Promise<void> | null = null;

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
    const copy = store.filePath(meta);
    const data = await readFile(copy);
    // The copy changed type: the original can't hold it. A new file next to it, which the document is
    // bound to from now on; the original is left as it is. When it changed elsewhere since, say so first
    // (those changes would never reach the document, which is bound to the new file from then on).
    if (extOf(link.path) !== meta.ext) {
      if (!force && (await fileSignature(link.path)) !== link.sig) throw new LinkConflictError(meta.name);
      const target = await freePath(path.dirname(link.path), path.basename(link.path, path.extname(link.path)), meta.ext);
      try {
        await writeFile(target, data, { flag: "wx" });
      } catch (e) {
        throw new Error(`没能在原文件旁边保存「${path.basename(target)}」（${(e as Error).message}）`);
      }
      const st = await stat(target, { bigint: true });
      await store.writeLink(docId, { ...stampOf(target, st), sig: signatureOf(data) });
      this.rewatch((await store.list()).flatMap((d) => (d.link ? [d.link] : [])));
      return store.get(docId);
    }
    if ((await fileSignature(link.path)) !== link.sig) {
      if (!force) throw new LinkConflictError(meta.name);
      await store.keepCopy(docId, link.path, "保存前电脑上的原文件（已被覆盖）");
    }
    // Written in place (the file keeps its id, tags and permissions), so a write cut short would leave
    // it broken: its content is kept first, put back when the write fails, and recovered by
    // recoverSaves() when the app didn't get to finish.
    const pending = this.pendingPath(docId, meta.ext);
    await mkdir(path.dirname(pending), { recursive: true });
    const failed = (e: unknown) =>
      // E.g. open in Excel on Windows (locked).
      new Error(`没能写入原文件「${meta.name}」（${(e as Error).message}）。如果它正在 Excel / Word / WPS 中打开，请先关闭再保存`);
    try {
      await copyFile(link.path, pending);
    } catch (e) {
      await rm(pending, { force: true }).catch(() => {});
      throw failed(e);
    }
    try {
      await writeFile(link.path, data);
    } catch (e) {
      const restored = await readFile(pending)
        .then((old) => writeFile(link.path, old))
        .then(() => true, () => false);
      // Not put back: left for recoverSaves() at the next start.
      if (restored) await rm(pending, { force: true });
      throw failed(e);
    }
    const st = await stat(link.path, { bigint: true });
    await store.writeLink(docId, { ...stampOf(link.path, st), sig: signatureOf(data) });
    await rm(pending, { force: true });
    return store.get(docId);
  }

  /** Where an original's content is kept while save() writes over it. */
  private pendingPath(docId: string, ext: string) {
    return path.join(this.deps.store.root, "saving", `${docId}.${ext}`);
  }

  /**
   * Saves the app didn't finish (it quit or crashed while writing an original). An original the write
   * left unreadable gets its content back; one that reads (changed again since?) is left as it is, its
   * former content kept in the document's history.
   */
  private async recoverSaves(): Promise<void> {
    const { store } = this.deps;
    const dir = path.join(store.root, "saving");
    for (const name of await readdir(dir).catch(() => [] as string[])) {
      const kept = path.join(dir, name);
      const docId = name.slice(0, name.length - path.extname(name).length);
      const meta = await store.get(docId).catch(() => null);
      if (meta?.link && extOf(name) === extOf(meta.link.path) && (await statFile(meta.link.path))) {
        const link = meta.link;
        await this.serial(docId, async () => {
          const now = await fileSignature(link.path);
          // Written in full (only link.json wasn't updated), or not written at all: nothing lost.
          if (now === (await fileSignature(store.filePath(meta))) || now === (await fileSignature(kept))) return;
          // Unreadable, or cut short: what's there is the start of what was being written (a CSV cut
          // short still reads).
          const cutShort = await Promise.all([readFile(link.path), readFile(store.filePath(meta))]).then(
            ([onDisk, copy]) => onDisk.length < copy.length && copy.subarray(0, onDisk.length).equals(onDisk),
            () => false,
          );
          const broken = cutShort || (await this.deps.validate(link.path).then(() => false, () => true));
          if (broken) {
            await writeFile(link.path, await readFile(kept));
            // Looked at again by the next check (size -1 never matches).
            await store.writeLink(docId, { ...link, size: -1 });
            this.deps.onError?.(`上次保存「${meta.name}」时被中断，原文件已恢复为保存前的内容；副本里的修改还在，请重新保存`);
          } else if (extOf(name) === meta.ext) {
            await store.keepCopy(docId, kept, "保存被中断前电脑上的原文件");
            this.deps.onError?.(`上次保存「${meta.name}」时被中断，保存前的原文件已存入变更记录`);
          }
        });
      }
      await rm(kept, { force: true });
    }
  }

  /**
   * 更新副本: replace the working copy with the original's current content (the copy's unsaved
   * changes stay in its history). Refused while AI changes are still being written.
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
      const synced = await this.deps.overwriteIfNoDraft(docId, link.path, { kind: "original", summary: "更新为电脑上的原文件" }, undefined, extOf(link.path));
      if (!synced) throw new Error("AI 的修改正在写入，请稍后再更新副本");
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
      const exts = [...new Set([meta.ext, extOf(meta.link.path)])];
      if (!exts.includes(extOf(file))) throw new Error(`请选择 ${exts.map((e) => `.${e}`).join(" 或 ")} 文件`);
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
      file = await findById(path.dirname(link.path), link, extOf(link.path));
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
    const copySig = await fileSignature(store.filePath(meta));
    const ahead = copySig !== link.sig;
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
    if (sig === copySig) {
      // Now holds the copy (e.g. a save whose link.json update was cut short): in step again.
      await store.writeLink(docId, { ...seen, sig, outsideChanged: false, unsaved: false });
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
    const synced = await this.deps.overwriteIfNoDraft(docId, link.path, { kind: "original", summary: "电脑上的原文件被修改" }, link.sig, extOf(link.path));
    if (!synced) {
      // AI changes made against the old content (being written, or saved just now): keep both.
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

const extOf = (file: string) => path.extname(file).slice(1).toLowerCase();

/** `<dir>/<stem>.<ext>`, or `<stem> (2).<ext>`… when that is taken. */
async function freePath(dir: string, stem: string, ext: string): Promise<string> {
  for (let i = 1; ; i++) {
    const file = path.join(dir, i === 1 ? `${stem}.${ext}` : `${stem} (${i}).${ext}`);
    if (!(await stat(file).catch(() => null))) return file;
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
