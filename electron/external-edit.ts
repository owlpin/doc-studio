// Open documents in the desktop client (Word / Excel / WPS…) and bring edits saved there back
// into the document (each save there is one entry of its history). The client gets a working copy named like the document under
// <workspace>/open/<sourceId>-<random>/ (the stored file is docs/<id>/file.<ext> and stays untouched);
// each new copy gets a fresh folder, since an old one may still be open (and, on Windows, locked);
// the copy's folder is watched, and each save there is imported. No Electron imports, so the
// logic can be tested in Node; the caller injects how a file is opened.
import { randomBytes } from "node:crypto";
import { watch, type FSWatcher, type Stats } from "node:fs";
import { copyFile, mkdir, readdir, readFile, rename, rm, stat, writeFile } from "node:fs/promises";
import path from "node:path";
import { fileSignature as signature, type DocChange, type DocMeta, type DocumentStore } from "../agent/lib/document-store";

export type ExternalImport = {
  /** The document that was opened, now holding the client's edits. */
  docId: string;
  name: string;
  /** The document had changed in the app since the client's copy was made: that change was replaced too (it is in the history). */
  replacedNewer?: boolean;
};

export type ExternalEditorDeps = {
  store: DocumentStore;
  /** Write the document with its draft to `<dir>/<stem>.<ext>`; returns the path. */
  render: (docId: string, dir: string, stem: string) => Promise<string>;
  /** Draft version, or null without unsaved changes. */
  draftVersion: (docId: string) => Promise<number | null>;
  /**
   * Replace the document's file with `sourcePath` (backing up the old one) only while it has no draft,
   * checked and done under the draft's lock; null when it has one. Without it, the check and the
   * overwrite are separate steps (tests).
   */
  overwriteIfNoDraft?: (docId: string, sourcePath: string, change: Omit<DocChange, "at">, ext?: string) => Promise<DocMeta | null>;
  /** Throws when the file can't be read as its type (e.g. still being written). */
  validate: (filePath: string) => Promise<void>;
  /** Opens a file with its default app; resolves to an error message, or "" on success. */
  openPath: (filePath: string) => Promise<string>;
  onImported: (e: ExternalImport) => void;
  onError?: (message: string) => void;
  timing?: { debounceMs: number; settleMs: number; retries: number };
};

type Session = {
  sourceId: string;
  copyPath: string;
  /** size:sha1 of the copy as last written or imported. */
  sig: string;
  /** size:mtime of the copy when `sig` was taken: unchanged means no need to hash it again. */
  stamp?: string;
  /** Draft version of the source when the copy was written. */
  draftVersion: number | null;
};

type Live = Session & { watcher?: FSWatcher; timer?: NodeJS.Timeout; queue: Promise<void> };

/** Lock and temp files clients write next to the document. */
const SCRATCH = /^(~\$|\.~lock|\.~|~WR[LD]\d+\.tmp$)|\.tmp$|\.sb-[0-9a-f]+-/i;
const KEEP_DAYS = 7;

export class ExternalEditor {
  readonly dir: string;
  private readonly sessions = new Map<string, Live>();
  private readonly timing: NonNullable<ExternalEditorDeps["timing"]>;
  /** Registry writes run one at a time (sessions, open() and forget() all persist). */
  private persisting: Promise<void> = Promise.resolve();
  /** restore() in progress: open() waits for it, so restore doesn't delete or replace a new session. */
  private restoring: Promise<void> = Promise.resolve();
  /** open() calls per document run one at a time (a double click must not start two sessions). */
  private opening = new Map<string, Promise<void>>();

  constructor(private readonly deps: ExternalEditorDeps) {
    this.dir = path.join(deps.store.root, "open");
    this.timing = deps.timing ?? { debounceMs: 1500, settleMs: 500, retries: 3 };
  }

  /** Open a document in its default client. */
  open(docId: string): Promise<void> {
    const prev = this.opening.get(docId) ?? Promise.resolve();
    const run = prev.catch(() => {}).then(() => this.openNow(docId));
    const tail = run.catch(() => {});
    this.opening.set(docId, tail);
    void tail.then(() => {
      if (this.opening.get(docId) === tail) this.opening.delete(docId);
    });
    return run;
  }

  private async openNow(docId: string): Promise<void> {
    await this.restoring.catch(() => {});
    let s = this.sessions.get(docId);
    // Edits saved in the client and not imported yet (still settling, or refused while the AI was writing)
    // come in first: a new copy replaces the old one, whose folder is removed.
    if (s) await this.importPending(s);
    const meta = await this.deps.store.get(docId);
    const draftVersion = await this.deps.draftVersion(docId);
    // Reuse the copy while it still shows the document: no draft, and nothing changed it since it was
    // written or imported (the AI may have edited the document after a save in the client).
    const reusable =
      s &&
      draftVersion === null &&
      s.draftVersion === null &&
      (await exists(s.copyPath)) &&
      (await signature(this.deps.store.filePath(meta)).catch(() => "")) === s.sig;
    if (!reusable) s = await this.start(meta, draftVersion);
    const error = await this.deps.openPath(s!.copyPath);
    if (error) throw new Error(`没能打开「${path.basename(s!.copyPath)}」：${error}。请确认本机装有可以打开 .${path.extname(s!.copyPath).slice(1)} 文件的应用。`);
  }

  /**
   * Import the session's copy now if it changed since it was written or imported (in the session's
   * queue, after any check already running). Throws when it can't be, so the copy isn't replaced.
   */
  private importPending(s: Live): Promise<void> {
    clearTimeout(s.timer);
    const run = s.queue.catch(() => {}).then(async () => {
      if (!this.current(s)) return;
      const st = await stat(s.copyPath).catch(() => null);
      if (!st || stampOf(st) === s.stamp) return;
      const sig = await signature(s.copyPath);
      if (sig === s.sig) return;
      const name = path.basename(s.copyPath);
      try {
        await this.deps.validate(s.copyPath);
      } catch {
        throw new Error(`「${name}」在客户端里的修改还没保存完，请稍后再打开`);
      }
      try {
        await this.import(s, sig, stampOf(st));
      } catch (e) {
        throw new Error(`「${name}」在客户端里保存的修改还没导入（${(e as Error).message}），为免丢失暂不重新打开`);
      }
    });
    s.queue = run.catch(() => {});
    return run;
  }

  /** Resume watching the copies of recent sessions (saves made while the app was closed are imported). */
  restore(): Promise<void> {
    this.restoring = this.restoreNow();
    return this.restoring;
  }

  private async restoreNow(): Promise<void> {
    let saved: Session[] = [];
    // An unreadable registry must not cost the copies: keep their folders (edits may be waiting).
    let trusted = true;
    try {
      saved = JSON.parse(await readFile(this.registry(), "utf8")) as Session[];
    } catch (e) {
      // ENOENT: no sessions yet.
      if ((e as NodeJS.ErrnoException).code !== "ENOENT") trusted = false;
    }
    const cutoff = Date.now() - KEEP_DAYS * 86_400_000;
    for (const s of saved) {
      const st = await stat(s.copyPath).catch(() => null);
      const source = await this.deps.store.get(s.sourceId).catch(() => null);
      if (!st || !source || st.mtimeMs < cutoff) continue;
      const live: Live = { ...s, queue: Promise.resolve() };
      this.sessions.set(s.sourceId, live);
      this.watch(live);
      this.schedule(live, 0);
    }
    // Folders of sessions that weren't kept, and older copies that couldn't be removed earlier (still open).
    if (trusted) {
      const live = new Set([...this.sessions.values()].map((s) => path.basename(path.dirname(s.copyPath))));
      for (const name of await readdir(this.dir).catch(() => [] as string[]))
        if (name !== "sessions.json" && !live.has(name)) await removeQuietly(path.join(this.dir, name));
      await this.persist();
    }
  }

  /** Stop the session of a removed document. */
  async forget(docId: string): Promise<void> {
    const s = this.sessions.get(docId);
    if (s) {
      this.stop(s);
      this.sessions.delete(docId);
      // Still open in the client (locked on Windows): left for the next restore() to remove.
      await removeQuietly(path.dirname(s.copyPath));
    }
    await this.persist();
  }

  close(): void {
    for (const s of this.sessions.values()) this.stop(s);
  }

  /** Wait for pending imports (tests). */
  async idle(): Promise<void> {
    await Promise.all([...this.sessions.values()].map((s) => s.queue));
  }

  // ---- sessions ----

  private async start(meta: DocMeta, draftVersion: number | null): Promise<Live> {
    const old = this.sessions.get(meta.id);
    if (old) this.stop(old);
    // A new folder rather than replacing the old copy, which the client may still hold open.
    const dir = path.join(this.dir, `${meta.id}-${randomBytes(4).toString("hex")}`);
    await mkdir(dir, { recursive: true });
    const stem = path.basename(meta.name).replace(/\.[^.]+$/, "") || "文档";
    const copyPath =
      draftVersion !== null
        ? await this.deps.render(meta.id, dir, stem)
        : await copyTo(this.deps.store.filePath(meta), path.join(dir, `${stem}.${meta.ext}`));
    const stamp = stampOf(await stat(copyPath));
    const s: Live = { sourceId: meta.id, copyPath, sig: await signature(copyPath), stamp, draftVersion, queue: Promise.resolve() };
    this.sessions.set(meta.id, s);
    this.watch(s);
    await this.persist();
    // Best effort: a copy still open in the client stays until a later restore() removes it.
    if (old && path.dirname(old.copyPath) !== dir) await removeQuietly(path.dirname(old.copyPath));
    return s;
  }

  private watch(s: Live) {
    // The folder, not the file: clients save by writing a temp file and renaming it over the copy.
    s.watcher = watch(path.dirname(s.copyPath), (_event, filename) => {
      if (filename && SCRATCH.test(String(filename))) return;
      this.schedule(s, this.timing.debounceMs);
    });
    s.watcher.on("error", () => this.stop(s));
  }

  private stop(s: Live) {
    clearTimeout(s.timer);
    s.watcher?.close();
    s.watcher = undefined;
  }

  private schedule(s: Live, delay: number) {
    clearTimeout(s.timer);
    s.timer = setTimeout(() => {
      s.queue = s.queue.then(() => this.check(s)).catch((e) => this.deps.onError?.(`导入客户端的修改失败：${(e as Error).message}`));
    }, delay);
  }

  /** Still the document's session (a newer open() replaces it, forget() ends it). */
  private current(s: Live): boolean {
    return this.sessions.get(s.sourceId) === s;
  }

  /** Import the copy if it changed and is complete. Re-checks the session after every wait. */
  private async check(s: Live, attempt = 0): Promise<void> {
    if (!this.current(s)) return;
    const a = await stat(s.copyPath).catch(() => null);
    if (!a) return; // mid-rename: the rename's own event schedules another check
    await sleep(this.timing.settleMs);
    if (!this.current(s)) return;
    const b = await stat(s.copyPath).catch(() => null);
    if (!b || a.size !== b.size || a.mtimeMs !== b.mtimeMs) return this.schedule(s, this.timing.debounceMs);
    // Same size and mtime as when last hashed (e.g. every session on restore): nothing to read.
    const stamp = stampOf(b);
    if (stamp === s.stamp) return;
    const sig = await signature(s.copyPath);
    if (!this.current(s)) return;
    if (sig === s.sig) {
      s.stamp = stamp;
      return this.persist();
    }
    try {
      await this.deps.validate(s.copyPath);
    } catch (e) {
      if (!this.current(s)) return;
      if (attempt < this.timing.retries) {
        await sleep(this.timing.settleMs * 2);
        return this.check(s, attempt + 1);
      }
      throw new Error(`「${path.basename(s.copyPath)}」读取失败（${(e as Error).message}），未导入`);
    }
    if (!this.current(s)) return;
    await this.import(s, sig, stamp);
  }

  private async import(s: Live, sig: string, stamp: string) {
    const { store } = this.deps;
    const source = await store.get(s.sourceId).catch(() => null);
    if (!source) return this.forget(s.sourceId);
    if (!this.current(s)) return;
    // Like an edit made here: the replaced content stays in the history. Only while the document has no
    // draft (checked under the draft's lock): a draft was made against the old file.
    // The copy was made from the document as it was then: when the document changed here since (an AI
    // edit saved meanwhile), the import replaces that change too. It stays in the history; say so.
    const replacedNewer = s.draftVersion === null && (await signature(store.filePath(source)).catch(() => s.sig)) !== s.sig;
    const change = { kind: "client", summary: "在客户端中修改" } as const;
    // A copy written with a draft can be of another type than the document (an .xls rendered as .xlsx).
    const ext = path.extname(s.copyPath).slice(1).toLowerCase();
    const meta = this.deps.overwriteIfNoDraft
      ? await this.deps.overwriteIfNoDraft(s.sourceId, s.copyPath, change, ext)
      : (await this.deps.draftVersion(s.sourceId)) === null
        ? await store.overwrite(s.sourceId, s.copyPath, change, { ext })
        : null;
    if (!meta) throw new Error(`「${source.name}」有 AI 的修改正在写入，请稍后在客户端里再保存一次`);
    s.sig = sig;
    s.stamp = stamp;
    s.draftVersion = null;
    await this.persist();
    this.deps.onImported({ docId: meta.id, name: meta.name, ...(replacedNewer ? { replacedNewer: true } : {}) });
  }

  private registry() {
    return path.join(this.dir, "sessions.json");
  }

  private persist(): Promise<void> {
    const run = this.persisting.then(() => this.writeRegistry());
    this.persisting = run.catch(() => {});
    return run;
  }

  private async writeRegistry() {
    await mkdir(this.dir, { recursive: true });
    const list: Session[] = [...this.sessions.values()].map(({ sourceId, copyPath, sig, stamp, draftVersion }) => ({
      sourceId,
      copyPath,
      sig,
      ...(stamp ? { stamp } : {}),
      draftVersion,
    }));
    const tmp = `${this.registry()}.${process.pid}.${randomBytes(4).toString("hex")}.tmp`;
    try {
      await writeFile(tmp, JSON.stringify(list, null, 2));
      await rename(tmp, this.registry());
    } catch (e) {
      await rm(tmp, { force: true }).catch(() => {});
      throw e;
    }
  }
}

/** Remove a copy's folder, ignoring failures (still open in the client: locked on Windows). */
async function removeQuietly(dir: string) {
  await rm(dir, { recursive: true, force: true }).catch(() => {});
}

async function copyTo(src: string, dest: string) {
  await copyFile(src, dest);
  return dest;
}

const stampOf = (st: Stats) => `${st.size}:${st.mtimeMs}`;

async function exists(file: string) {
  return (await stat(file).catch(() => null)) !== null;
}

const sleep = (ms: number) => new Promise((r) => setTimeout(r, ms));
