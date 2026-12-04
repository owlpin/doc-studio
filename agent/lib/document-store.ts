import { createHash, randomBytes } from "node:crypto";
import { createReadStream } from "node:fs";
import { copyFile, mkdir, readdir, readFile, rename, rm, stat, writeFile } from "node:fs/promises";
import path from "node:path";
import { formatForPath, type DocFormat } from "./formats/registry";
import { workspaceRoot } from "./paths";

export type DocSource =
  | {
      kind: "import";
      originalPath: string;
      /** Set when the file was converted on import (a legacy .doc stored as .docx). */
      convertedFrom?: { ext: string; method: string; note: string };
    }
  | { kind: "derived"; parentIds: string[]; tool: string; summary: string };

/**
 * An imported document bound to the file it came from (`docs/<id>/link.json`, written by the desktop
 * app only). The workspace file is a working copy of it: readers never touch the original. The copy is
 * written back to `path` only when the user saves; the desktop app follows renames (same folder, same
 * file id) and pulls in edits made outside while the copy has nothing unsaved. The copy can be of
 * another type than `path` (an .xls whose edits could only be kept as .xlsx): saving then writes a new
 * file of the copy's type next to the original, which stays as it is, and binds to that file.
 */
export type DocLink = {
  path: string;
  /** Volume and file id (stat bigint, as strings: NTFS ids exceed 2^53). */
  dev: string;
  ino: string;
  /** size and mtime last seen, to skip hashing an unchanged file. */
  size: number;
  mtimeMs: number;
  /** size:sha1 of the content the snapshot was last synced with (from or to the original). */
  sig: string;
  /** The original changed since `sig` but the copy had unsaved changes: not pulled in yet. */
  outsideChanged?: boolean;
  /** The original can't be found (moved elsewhere or deleted). */
  missing?: boolean;
  /** The copy has changes not saved to the original yet (its content differs from `sig`). */
  unsaved?: boolean;
};

/**
 * One recorded change of a document (see DocumentStore.overwrite): kept on the backup of the content
 * it replaced, so a backup and the next one (or the document itself) are that change's before and after.
 * A "mark" is no change: a named snapshot of the content at that moment (made by the former 标记此刻),
 * kept however many changes follow.
 */
export type DocChange = {
  kind: "edit" | "client" | "original" | "restore" | "undo" | "redo" | "mark";
  summary: string;
  /** For edits: made by the AI or by the user. */
  author?: "agent" | "user";
  at: string;
};

/**
 * One step of a change made of several (manual edits saved together): replaying the first k steps on
 * the backup gives the content after k of them, so undo can take the change back one step at a time.
 * Kept next to the backup (`steps.json`), not in its meta: the ops can be large.
 */
export type HistoryStep = { id: string; label: string; ops: unknown[] };

/** Undo/redo stacks of a document (`docs/<id>/history.json`): ids of its backups, newest last. */
export type DocHistory = { undo: string[]; redo: string[] };

export type DocMeta = {
  id: string;
  name: string;
  format: DocFormat;
  ext: string;
  size: number;
  createdAt: string;
  /**
   * The file this one belongs to (itself for a file of its own): a derived file hangs under the file
   * whose conversation produced it, and shares that conversation.
   */
  rootId: string;
  source: DocSource;
  /** Set on the automatic backup kept when the document with this id was saved over. Hidden from lists. */
  backupOf?: string;
  /** On a backup: the change that replaced this content. */
  change?: DocChange;
  /** When the file was last saved over in place. */
  savedAt?: string;
  /**
   * A file picked from the computer for one chat message (`@` → 从电脑选择文件…): read-only
   * reference material, kept out of the workspace lists.
   */
  external?: boolean;
  /** Bound to the original file (imports only); `name` is that file's current name. */
  link?: DocLink;
};

/** Backups (history entries) kept per document; older ones are removed on the next change. */
export const KEEP_BACKUPS = 50;

const ID_PATTERN = /^d_[a-z0-9]{6,32}$/;

export class DocNotFoundError extends Error {}

/**
 * The workspace: one directory per document version, `docs/<id>/{meta.json,file.<ext>}`.
 * Imports are copied in (a bound import keeps its snapshot in step with the original, see DocLink);
 * every change creates a new document whose `source.parentIds` records lineage. All paths stay inside `root`.
 */
export class DocumentStore {
  readonly root: string;
  readonly docsDir: string;

  constructor(root: string = workspaceRoot()) {
    this.root = path.resolve(root);
    this.docsDir = path.join(this.root, "docs");
  }

  private dirOf(id: string): string {
    if (!ID_PATTERN.test(id)) throw new DocNotFoundError(`无效的文档 ID：${id}`);
    return path.join(this.docsDir, id);
  }

  filePath(meta: Pick<DocMeta, "id" | "ext">): string {
    return path.join(this.dirOf(meta.id), `file.${meta.ext}`);
  }

  async list(): Promise<DocMeta[]> {
    let entries: string[];
    try {
      entries = await readdir(this.docsDir);
    } catch {
      return [];
    }
    const metas = await Promise.all(
      entries.filter((e) => ID_PATTERN.test(e)).map((id) => this.get(id).catch(() => null)),
    );
    return metas
      .filter((m): m is DocMeta => m !== null)
      .sort((a, b) => a.createdAt.localeCompare(b.createdAt));
  }

  async get(id: string): Promise<DocMeta> {
    const meta = await this.rawMeta(id);
    const link = await this.readLink(id);
    return link ? { ...meta, link, name: linkedName(link.path, meta.ext) } : meta;
  }

  /** meta.json as stored, without the link: what writers of meta.json start from. */
  private async rawMeta(id: string): Promise<DocMeta> {
    try {
      return JSON.parse(await readFile(path.join(this.dirOf(id), "meta.json"), "utf8")) as DocMeta;
    } catch (error) {
      if (error instanceof DocNotFoundError) throw error;
      throw new DocNotFoundError(`找不到文档 ${id}。可先调用 doc_list 查看工作区中的文档。`);
    }
  }

  async readLink(id: string): Promise<DocLink | null> {
    try {
      return JSON.parse(await readFile(path.join(this.dirOf(id), "link.json"), "utf8")) as DocLink;
    } catch (error) {
      if (error instanceof DocNotFoundError) throw error;
      return null;
    }
  }

  async writeLink(id: string, link: DocLink): Promise<void> {
    const clean: DocLink = { ...link };
    if (!clean.outsideChanged) delete clean.outsideChanged;
    if (!clean.missing) delete clean.missing;
    if (!clean.unsaved) delete clean.unsaved;
    await writeJsonAtomic(path.join(this.dirOf(id), "link.json"), clean);
  }

  /** The document bound to `file` (same path, or same file id), if any. */
  async findLinked(file: string): Promise<DocMeta | null> {
    const st = await stat(file, { bigint: true }).catch(() => null);
    const resolved = path.resolve(file);
    for (const d of await this.list()) {
      if (!d.link) continue;
      if (path.resolve(d.link.path) === resolved) return d;
      if (st && d.link.dev === String(st.dev) && d.link.ino === String(st.ino)) return d;
    }
    return null;
  }

  /**
   * Import a file: copied into the workspace. With `link`, the document is bound to the original
   * (see DocLink); importing an already bound file returns its document.
   */
  async importFile(sourcePath: string, opts: { external?: boolean; link?: boolean } = {}): Promise<DocMeta> {
    const linkable = opts.link && !opts.external && path.extname(sourcePath).toLowerCase() !== ".doc";
    if (linkable) {
      const existing = await this.findLinked(sourcePath);
      if (existing) return existing;
    }
    const legacyDoc = path.extname(sourcePath).toLowerCase() === ".doc";
    const { format, ext } = legacyDoc ? { format: "word" as const, ext: "docx" } : formatForPath(sourcePath, { reference: opts.external });
    const id = newId();
    const dir = this.dirOf(id);
    await mkdir(dir, { recursive: true });
    const target = path.join(dir, `file.${ext}`);
    let convertedFrom: { ext: string; method: string; note: string } | undefined;
    try {
      if (legacyDoc) {
        const { convertDocToDocx } = await import("./formats/word/legacy");
        convertedFrom = { ext: "doc", ...(await convertDocToDocx(sourcePath, target)) };
      } else await copyFile(sourcePath, target);
    } catch (error) {
      await rm(dir, { recursive: true, force: true });
      throw error;
    }
    const meta: DocMeta = {
      id,
      name: safeDocName(legacyDoc ? `${path.basename(sourcePath, path.extname(sourcePath))}.docx` : path.basename(sourcePath)),
      format,
      ext,
      size: (await stat(target)).size,
      createdAt: new Date().toISOString(),
      rootId: id,
      source: { kind: "import", originalPath: sourcePath, ...(convertedFrom ? { convertedFrom } : {}) },
      ...(opts.external ? { external: true } : {}),
    };
    try {
      if (linkable) {
        const st = await stat(sourcePath, { bigint: true });
        await this.writeLink(id, {
          path: path.resolve(sourcePath),
          dev: String(st.dev),
          ino: String(st.ino),
          size: Number(st.size),
          mtimeMs: Number(st.mtimeMs),
          sig: await fileSignature(target),
        });
      }
      await writeJsonAtomic(path.join(dir, "meta.json"), meta);
    } catch (error) {
      await rm(dir, { recursive: true, force: true });
      throw error;
    }
    return linkable ? this.get(id) : meta;
  }

  /**
   * Create a derived document. `write` receives the target file path to fill. `owner`: the file whose
   * conversation produced it (it hangs under that file's root); null makes it a file of its own;
   * omitted, it goes under its first parent.
   */
  async create(opts: {
    name: string;
    ext: string;
    parentIds: string[];
    tool: string;
    summary: string;
    owner?: string | null;
    write: (filePath: string) => Promise<void>;
  }): Promise<DocMeta> {
    const { format } = formatForPath(`x.${opts.ext}`);
    const parents = await Promise.all(opts.parentIds.map((p) => this.get(p)));
    const owner = opts.owner ? await this.get(opts.owner).catch(() => undefined) : undefined;
    const id = newId();
    const dir = this.dirOf(id);
    await mkdir(dir, { recursive: true });
    const target = path.join(dir, `file.${opts.ext}`);
    try {
      await opts.write(target);
      const meta: DocMeta = {
        id,
        name: safeDocName(opts.name),
        format,
        ext: opts.ext,
        size: (await stat(target)).size,
        createdAt: new Date().toISOString(),
        rootId: opts.owner === null ? id : (owner?.rootId ?? parents[0]?.rootId ?? id),
        source: { kind: "derived", parentIds: opts.parentIds, tool: opts.tool, summary: opts.summary },
      };
      // meta.json is written last, so list() never sees a half-written document.
      await writeJsonAtomic(path.join(dir, "meta.json"), meta);
      return meta;
    } catch (error) {
      await rm(dir, { recursive: true, force: true });
      throw error;
    }
  }

  /**
   * Save `sourcePath` over document `id` in place, keeping the old file as a hidden backup (same
   * lineage, `backupOf: id`) that records `change`: the backups are the document's history. Only the
   * newest KEEP_BACKUPS are kept. `ext` changes the file type (an .xls saved as .xlsx); a document
   * bound to an original stays bound (see DocLink). `stack` says how the undo/redo stacks move
   * (default: a new change, which can be undone and clears redo).
   */
  async overwrite(
    id: string,
    sourcePath: string,
    change: Omit<DocChange, "at"> = { kind: "edit", summary: "" },
    opts: {
      ext?: string;
      stack?: (h: DocHistory, backupId: string) => DocHistory;
      /** The change's steps (see HistoryStep), when it is made of several. */
      steps?: HistoryStep[];
    } = {},
  ): Promise<DocMeta> {
    const meta = { ...(await this.rawMeta(id)), name: (await this.get(id)).name };
    const at = new Date().toISOString();
    const backupId = await this.writeBackup(id, meta, this.filePath(meta), { ...change, at }, opts.steps);
    const ext = opts.ext && opts.ext !== meta.ext ? opts.ext : undefined;
    const next = ext ? await this.replaceWithType(id, sourcePath, ext, at) : await this.replaceFile(id, sourcePath, { savedAt: at });
    const history = await this.history(id);
    const stacked = (opts.stack ?? pushChange)(history, backupId);
    // Marks are kept: only the backups of changes count.
    const backups = (await this.list()).filter((d) => d.backupOf === id && d.change?.kind !== "mark");
    const dropped = new Set(backups.slice(0, Math.max(0, backups.length - KEEP_BACKUPS)).map((b) => b.id));
    for (const old of dropped) await this.remove(old);
    await this.writeHistory(id, { undo: stacked.undo.filter((b) => !dropped.has(b)), redo: stacked.redo.filter((b) => !dropped.has(b)) });
    return next;
  }

  /**
   * Keep `sourcePath` (content of the same type, e.g. the original about to be saved over) in the
   * document's history as a mark: shown and restorable like any entry, kept however many changes
   * follow, and not on the undo stack. The document itself is untouched.
   */
  async keepCopy(id: string, sourcePath: string, summary: string): Promise<DocMeta> {
    const meta = { ...(await this.rawMeta(id)), name: (await this.get(id)).name };
    const backupId = await this.writeBackup(id, meta, sourcePath, { kind: "mark", summary, at: new Date().toISOString() });
    return this.get(backupId);
  }

  /** A backup of `id` holding `sourcePath`: a plain workspace document (no link), named after the current name. */
  private async writeBackup(id: string, meta: DocMeta, sourcePath: string, change: DocChange, steps?: HistoryStep[]): Promise<string> {
    const backupId = newId();
    const backupDir = this.dirOf(backupId);
    await mkdir(backupDir, { recursive: true });
    try {
      await copyFile(sourcePath, path.join(backupDir, `file.${meta.ext}`));
      const backup: DocMeta = {
        ...meta,
        id: backupId,
        name: derivedName(meta.name, "保存前", meta.ext),
        size: (await stat(sourcePath)).size,
        createdAt: change.at,
        backupOf: id,
        change,
        // An import's backup keeps its lineage through rootId; it has no parents of its own.
        source: meta.source.kind === "derived" ? meta.source : { kind: "derived", parentIds: [], tool: "backup", summary: "保存前的备份" },
      };
      delete backup.savedAt;
      if (steps && steps.length > 1) await writeJsonAtomic(path.join(backupDir, "steps.json"), steps);
      await writeJsonAtomic(path.join(backupDir, "meta.json"), backup);
    } catch (error) {
      await rm(backupDir, { recursive: true, force: true });
      throw error;
    }
    return backupId;
  }

  /** 独立为文件: a derived file leaves the file it hangs under and becomes a file of its own (its own conversation). */
  async detach(id: string): Promise<DocMeta> {
    const meta = await this.rawMeta(id);
    if (meta.backupOf) throw new Error("变更记录不能移到文件列表顶层");
    if (meta.rootId === id) return this.get(id);
    await writeJsonAtomic(path.join(this.dirOf(id), "meta.json"), { ...meta, rootId: id });
    return this.get(id);
  }

  /** The steps of the change recorded on backup `backupId` (null: one step, or not recorded). */
  async readSteps(backupId: string): Promise<HistoryStep[] | null> {
    try {
      const steps = JSON.parse(await readFile(path.join(this.dirOf(backupId), "steps.json"), "utf8")) as unknown;
      return Array.isArray(steps) && steps.length > 1 ? (steps as HistoryStep[]) : null;
    } catch {
      return null;
    }
  }

  /** The change on backup `backupId` now has only `steps` (its last ones were undone): its summary follows. */
  async keepSteps(backupId: string, steps: HistoryStep[]): Promise<void> {
    const meta = await this.rawMeta(backupId);
    if (!meta.change) return;
    const file = path.join(this.dirOf(backupId), "steps.json");
    if (steps.length > 1) await writeJsonAtomic(file, steps);
    else await rm(file, { force: true });
    await writeJsonAtomic(path.join(this.dirOf(backupId), "meta.json"), {
      ...meta,
      change: { ...meta.change, summary: steps.map((s) => s.label).join("；").slice(0, 300) },
    });
  }

  /** The document's undo/redo stacks (backup ids, newest last). */
  async history(id: string): Promise<DocHistory> {
    try {
      const h = JSON.parse(await readFile(path.join(this.dirOf(id), "history.json"), "utf8")) as Partial<DocHistory>;
      return { undo: Array.isArray(h.undo) ? h.undo : [], redo: Array.isArray(h.redo) ? h.redo : [] };
    } catch (error) {
      if (error instanceof DocNotFoundError) throw error;
      return { undo: [], redo: [] };
    }
  }

  private async writeHistory(id: string, h: DocHistory): Promise<void> {
    await writeJsonAtomic(path.join(this.dirOf(id), "history.json"), h);
  }

  /** Replace the file with one of another type: the name follows; a binding to the original stays (see DocLink). */
  private async replaceWithType(id: string, sourcePath: string, ext: string, savedAt: string): Promise<DocMeta> {
    const meta = await this.rawMeta(id);
    const { format } = formatForPath(`x.${ext}`);
    const target = path.join(this.dirOf(id), `file.${ext}`);
    const tmp = tmpName(target);
    try {
      await copyFile(sourcePath, tmp);
      await rename(tmp, target);
    } catch (error) {
      await rm(tmp, { force: true }).catch(() => {});
      throw error;
    }
    const current = await this.get(id);
    const name = safeDocName(`${current.name.replace(/\.[^.]+$/, "")}.${ext}`);
    const next: DocMeta = { ...meta, name, format, ext, savedAt, size: (await stat(target)).size };
    await writeJsonAtomic(path.join(this.dirOf(id), "meta.json"), next);
    await rm(this.filePath(meta), { force: true });
    return this.get(id);
  }

  async replaceFile(id: string, sourcePath: string, patch: Partial<Pick<DocMeta, "savedAt">> = {}): Promise<DocMeta> {
    const meta = await this.rawMeta(id);
    const target = this.filePath(meta);
    // Random, not just the pid: worker threads share it.
    const tmp = tmpName(target);
    try {
      await copyFile(sourcePath, tmp);
      await rename(tmp, target);
    } catch (error) {
      await rm(tmp, { force: true }).catch(() => {});
      throw error;
    }
    const next: DocMeta = { ...meta, ...patch, size: (await stat(target)).size };
    await writeJsonAtomic(path.join(this.dirOf(id), "meta.json"), next);
    return this.get(id);
  }

  async remove(id: string): Promise<void> {
    await rm(this.dirOf(id), { recursive: true, force: true });
  }
}

/**
 * A bound document's name: its original's, with the copy's extension when the copy is of another type
 * ("报表.xls" whose edits are kept as .xlsx → "报表.xlsx", the file 保存 will write).
 */
function linkedName(original: string, ext: string): string {
  const base = path.basename(original);
  const own = path.extname(base).slice(1).toLowerCase();
  return safeDocName(own === ext ? base : `${path.basename(base, path.extname(base))}.${ext}`);
}

/** size:sha1, streamed so a large workbook is neither held in memory nor hashed in one block. */
/** fileSignature of a file holding `data`. */
export function dataSignature(data: Buffer): string {
  return `${data.length}:${createHash("sha1").update(data).digest("hex")}`;
}

export async function fileSignature(file: string): Promise<string> {
  const hash = createHash("sha1");
  let size = 0;
  for await (const chunk of createReadStream(file)) {
    size += (chunk as Buffer).length;
    hash.update(chunk as Buffer);
  }
  return `${size}:${hash.digest("hex")}`;
}

/** A new change: it can be undone, and what was undone before can no longer be redone. */
const pushChange = (h: DocHistory, backupId: string): DocHistory => ({ undo: [...h.undo, backupId], redo: [] });

function newId(): string {
  return `d_${Date.now().toString(36)}${randomBytes(4).toString("hex")}`;
}

/** A temp file next to `file`, unique across processes and the worker threads of one process. */
const tmpName = (file: string) => `${file}.${process.pid}.${randomBytes(4).toString("hex")}.tmp`;

async function writeJsonAtomic(file: string, value: unknown) {
  const tmp = tmpName(file);
  try {
    await writeFile(tmp, JSON.stringify(value, null, 2));
    await rename(tmp, file);
  } catch (error) {
    await rm(tmp, { force: true }).catch(() => {});
    throw error;
  }
}

/** Derived file name: "销售.xlsx" + "清洗" -> "销售（清洗）.xlsx". */
export function derivedName(baseName: string, label: string, ext = "xlsx"): string {
  const stem = baseName.replace(/\.[^.]+$/, "").replace(/（[^）]*）$/, "");
  return safeDocName(`${stem}（${label}）.${ext}`);
}

/** Longest file-name stem kept (the extension is extra). */
export const MAX_NAME_STEM = 120;
const RESERVED = /^(con|prn|aux|nul|com[1-9]|lpt[1-9])$/i;

/**
 * A document name that is also a safe Windows file name (it is used when the user exports or saves a
 * copy): characters Windows forbids and control characters become "_", trailing dots and spaces go,
 * device names (CON, NUL, COM1…) get a "_", and the stem is capped. The extension is kept.
 */
export function safeDocName(name: string): string {
  const clean = (s: string) => s.replace(/[<>:"/\\|?*\u0000-\u001f\u007f]/g, "_");
  const m = /^(.*)(\.[A-Za-z0-9]{1,8})$/.exec(name.trim());
  let stem = clean(m ? m[1]! : name.trim());
  const ext = m ? m[2]! : "";
  stem = Array.from(stem).slice(0, MAX_NAME_STEM).join("");
  stem = stem.replace(/[. ]+$/, "").trim();
  if (!stem) stem = "未命名";
  // Windows reserves the device name before the first dot too (CON.backup.xlsx).
  stem = stem.replace(/^[^.]*/, (head) => (RESERVED.test(head.trim()) ? `${head.trimEnd()}_` : head));
  return `${stem}${ext}`;
}
