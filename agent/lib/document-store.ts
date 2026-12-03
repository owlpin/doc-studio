import { createHash, randomBytes } from "node:crypto";
import { constants as fsConstants, createReadStream } from "node:fs";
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
 * app only). The workspace file stays a snapshot of it: readers never touch the original. Saving writes
 * the snapshot back to `path`; the desktop app follows renames (same folder, same file id) and pulls
 * in edits made outside.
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
  /** The original changed but the document had unsaved changes: not pulled in yet. */
  stale?: boolean;
  /** The original can't be found (moved elsewhere or deleted). */
  missing?: boolean;
  /** The last save couldn't be written to the original (e.g. locked): written once possible. */
  unpushed?: boolean;
};

/**
 * One recorded change of a document (see DocumentStore.overwrite): kept on the backup of the content
 * it replaced, so a backup and the next one (or the document itself) are that change's before and after.
 */
export type DocChange = {
  kind: "edit" | "client" | "original" | "restore" | "undo" | "redo";
  summary: string;
  /** For edits: made by the AI or by the user. */
  author?: "agent" | "user";
  at: string;
};

/** Undo/redo stacks of a document (`docs/<id>/history.json`): ids of its backups, newest last. */
export type DocHistory = { undo: string[]; redo: string[] };

export type DocMeta = {
  id: string;
  name: string;
  format: DocFormat;
  ext: string;
  size: number;
  createdAt: string;
  /** Id of the imported document this version descends from (itself for imports). */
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

/** `source.tool` of a .docx converted from a .doc by openFile (`summary` is the .doc's path). */
const DOC_CONVERT = "doc-convert";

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
    return link ? { ...meta, link, name: safeDocName(path.basename(link.path)) } : meta;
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
    if (!clean.stale) delete clean.stale;
    if (!clean.missing) delete clean.missing;
    if (!clean.unpushed) delete clean.unpushed;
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
   * The current file folder (`folder.json`: the folder of the window used last): where a new document
   * with no source in a known folder is written as a real file. Null until set.
   */
  async filesFolder(): Promise<string | null> {
    return (await this.readFolders()).path ?? null;
  }

  /** Every folder opened so far (each window shows one), the current one first. */
  async knownFolders(): Promise<string[]> {
    const f = await this.readFolders();
    return [...new Set([...(f.path ? [f.path] : []), ...f.folders])];
  }

  /** The folders whose windows were open when the app last quit (reopened at launch). */
  async openFolders(): Promise<string[]> {
    return (await this.readFolders()).open;
  }

  /** Make `dir` the current folder (and a known one). */
  async setFilesFolder(dir: string): Promise<void> {
    if (!path.isAbsolute(dir)) throw new Error("文件夹路径必须是绝对路径");
    const p = path.resolve(dir);
    await mkdir(p, { recursive: true });
    const f = await this.readFolders();
    if (f.path === p && f.folders.includes(p)) return;
    await this.writeFolders({ ...f, path: p, folders: [p, ...f.folders.filter((x) => x !== p)] });
  }

  /** Take `dir` off the known folders (its files and documents stay); a current `dir` gives way to `next`. */
  async forgetFolder(dir: string, next?: string): Promise<void> {
    const p = path.resolve(dir);
    const f = await this.readFolders();
    const folders = f.folders.filter((x) => x !== p);
    const current = f.path === p ? (next ? path.resolve(next) : folders[0]) : f.path;
    await this.writeFolders({ ...f, ...(current ? { path: current } : {}), folders, open: f.open.filter((x) => x !== p) });
  }

  async setOpenFolders(dirs: string[]): Promise<void> {
    const f = await this.readFolders();
    await this.writeFolders({ ...f, open: [...new Set(dirs.map((d) => path.resolve(d)))] });
  }

  private async readFolders(): Promise<{ path?: string; folders: string[]; open: string[] }> {
    const abs = (x: unknown): x is string => typeof x === "string" && path.isAbsolute(x);
    try {
      const raw = JSON.parse(await readFile(path.join(this.root, "folder.json"), "utf8")) as { path?: unknown; folders?: unknown; open?: unknown };
      return {
        ...(abs(raw.path) ? { path: raw.path } : {}),
        folders: Array.isArray(raw.folders) ? raw.folders.filter(abs) : [],
        open: Array.isArray(raw.open) ? raw.open.filter(abs) : [],
      };
    } catch {
      return { folders: [], open: [] };
    }
  }

  private async writeFolders(f: { path?: string; folders: string[]; open: string[] }) {
    await mkdir(this.root, { recursive: true });
    await writeJsonAtomic(path.join(this.root, "folder.json"), f);
  }

  /**
   * Open a file on the computer as a document bound to it (the same document when it already is). A
   * legacy .doc can't be written back: it is converted once to a .docx next to it, which is opened.
   */
  async openFile(file: string): Promise<DocMeta> {
    if (path.extname(file).toLowerCase() !== ".doc") return this.importFile(file, { link: true });
    const original = path.resolve(file);
    const converted = (await this.list()).find(
      (d) => d.link && !d.link.missing && !d.backupOf && d.source.kind === "derived" && d.source.tool === DOC_CONVERT && d.source.summary === original,
    );
    if (converted) return converted;
    const { convertDocToDocx } = await import("./formats/word/legacy");
    return this.create({
      name: `${path.basename(original, path.extname(original))}.docx`,
      ext: "docx",
      parentIds: [],
      tool: DOC_CONVERT,
      summary: original,
      dir: path.dirname(original),
      write: async (target) => void (await convertDocToDocx(original, target)),
    });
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
   * Create a document. `write` receives the target file path to fill. With a file folder set (or `dir`),
   * the document is also written there as a real file, named uniquely, and bound to it: next to its
   * first parent when that one is in the folder, else at the folder's top.
   */
  async create(opts: {
    name: string;
    ext: string;
    parentIds: string[];
    tool: string;
    summary: string;
    write: (filePath: string) => Promise<void>;
    /** Folder for the real file (default: see above). */
    dir?: string;
  }): Promise<DocMeta> {
    const { format } = formatForPath(`x.${opts.ext}`);
    const parents = await Promise.all(opts.parentIds.map((p) => this.get(p)));
    const id = newId();
    const dir = this.dirOf(id);
    await mkdir(dir, { recursive: true });
    const target = path.join(dir, `file.${opts.ext}`);
    let real: string | null = null;
    try {
      await opts.write(target);
      const outDir = opts.dir ?? (await this.outputDir(parents[0]));
      if (outDir) {
        real = await writeUnique(outDir, safeDocName(opts.name), target);
        const st = await stat(real, { bigint: true });
        await this.writeLink(id, {
          path: real,
          dev: String(st.dev),
          ino: String(st.ino),
          size: Number(st.size),
          mtimeMs: Number(st.mtimeMs),
          sig: await fileSignature(target),
        });
      }
      const meta: DocMeta = {
        id,
        name: safeDocName(opts.name),
        format,
        ext: opts.ext,
        size: (await stat(target)).size,
        createdAt: new Date().toISOString(),
        rootId: parents[0]?.rootId ?? id,
        source: { kind: "derived", parentIds: opts.parentIds, tool: opts.tool, summary: opts.summary },
      };
      // meta.json is written last, so list() never sees a half-written document.
      await writeJsonAtomic(path.join(dir, "meta.json"), meta);
      return real ? this.get(id) : meta;
    } catch (error) {
      await rm(dir, { recursive: true, force: true });
      if (real) await rm(real, { force: true }).catch(() => {});
      throw error;
    }
  }

  /**
   * Bind a document to an existing `file` (its original, say). With `pull`, the file's content is taken
   * in at the next check of the bound files (the snapshot it replaces stays in the history); without,
   * the two are taken to hold the same content.
   */
  async bindToFile(id: string, file: string, opts: { pull?: boolean } = {}): Promise<DocMeta> {
    const meta = await this.get(id);
    const st = await stat(file, { bigint: true });
    if (!st.isFile()) throw new Error("不是文件");
    await this.writeLink(id, {
      path: path.resolve(file),
      dev: String(st.dev),
      ino: String(st.ino),
      // An impossible size makes the next check compare contents (and pull the file in when they differ).
      size: opts.pull ? -1 : Number(st.size),
      mtimeMs: Number(st.mtimeMs),
      sig: await fileSignature(this.filePath(meta)),
    });
    return this.get(id);
  }

  /**
   * Bind an unbound document to a new file in `dir` holding its current content (named after it,
   * numbered when taken). Returns the document with its link.
   */
  async bindToNewFile(id: string, dir: string): Promise<DocMeta> {
    const meta = await this.get(id);
    if (meta.link) throw new Error(`「${meta.name}」已经关联了文件`);
    const snapshot = this.filePath(meta);
    const file = await writeUnique(dir, safeDocName(meta.name), snapshot);
    try {
      const st = await stat(file, { bigint: true });
      await this.writeLink(id, {
        path: file,
        dev: String(st.dev),
        ino: String(st.ino),
        size: Number(st.size),
        mtimeMs: Number(st.mtimeMs),
        sig: await fileSignature(snapshot),
      });
    } catch (error) {
      await rm(file, { force: true }).catch(() => {});
      throw error;
    }
    return this.get(id);
  }

  /** Where `create` writes the real file for a document derived from `parent`; null without a file folder. */
  private async outputDir(parent: DocMeta | undefined): Promise<string | null> {
    const folder = await this.filesFolder();
    if (!folder) return null;
    const near = parent?.link && !parent.link.missing ? path.dirname(parent.link.path) : null;
    return near && (await this.knownFolders()).some((k) => isInside(k, near)) ? near : folder;
  }

  /**
   * Save `sourcePath` over document `id` in place, keeping the old file as a hidden backup (same
   * lineage, `backupOf: id`) that records `change`: the backups are the document's history. Only the
   * newest KEEP_BACKUPS are kept. `ext` changes the file type (an .xls saved as .xlsx); a bound
   * document is rebound to a new file of that type next to its old one, which stays. `stack` says how the undo/redo stacks move
   * (default: a new change, which can be undone and clears redo).
   */
  async overwrite(
    id: string,
    sourcePath: string,
    change: Omit<DocChange, "at"> = { kind: "edit", summary: "" },
    opts: { ext?: string; stack?: (h: DocHistory, backupId: string) => DocHistory } = {},
  ): Promise<DocMeta> {
    // The backup is a plain workspace document: no link, named after the current name.
    const meta = { ...(await this.rawMeta(id)), name: (await this.get(id)).name };
    const backupId = newId();
    const backupDir = this.dirOf(backupId);
    await mkdir(backupDir, { recursive: true });
    const at = new Date().toISOString();
    try {
      await copyFile(this.filePath(meta), path.join(backupDir, `file.${meta.ext}`));
      const backup: DocMeta = {
        ...meta,
        id: backupId,
        name: derivedName(meta.name, "保存前", meta.ext),
        createdAt: at,
        backupOf: id,
        change: { ...change, at },
        // An import's backup keeps its lineage through rootId; it has no parents of its own.
        source: meta.source.kind === "derived" ? meta.source : { kind: "derived", parentIds: [], tool: "backup", summary: "保存前的备份" },
      };
      delete backup.savedAt;
      await writeJsonAtomic(path.join(backupDir, "meta.json"), backup);
    } catch (error) {
      await rm(backupDir, { recursive: true, force: true });
      throw error;
    }
    const ext = opts.ext && opts.ext !== meta.ext ? opts.ext : undefined;
    const next = ext ? await this.replaceWithType(id, sourcePath, ext, at) : await this.replaceFile(id, sourcePath, { savedAt: at });
    const history = await this.history(id);
    const stacked = (opts.stack ?? pushChange)(history, backupId);
    const backups = (await this.list()).filter((d) => d.backupOf === id);
    const dropped = new Set(backups.slice(0, Math.max(0, backups.length - KEEP_BACKUPS)).map((b) => b.id));
    for (const old of dropped) await this.remove(old);
    await this.writeHistory(id, { undo: stacked.undo.filter((b) => !dropped.has(b)), redo: stacked.redo.filter((b) => !dropped.has(b)) });
    return next;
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

  /** Replace the file with one of another type: the name follows, a binding to the old original goes. */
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
    // A bound document gets a file of the new type next to its old one (which is left as it was).
    let link: DocLink | null = null;
    if (current.link && !current.link.missing) {
      const file = await writeUnique(path.dirname(current.link.path), name, target).catch(() => null);
      const st = file ? await stat(file, { bigint: true }) : null;
      if (file && st)
        link = { path: file, dev: String(st.dev), ino: String(st.ino), size: Number(st.size), mtimeMs: Number(st.mtimeMs), sig: await fileSignature(target) };
    }
    const next: DocMeta = { ...meta, name, format, ext, savedAt, size: (await stat(target)).size };
    await writeJsonAtomic(path.join(this.dirOf(id), "meta.json"), next);
    await rm(this.filePath(meta), { force: true });
    if (link) await this.writeLink(id, link);
    else await rm(path.join(this.dirOf(id), "link.json"), { force: true });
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

/** size:sha1, streamed so a large workbook is neither held in memory nor hashed in one block. */
export async function fileSignature(file: string): Promise<string> {
  const hash = createHash("sha1");
  let size = 0;
  for await (const chunk of createReadStream(file)) {
    size += (chunk as Buffer).length;
    hash.update(chunk as Buffer);
  }
  return `${size}:${hash.digest("hex")}`;
}

/** Whether `dir` is `folder` or inside it. */
export function isInside(folder: string, dir: string): boolean {
  const rel = path.relative(path.resolve(folder), path.resolve(dir));
  return rel === "" || (!rel.startsWith("..") && !path.isAbsolute(rel));
}

/**
 * Copy `source` into `dir` as `name`, or "名（2）.ext", "名（3）.ext"… when taken (never overwriting a
 * file). Returns the path written.
 */
async function writeUnique(dir: string, name: string, source: string): Promise<string> {
  await mkdir(dir, { recursive: true });
  const ext = path.extname(name);
  const stem = name.slice(0, name.length - ext.length);
  for (let i = 1; i < 1000; i++) {
    const file = path.join(dir, i === 1 ? name : `${stem}（${i}）${ext}`);
    try {
      await copyFile(source, file, fsConstants.COPYFILE_EXCL);
      return file;
    } catch (error) {
      if ((error as NodeJS.ErrnoException).code !== "EEXIST") {
        await rm(file, { force: true }).catch(() => {});
        throw error;
      }
    }
  }
  throw new Error(`「${name}」重名的文件太多`);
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
