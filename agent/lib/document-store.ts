import { randomBytes } from "node:crypto";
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
  /** When the file was last saved over in place. */
  savedAt?: string;
  /**
   * A file picked from the computer for one chat message (`@` → 从电脑选择文件…): read-only
   * reference material, kept out of the workspace lists.
   */
  external?: boolean;
};

/** Backups kept per document; older ones are removed on the next save. */
const KEEP_BACKUPS = 5;

const ID_PATTERN = /^d_[a-z0-9]{6,32}$/;

export class DocNotFoundError extends Error {}

/**
 * The workspace: one directory per document version, `docs/<id>/{meta.json,file.<ext>}`.
 * Originals are copied in on import and never modified; every change creates a new
 * document whose `source.parentIds` records lineage. All paths stay inside `root`.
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
    try {
      return JSON.parse(await readFile(path.join(this.dirOf(id), "meta.json"), "utf8")) as DocMeta;
    } catch (error) {
      if (error instanceof DocNotFoundError) throw error;
      throw new DocNotFoundError(`找不到文档 ${id}。可先调用 doc_list 查看工作区中的文档。`);
    }
  }

  async importFile(sourcePath: string, opts: { external?: boolean } = {}): Promise<DocMeta> {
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
    await writeJsonAtomic(path.join(dir, "meta.json"), meta);
    return meta;
  }

  /** Create a derived document. `write` receives the target file path to fill. */
  async create(opts: {
    name: string;
    ext: string;
    parentIds: string[];
    tool: string;
    summary: string;
    write: (filePath: string) => Promise<void>;
  }): Promise<DocMeta> {
    const { format } = formatForPath(`x.${opts.ext}`);
    const parents = await Promise.all(opts.parentIds.map((p) => this.get(p)));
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
        rootId: parents[0]?.rootId ?? id,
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
   * Replace a document's file with `sourcePath` (an external edit of a version nothing else
   * builds on yet). Atomic: readers see the old file or the new one.
   */
  /**
   * Save `sourcePath` over document `id` in place, keeping the old file as a hidden backup
   * version (same lineage, `backupOf: id`). Only the newest KEEP_BACKUPS backups are kept.
   */
  async overwrite(id: string, sourcePath: string): Promise<DocMeta> {
    const meta = await this.get(id);
    const backupId = newId();
    const backupDir = this.dirOf(backupId);
    await mkdir(backupDir, { recursive: true });
    try {
      await copyFile(this.filePath(meta), path.join(backupDir, `file.${meta.ext}`));
      const backup: DocMeta = {
        ...meta,
        id: backupId,
        name: derivedName(meta.name, "保存前", meta.ext),
        createdAt: new Date().toISOString(),
        backupOf: id,
        // An import's backup keeps its lineage through rootId; it has no parents of its own.
        source: meta.source.kind === "derived" ? meta.source : { kind: "derived", parentIds: [], tool: "backup", summary: "保存前的备份" },
      };
      delete backup.savedAt;
      await writeJsonAtomic(path.join(backupDir, "meta.json"), backup);
    } catch (error) {
      await rm(backupDir, { recursive: true, force: true });
      throw error;
    }
    const next = await this.replaceFile(id, sourcePath, { savedAt: new Date().toISOString() });
    const backups = (await this.list()).filter((d) => d.backupOf === id);
    for (const old of backups.slice(0, Math.max(0, backups.length - KEEP_BACKUPS))) await this.remove(old.id);
    return next;
  }

  async replaceFile(id: string, sourcePath: string, patch: Partial<Pick<DocMeta, "savedAt">> = {}): Promise<DocMeta> {
    const meta = await this.get(id);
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
    return next;
  }

  async remove(id: string): Promise<void> {
    await rm(this.dirOf(id), { recursive: true, force: true });
  }

  /** Append one JSON line to the workspace audit log. */
  async audit(entry: Record<string, unknown>): Promise<void> {
    await mkdir(this.root, { recursive: true });
    const { appendFile } = await import("node:fs/promises");
    await appendFile(
      path.join(this.root, "audit.jsonl"),
      JSON.stringify({ at: new Date().toISOString(), ...entry }) + "\n",
    );
  }
}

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
