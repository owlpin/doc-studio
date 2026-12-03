// A folder shown in a window's sidebar (each window shows one): its tree, a watch that says when it
// changed, and the file operations the sidebar offers (rename, move, new folder, move to trash). Every
// path from the renderer is checked to be inside the folder. Documents bound to a file that is renamed or
// moved here follow it. No Electron imports, so the logic can be tested in Node.
import { constants as fsConstants, watch, type FSWatcher } from "node:fs";
import { copyFile, mkdir, readdir, rename, stat } from "node:fs/promises";
import path from "node:path";
import { isInside, type DocMeta, type DocumentStore } from "../agent/lib/document-store";

/** File types the sidebar lists: the ones a document can be opened from (.doc is converted to .docx). */
export const TREE_EXTENSIONS = new Set(["xlsx", "xlsm", "xls", "csv", "docx", "doc", "md"]);
/** Folders never listed: tool caches and the like, often huge. */
const SKIP_DIRS = new Set(["node_modules", "__pycache__", "$RECYCLE.BIN", "System Volume Information"]);
const MAX_ENTRIES = 5000;
const MAX_DEPTH = 8;

export type FileNode = { name: string; path: string; dir?: true; children?: FileNode[] };
export type FileTree = {
  root: string | null;
  nodes: FileNode[];
  truncated: boolean;
  /** The folders of the open windows (filled in by the IPC handler). */
  open?: string[];
};

export type FilesFolderDeps = {
  /** The folder (absolute). */
  root: string;
  store: DocumentStore;
  /** Move a file or folder to the system trash. */
  trash: (file: string) => Promise<void>;
  /** A document whose file went to the trash: drop it from the app (drafts, client sessions, backups). */
  forget: (docId: string) => Promise<void>;
  /** A document was newly bound to a file (start following it). */
  track?: (docId: string) => Promise<void>;
  /** The folder's contents changed (debounced). */
  onChanged: () => void;
  debounceMs?: number;
};

export class FilesFolder {
  private watcher: FSWatcher | null = null;
  private timer: NodeJS.Timeout | undefined;
  private closed = false;
  readonly root: string;

  constructor(private readonly deps: FilesFolderDeps) {
    this.root = path.resolve(deps.root);
  }

  /** Watch the folder. */
  async start(): Promise<void> {
    if (this.closed || this.watcher) return;
    const root = this.root;
    await mkdir(root, { recursive: true }).catch(() => {});
    try {
      const w = watch(root, { recursive: true }, () => this.changed());
      w.on("error", () => {
        w.close();
        if (this.watcher === w) this.watcher = null;
        this.changed();
      });
      this.watcher = w;
    } catch {
      // Folder gone: the tree shows it empty until it is chosen again.
    }
    this.changed();
  }

  close(): void {
    this.closed = true;
    this.watcher?.close();
    this.watcher = null;
    clearTimeout(this.timer);
  }

  private changed() {
    if (this.closed) return;
    clearTimeout(this.timer);
    this.timer = setTimeout(() => this.deps.onChanged(), this.deps.debounceMs ?? 200);
  }

  /** The folder's listable files and its folders, folders first, by name. */
  async tree(): Promise<FileTree> {
    const root = this.root;
    let count = 0;
    let truncated = false;
    const walk = async (dir: string, depth: number): Promise<FileNode[]> => {
      const entries = await readdir(dir, { withFileTypes: true }).catch(() => []);
      const nodes: FileNode[] = [];
      for (const e of entries) {
        if (count >= MAX_ENTRIES) {
          truncated = true;
          break;
        }
        if (e.name.startsWith(".") || e.name.startsWith("~$")) continue;
        const p = path.join(dir, e.name);
        if (e.isDirectory()) {
          if (SKIP_DIRS.has(e.name)) continue;
          count++;
          nodes.push({ name: e.name, path: p, dir: true, children: depth < MAX_DEPTH ? await walk(p, depth + 1) : [] });
        } else if (e.isFile() && TREE_EXTENSIONS.has(path.extname(e.name).slice(1).toLowerCase())) {
          count++;
          nodes.push({ name: e.name, path: p });
        }
      }
      return nodes.sort((a, b) => Number(Boolean(b.dir)) - Number(Boolean(a.dir)) || a.name.localeCompare(b.name, "zh-CN", { numeric: true }));
    };
    return { root, nodes: await walk(root, 0), truncated };
  }

  /** The document of a file in the folder (bound to it; a .doc becomes a .docx next to it). */
  async open(file: string): Promise<DocMeta> {
    const p = await this.inside(file);
    const st = await stat(p).catch(() => null);
    if (!st?.isFile()) throw new Error(`找不到「${path.basename(p)}」`);
    const existing = await this.deps.store.findLinked(p);
    if (existing) return existing;
    const meta = await this.deps.store.openFile(p);
    if (meta.link) await this.deps.track?.(meta.id).catch(() => {});
    return meta;
  }

  /** Rename a file or folder in place; a file keeps its extension. Returns the new path. */
  async rename(file: string, newName: string): Promise<string> {
    const p = await this.inside(file, { notRoot: true });
    const st = await stat(p);
    let name = cleanName(newName);
    const ext = path.extname(p);
    if (!st.isDirectory() && path.extname(name).toLowerCase() !== ext.toLowerCase()) name += ext;
    const next = path.join(path.dirname(p), name);
    if (next === p) return p;
    // A change of case only is the same file on case-insensitive disks.
    if (next.toLowerCase() !== p.toLowerCase() && (await exists(next))) throw new Error(`已经有一个叫「${name}」的${st.isDirectory() ? "文件夹" : "文件"}`);
    await rename(p, next);
    await this.relink(p, next);
    return next;
  }

  /** Move a file or folder into `destDir` (in the folder). Returns the new path. */
  async move(file: string, destDir: string): Promise<string> {
    const p = await this.inside(file, { notRoot: true });
    const dest = await this.inside(destDir);
    if (!(await stat(dest)).isDirectory()) throw new Error("只能移动到文件夹里");
    if (isInside(p, dest)) throw new Error("不能把文件夹移到它自己里面");
    const next = path.join(dest, path.basename(p));
    if (next === p) return p;
    if (await exists(next)) throw new Error(`「${path.basename(dest)}」里已经有「${path.basename(p)}」`);
    await rename(p, next);
    await this.relink(p, next);
    return next;
  }

  /**
   * 创建副本: a copy of a file next to it, "名 副本.ext" ("名 副本 2.ext"… when taken), as it is on disk
   * (every change is saved as it is made). Returns its path.
   */
  async duplicate(file: string): Promise<string> {
    const p = await this.inside(file, { notRoot: true });
    if (!(await stat(p)).isFile()) throw new Error("只能为文件创建副本");
    const ext = path.extname(p);
    const stem = path.basename(p, ext);
    for (let i = 1; i < 1000; i++) {
      const next = path.join(path.dirname(p), `${stem} 副本${i === 1 ? "" : ` ${i}`}${ext}`);
      try {
        await copyFile(p, next, fsConstants.COPYFILE_EXCL);
        return next;
      } catch (error) {
        if ((error as NodeJS.ErrnoException).code !== "EEXIST") throw error;
      }
    }
    throw new Error("同名副本太多");
  }

  /** A new folder in `parentDir` ("新建文件夹", numbered when taken). Returns its path. */
  async mkdir(parentDir: string, name?: string): Promise<string> {
    const parent = await this.inside(parentDir);
    const base = name?.trim() ? cleanName(name) : "新建文件夹";
    for (let i = 1; i < 1000; i++) {
      const p = path.join(parent, i === 1 ? base : `${base} ${i}`);
      try {
        await mkdir(p);
        return p;
      } catch (error) {
        if ((error as NodeJS.ErrnoException).code !== "EEXIST") throw error;
        if (name?.trim()) throw new Error(`已经有一个叫「${base}」的文件夹`);
      }
    }
    throw new Error("同名文件夹太多");
  }

  /** Move a file or folder to the trash; documents bound to files in it leave the app. */
  async trash(file: string): Promise<void> {
    const p = await this.inside(file, { notRoot: true });
    const bound = (await this.deps.store.list()).filter((d) => d.link && !d.backupOf && (d.link.path === p || isInside(p, d.link.path)));
    await this.deps.trash(p);
    for (const d of bound) await this.deps.forget(d.id);
  }

  /** `file` resolved, after checking it is inside the folder (and not the folder itself, with notRoot). */
  private async inside(file: unknown, opts: { notRoot?: boolean } = {}): Promise<string> {
    const root = this.root;
    if (typeof file !== "string" || !path.isAbsolute(file)) throw new Error("无效的路径");
    const p = path.resolve(file);
    if (!isInside(root, p) || (opts.notRoot && p === path.resolve(root))) throw new Error("只能操作文件夹里的文件");
    return p;
  }

  /** Documents bound to `from` (or to files under it, for a folder) now point at `to`. */
  private async relink(from: string, to: string): Promise<void> {
    const { store } = this.deps;
    for (const d of await store.list()) {
      if (!d.link || d.backupOf) continue;
      const lp = d.link.path;
      if (lp !== from && !isInside(from, path.dirname(lp))) continue;
      const next = lp === from ? to : path.join(to, path.relative(from, lp));
      await store.writeLink(d.id, { ...d.link, path: next, missing: false });
    }
  }
}

/** A file or folder name the user typed: no path separators or characters Windows forbids. */
export function cleanName(input: string): string {
  const name = input.replace(/[<>:"/\\|?*\u0000-\u001f]/g, "").trim().replace(/[. ]+$/, "");
  if (!name || name === "." || name === "..") throw new Error("名称不能为空");
  if (Array.from(name).length > 200) throw new Error("名称太长");
  return name;
}

const exists = (p: string) => stat(p).then(
  () => true,
  () => false,
);
