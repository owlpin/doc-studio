// Which folder each app window shows (by its webContents id). Set by main.ts when it opens a window,
// read by the IPC handlers to act on the sender's folder. No Electron imports.
import path from "node:path";
import { isInside } from "../agent/lib/document-store";

const byContents = new Map<number, string>();

export const windowFolders = {
  set(contentsId: number, dir: string) {
    byContents.set(contentsId, path.resolve(dir));
  },
  get(contentsId: number): string | undefined {
    return byContents.get(contentsId);
  },
  delete(contentsId: number) {
    byContents.delete(contentsId);
  },
  /** The folders of the open windows, in the order they were opened. */
  all(): string[] {
    return [...new Set(byContents.values())];
  },
  /** The window showing `dir`, if any. */
  find(dir: string): number | undefined {
    const p = path.resolve(dir);
    for (const [id, d] of byContents) if (d === p) return id;
    return undefined;
  },
};

/**
 * Where a file opened from the window showing `home` goes: the folder of another open window holding
 * it (that window shows it), else null: it opens right there (in the tree when in `home`, else as a
 * file opened on its own). A file never brings its folder along: only 打开文件夹 opens a folder.
 */
export function folderForFile(home: string, file: string, open: string[]): string | null {
  if (isInside(home, file)) return null;
  return open.find((f) => f !== path.resolve(home) && isInside(f, file)) ?? null;
}
