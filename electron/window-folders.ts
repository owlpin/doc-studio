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
 * Where a file opened from the window showing `home` goes: null to stay there (it is in `home`), else
 * the folder of the window to open it in: an open window's folder holding it, or its own folder.
 */
export function folderForFile(home: string, file: string, open: string[]): string | null {
  if (isInside(home, file)) return null;
  return open.find((f) => isInside(f, file)) ?? path.dirname(file);
}
