import { BrowserWindow, dialog, ipcMain, shell } from "electron";
import { watch, type FSWatcher } from "node:fs";
import { copyFile, mkdir, readFile, writeFile } from "node:fs/promises";
import path from "node:path";
import { DocumentStore } from "../agent/lib/document-store";
import { findSheet, readWorkbook } from "../agent/lib/formats/excel/read";
import { IMPORTABLE_EXTENSIONS } from "../agent/lib/formats/registry";
import { gridToCsv } from "../agent/lib/formats/excel/write";
import type { DocPreview, ProviderPatch } from "./bridge-types";
import { resetToPreset, saveProvider, settingsView, testProvider } from "./settings";

const PREVIEW_MAX_ROWS = 100_000;

export function registerIpc(opts: { store: DocumentStore; isDev: boolean }) {
  const { store } = opts;

  ipcMain.handle("docs:list", () => store.list());

  ipcMain.handle("docs:importDialog", async (e) => {
    const win = BrowserWindow.fromWebContents(e.sender)!;
    const res = await dialog.showOpenDialog(win, {
      title: "导入文件",
      properties: ["openFile", "multiSelections"],
      filters: [{ name: "表格", extensions: [...IMPORTABLE_EXTENSIONS] }],
    });
    if (res.canceled) return [];
    return Promise.all(res.filePaths.map((p) => store.importFile(p)));
  });

  ipcMain.handle("docs:importPaths", async (_e, paths: string[]) => {
    const imported = [];
    const errors: string[] = [];
    for (const p of paths) {
      try {
        imported.push(await store.importFile(p));
      } catch (error) {
        errors.push(`${path.basename(p)}：${(error as Error).message}`);
      }
    }
    return { imported, errors };
  });

  ipcMain.handle("docs:preview", async (_e, docId: string, sheet?: string): Promise<DocPreview> => {
    const meta = await store.get(docId);
    const file = store.filePath(meta);
    if (meta.format === "report") return { kind: "report", docId, markdown: await readFile(file, "utf8") };
    const wb = await readWorkbook(file);
    const grid = findSheet(wb, sheet);
    return {
      kind: "excel",
      docId,
      sheets: wb.sheets.map((s) => ({ name: s.name, hidden: s.hidden, rowCount: s.rowCount, colCount: s.colCount })),
      sheet: grid.name,
      rows: grid.rows.slice(0, PREVIEW_MAX_ROWS),
      colCount: grid.colCount,
      truncatedRows: Math.max(0, grid.rows.length - PREVIEW_MAX_ROWS),
    };
  });

  ipcMain.handle("docs:saveAs", async (e, docId: string, sheet?: string) => {
    const meta = await store.get(docId);
    const win = BrowserWindow.fromWebContents(e.sender)!;
    const filters =
      meta.format === "report"
        ? [{ name: "Markdown", extensions: ["md"] }]
        : [
            // Keep the document's own format: .xlsm bytes saved as .xlsx won't open in Excel.
            { name: "Excel 工作簿", extensions: [["xls", "xlsm", "csv"].includes(meta.ext) ? meta.ext : "xlsx"] },
            { name: "CSV（当前工作表）", extensions: ["csv"] },
          ];
    const res = await dialog.showSaveDialog(win, { title: "另存为", defaultPath: meta.name, filters });
    if (res.canceled || !res.filePath) return null;
    const src = store.filePath(meta);
    const wantCsv = path.extname(res.filePath).toLowerCase() === ".csv" && meta.ext !== "csv";
    if (wantCsv) {
      const grid = findSheet(await readWorkbook(src), sheet);
      await writeFile(res.filePath, gridToCsv(grid.rows), "utf8");
    } else {
      await copyFile(src, res.filePath);
    }
    return res.filePath;
  });

  ipcMain.handle("docs:remove", (_e, docId: string) => store.remove(docId));
  ipcMain.handle("workspace:reveal", async () => {
    await mkdir(store.docsDir, { recursive: true });
    await shell.openPath(store.root);
  });

  const view = () => settingsView({ isDev: opts.isDev, workspace: store.root });
  ipcMain.handle("settings:get", () => view());
  ipcMain.handle("settings:saveProvider", (_e, id: string, patch: ProviderPatch, activate: boolean) => {
    saveProvider(id, patch, activate);
    return view();
  });
  ipcMain.handle("settings:testProvider", (_e, id: string, patch: ProviderPatch) => testProvider(id, patch));
  ipcMain.handle("settings:resetToPreset", () => {
    resetToPreset();
    return view();
  });
}

/** Notify renderers when documents are added/removed (imports or tool output from the eve server). */
export async function watchDocs(store: DocumentStore): Promise<FSWatcher> {
  await mkdir(store.docsDir, { recursive: true });
  let timer: NodeJS.Timeout | undefined;
  return watch(store.docsDir, { recursive: true }, (_event, filename) => {
    if (filename && !String(filename).endsWith("meta.json") && String(filename).includes(path.sep)) return;
    clearTimeout(timer);
    timer = setTimeout(() => {
      for (const w of BrowserWindow.getAllWindows()) w.webContents.send("docs:changed");
    }, 150);
  });
}
