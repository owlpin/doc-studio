// PDF export: a hidden window renders the document's print view (`#print=<docId>`, the same
// Word / report rendering as the preview), says when it's ready, and Chromium prints it to PDF.
import { BrowserWindow, ipcMain } from "electron";
import { writeFile } from "node:fs/promises";
import path from "node:path";

const READY_TIMEOUT_MS = 30_000;

export async function exportPdf(opts: { appUrl: string; docId: string; outPath: string }): Promise<void> {
  const win = new BrowserWindow({
    show: false,
    width: 900,
    height: 1200,
    webPreferences: {
      preload: path.join(import.meta.dirname, "preload.cjs"),
      contextIsolation: true,
      nodeIntegration: false,
      sandbox: true,
    },
  });
  win.webContents.setWindowOpenHandler(() => ({ action: "deny" }));
  let timer: NodeJS.Timeout | undefined;
  let onReady: ((e: Electron.IpcMainEvent, error: string | null) => void) | undefined;
  try {
    const ready = new Promise<void>((resolve, reject) => {
      timer = setTimeout(() => reject(new Error("导出 PDF 超时：文档没有渲染完成")), READY_TIMEOUT_MS);
      onReady = (e, error) => {
        if (e.sender !== win.webContents) return;
        if (error) reject(new Error(`导出 PDF 失败：${error}`));
        else resolve();
      };
      ipcMain.on("print:ready", onReady);
    });
    // If loadURL fails, nobody awaits `ready`: its rejection must not go unhandled.
    ready.catch(() => {});
    await win.loadURL(`${opts.appUrl}#print=${encodeURIComponent(opts.docId)}`);
    await ready;
    const pdf = await win.webContents.printToPDF({
      pageSize: "A4",
      printBackground: true,
      // Word's default margins (2.54 cm top/bottom, 3.18 cm left/right), in inches.
      margins: { top: 1, bottom: 1, left: 1.25, right: 1.25 },
      generateDocumentOutline: true,
      generateTaggedPDF: true,
    });
    await writeFile(opts.outPath, pdf);
  } finally {
    clearTimeout(timer);
    if (onReady) ipcMain.removeListener("print:ready", onReady);
    win.destroy();
  }
}
