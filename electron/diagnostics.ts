// 导出诊断信息: a zip the user attaches to a feedback form — the logs, recent crash dumps and a description of
// the app and the machine. No documents, chats, sign-in tokens or API keys go in it.
import { app, BrowserWindow, dialog, shell } from "electron";
import { readdir, readFile, stat } from "node:fs/promises";
import os from "node:os";
import path from "node:path";
import { logDir } from "./log";

/** Crash dumps included: the most recent few, each under this size. */
const MAX_DUMPS = 3;
const MAX_DUMP_BYTES = 8 * 1024 * 1024;

export type DiagnosticsInfo = Record<string, unknown>;

/** "macOS 15.1 arm64" / "Windows 10.0.26100 x64": shown in feedback and in the zip. */
export function systemSummary(): string {
  const name = process.platform === "darwin" ? "macOS" : process.platform === "win32" ? "Windows" : process.platform;
  const version = process.platform === "darwin" ? process.getSystemVersion() : os.release();
  const arch = app.runningUnderARM64Translation ? `${process.arch} (Rosetta)` : process.arch;
  return `${name} ${version} ${arch}`;
}

async function filesIn(dir: string): Promise<{ file: string; size: number; mtime: Date }[]> {
  const out: { file: string; size: number; mtime: Date }[] = [];
  async function walk(d: string) {
    for (const entry of await readdir(d, { withFileTypes: true }).catch(() => [])) {
      const p = path.join(d, entry.name);
      if (entry.isDirectory()) await walk(p);
      else {
        const s = await stat(p).catch(() => null);
        if (s) out.push({ file: p, size: s.size, mtime: s.mtime });
      }
    }
  }
  await walk(dir);
  return out;
}

async function info(extra: DiagnosticsInfo): Promise<DiagnosticsInfo> {
  return {
    app: { name: app.getName(), version: app.getVersion(), packaged: app.isPackaged, locale: app.getLocale() },
    system: systemSummary(),
    versions: { electron: process.versions.electron, chrome: process.versions.chrome, node: process.versions.node },
    machine: {
      cpus: os.cpus().length,
      cpuModel: os.cpus()[0]?.model,
      memoryGB: Math.round(os.totalmem() / 2 ** 30),
      freeMemoryGB: Math.round((os.freemem() / 2 ** 30) * 10) / 10,
    },
    uptimeMinutes: Math.round(process.uptime() / 60),
    exportedAt: new Date().toISOString(),
    ...extra,
  };
}

/** Builds the zip in memory. `extra` adds app state (model source, document count) to info.json. */
export async function buildDiagnostics(extra: DiagnosticsInfo = {}): Promise<Buffer> {
  const { default: JSZip } = await import("jszip");
  const zip = new JSZip();
  zip.file("info.json", JSON.stringify(await info(extra), null, 2));
  for (const { file } of await filesIn(logDir())) {
    if (/\.log$/.test(file)) zip.file(`logs/${path.basename(file)}`, await readFile(file));
  }
  const dumps = (await filesIn(app.getPath("crashDumps")))
    .filter((d) => /\.dmp$/i.test(d.file))
    .sort((a, b) => b.mtime.getTime() - a.mtime.getTime());
  zip.file(
    "crash-dumps.txt",
    dumps.length ? dumps.map((d) => `${d.mtime.toISOString()}  ${d.size}  ${path.basename(d.file)}`).join("\n") + "\n" : "（没有崩溃转储）\n",
  );
  for (const d of dumps.slice(0, MAX_DUMPS)) {
    if (d.size <= MAX_DUMP_BYTES) zip.file(`crash-dumps/${path.basename(d.file)}`, await readFile(d.file));
  }
  return zip.generateAsync({ type: "nodebuffer", compression: "DEFLATE" });
}

/** Asks where to save, writes the zip and shows it in Finder / Explorer. Resolves with the path, or null if cancelled. */
export async function exportDiagnostics(extra: DiagnosticsInfo = {}): Promise<string | null> {
  const stamp = new Date().toISOString().slice(0, 16).replace(/[-:T]/g, "");
  const win = BrowserWindow.getFocusedWindow() ?? BrowserWindow.getAllWindows()[0];
  const options = {
    title: "导出诊断信息",
    defaultPath: path.join(app.getPath("desktop"), `Doc Studio 诊断信息 ${stamp}.zip`),
    filters: [{ name: "Zip", extensions: ["zip"] }],
  };
  const { canceled, filePath } = win ? await dialog.showSaveDialog(win, options) : await dialog.showSaveDialog(options);
  if (canceled || !filePath) return null;
  const { writeFile } = await import("node:fs/promises");
  await writeFile(filePath, await buildDiagnostics(extra));
  console.log(`[doc-studio] diagnostics exported to ${filePath}`);
  shell.showItemInFolder(filePath);
  return filePath;
}
