import { app, BrowserWindow, dialog, ipcMain, nativeImage, shell } from "electron";
import { watch, type FSWatcher } from "node:fs";
import { copyFile, mkdir, readdir, readFile, rm, stat, writeFile } from "node:fs/promises";
import path from "node:path";
import { createBlankDoc } from "../agent/lib/blank";
import { DocumentStore, isInside, type DocMeta } from "../agent/lib/document-store";
import { IMPORT_FILTERS, IMPORTABLE_EXTENSIONS, REFERENCE_FILTERS } from "../agent/lib/formats/registry";
import type { CompareSide, CompareSpec, DocPreview } from "./bridge-types";
import { DraftsClient } from "./drafts-client";
import { clientAppFor } from "./client-app";
import { ExternalEditor } from "./external-edit";
import { FilesFolder } from "./files-folder";
import { LinkConflictError, LinkedFiles } from "./linked-files";
import * as owlpin from "./owlpin-account";
import * as settings from "./settings";
import { handle, printDocOf } from "./security";
import { exportPdf } from "./pdf-export"; // static: print-preload.cjs is resolved next to main.mjs

/** Longest side and size an image referenced in chat is sent to the model at (providers reject larger ones). */
const IMAGE_MAX_SIDE = 2048;
const IMAGE_MAX_BYTES = 3 * 1024 * 1024;

/** Scale a referenced photo down to what a model accepts, in the same format (PNG or JPEG). */
async function shrinkImage(store: DocumentStore, meta: DocMeta): Promise<DocMeta> {
  if (meta.ext !== "png" && meta.ext !== "jpg" && meta.ext !== "jpeg") return meta;
  const img = nativeImage.createFromPath(store.filePath(meta));
  if (img.isEmpty()) return meta;
  const { width, height } = img.getSize();
  if (meta.size <= IMAGE_MAX_BYTES && Math.max(width, height) <= IMAGE_MAX_SIDE) return meta;
  const scale = Math.min(1, IMAGE_MAX_SIDE / Math.max(width, height));
  const small = img.resize({ width: Math.round(width * scale), height: Math.round(height * scale), quality: "best" });
  const bytes = meta.ext === "png" ? small.toPNG() : small.toJPEG(85);
  const tmp = path.join(app.getPath("temp"), `doc-studio-ref-${meta.id}.${meta.ext}`);
  await writeFile(tmp, bytes);
  try {
    return await store.replaceFile(meta.id, tmp);
  } finally {
    await rm(tmp, { force: true });
  }
}

export function registerIpc(opts: {
  store: DocumentStore;
  isDev: boolean;
  /** Origin the renderer is served from (print views load it too). */
  appUrl: string;
  /** Sample files offered on first launch. */
  samplesDir: string;
}) {
  const { store } = opts;
  // Parsing, replaying and saving spreadsheets is CPU-heavy: it runs in a worker thread.
  const drafts = new DraftsClient(store.root);
  const broadcast = (channel: string, payload: unknown) => {
    for (const w of BrowserWindow.getAllWindows()) w.webContents.send(channel, payload);
  };
  // "Open in Word/Excel/WPS": a working copy whose saves come back into the document (one history entry each).
  const external = new ExternalEditor({
    store,
    render: (docId, dir, stem) => drafts.call("render", docId, dir, stem),
    draftVersion: (docId) => drafts.call("draftVersion", docId),
    overwriteIfNoDraft: (docId, file, change, ext) => drafts.call("overwriteIfNoDraft", docId, file, change, ext),
    validate: (file) => drafts.call("validate", file),
    openPath: (file) => shell.openPath(file),
    onImported: (e) => broadcast("docs:externalImported", e),
    onError: (message) => broadcast("docs:externalError", message),
  });
  void external.restore().catch((e) => console.error("[doc-studio] restoring client sessions:", e));
  // Imported documents bound to their original file: renames followed, outside edits pulled in, saves written back.
  const linked = new LinkedFiles({
    store,
    draftVersion: (docId) => drafts.call("draftVersion", docId),
    overwriteIfNoDraft: (docId, file, change) => drafts.call("overwriteIfNoDraft", docId, file, change),
    validate: (file) => drafts.call("validate", file),
    // The preview of that document reloads.
    onSynced: (docId) => broadcast("drafts:changed", docId),
    onError: (message) => broadcast("docs:externalError", message),
  });
  void linked.start().catch((e) => console.error("[doc-studio] checking linked files:", e));
  // Back from another app (Finder, Word…): look at the originals again.
  app.on("browser-window-focus", () => void linked.checkAll().catch(() => {}));
  /** Drop a document from the app: its drafts, client session, index and backups (its file stays). */
  const forget = async (docId: string) => {
    await drafts.call("drop", docId);
    // A copy still open in the client must not keep the document from being deleted.
    await external.forget(docId).catch((e) => console.error("[doc-studio] ending the client session:", e));
    await store.remove(docId);
    // Its backups go with it: nothing else shows them.
    for (const b of (await store.list()).filter((d) => d.backupOf === docId)) await store.remove(b.id);
  };
  // The sidebar's folder: its tree, changes made in Finder / Explorer, and file operations.
  const files = new FilesFolder({
    store,
    trash: (p) => shell.trashItem(p),
    forget,
    track: (docId) => linked.track(docId),
    onChanged: () => broadcast("fs:changed", null),
  });
  void files.start().catch((e) => console.error("[doc-studio] watching the file folder:", e));
  app.on("will-quit", () => {
    external.close();
    linked.close();
    files.close();
  });
  const importLinked = async (p: string) => {
    const meta = await store.openFile(p);
    if (meta.link) await linked.track(meta.id).catch(() => {});
    return meta;
  };
  handle("docs:createBlank", async (_e, kind: string, name: string, dir?: unknown) => {
    if (kind !== "word" && kind !== "excel") throw new Error(`不支持新建 ${kind} 文档`);
    const folder = await store.filesFolder();
    const into = typeof dir === "string" && folder && path.isAbsolute(dir) && isInside(folder, dir) ? path.resolve(dir) : undefined;
    return createBlankDoc(store, kind, String(name ?? ""), into);
  });
  handle("docs:openExternal", async (_e, docId: string) => {
    const meta = await store.get(String(docId));
    if (!meta.link) return external.open(meta.id);
    // A bound document opens as itself: saves there come back through LinkedFiles.
    if ((await drafts.call("draftVersion", meta.id)) !== null) throw new Error("有待确认的 AI 修改：请先在预览中接受或拒绝，再用客户端打开原文件");
    if (meta.link.missing) throw new Error(`找不到「${meta.name}」的原文件，请先重新定位`);
    const error = await shell.openPath(meta.link.path);
    if (error) throw new Error(`没能打开「${meta.name}」：${error}。请确认本机装有可以打开 .${meta.ext} 文件的应用。`);
  });
  handle("docs:revealOriginal", async (_e, docId: string) => {
    const meta = await store.get(String(docId));
    if (!meta.link || meta.link.missing) throw new Error("找不到原文件");
    shell.showItemInFolder(meta.link.path);
  });
  handle("docs:relocate", async (e, docId: string) => {
    const meta = await store.get(String(docId));
    if (!meta.link) throw new Error("这个文档没有关联电脑上的文件");
    const win = BrowserWindow.fromWebContents(e.sender)!;
    const res = await dialog.showOpenDialog(win, {
      title: `重新定位「${meta.name}」`,
      defaultPath: path.dirname(meta.link.path),
      properties: ["openFile"],
      filters: [{ name: meta.name, extensions: [meta.ext] }],
    });
    if (res.canceled || !res.filePaths[0]) return null;
    return linked.relocate(meta.id, res.filePaths[0]);
  });
  handle("docs:clientApp", async (_e, docId: string) => {
    const meta = await store.get(String(docId));
    return clientAppFor(store.filePath(meta), meta.ext);
  });

  handle("docs:list", () => store.list());

  handle("docs:importDialog", async (e) => {
    const win = BrowserWindow.fromWebContents(e.sender)!;
    const res = await dialog.showOpenDialog(win, {
      title: "打开文件",
      properties: ["openFile", "multiSelections"],
      filters: IMPORT_FILTERS,
    });
    if (res.canceled) return [];
    return Promise.all(res.filePaths.map((p) => importLinked(p)));
  });
  // Files referenced in a chat message: copied in (the agent's tools read workspace documents) but
  // marked `external`, so they stay out of the document list.
  handle("docs:referenceDialog", async (e) => {
    const win = BrowserWindow.fromWebContents(e.sender)!;
    const res = await dialog.showOpenDialog(win, {
      title: "引用文件",
      properties: ["openFile", "multiSelections"],
      filters: REFERENCE_FILTERS,
    });
    if (res.canceled) return [];
    return Promise.all(
      res.filePaths.map(async (p) => {
        const meta = await store.importFile(p, { external: true });
        return meta.format === "image" ? shrinkImage(store, meta) : meta;
      }),
    );
  });

  // Paths dropped on the window. The renderer could send any path: only regular files of an importable type.
  handle("docs:importPaths", async (_e, paths: unknown) => {
    const imported = [];
    const errors: string[] = [];
    for (const p of Array.isArray(paths) ? paths : []) {
      if (typeof p !== "string" || !p || !path.isAbsolute(p)) {
        errors.push(`${String(p)}：不是有效的文件路径`);
        continue;
      }
      const ext = path.extname(p).slice(1).toLowerCase();
      if (!(IMPORTABLE_EXTENSIONS as readonly string[]).includes(ext)) {
        errors.push(`${path.basename(p)}：不支持的文件类型${ext ? ` .${ext}` : ""}（支持：${IMPORTABLE_EXTENSIONS.join(", ")}）`);
        continue;
      }
      try {
        if (!(await stat(p)).isFile()) throw new Error("不是文件");
        imported.push(await importLinked(p));
      } catch (error) {
        errors.push(`${path.basename(p)}：${(error as Error).message}`);
      }
    }
    return { imported, errors };
  });

  // First launch: "用示例试试" imports the bundled samples (spreadsheet first).
  handle("docs:importSamples", async () => {
    const names = (await readdir(opts.samplesDir)).filter((n) => !n.startsWith(".")).sort((a, b) => Number(b.endsWith(".xlsx")) - Number(a.endsWith(".xlsx")));
    const imported: DocMeta[] = [];
    // Copied into the file folder (when set) like any new document, so they show in the tree.
    for (const n of names)
      imported.push(
        (await store.filesFolder())
          ? await store.create({
              name: n,
              ext: path.extname(n).slice(1).toLowerCase(),
              parentIds: [],
              tool: "sample",
              summary: "示例文件",
              write: (out) => copyFile(path.join(opts.samplesDir, n), out),
            })
          : await store.importFile(path.join(opts.samplesDir, n)),
      );
    return imported;
  });

  const preview = async (docId: string, sheet?: string): Promise<DocPreview> => {
    const meta = await store.get(docId);
    const file = store.filePath(meta);
    if (meta.format === "report") return { kind: "report", docId, markdown: await readFile(file, "utf8") };
    if (meta.format === "word") return { kind: "word", docId, ...(await drafts.call("wordPreview", docId)) };
    return { kind: "excel", docId, ...(await drafts.call("preview", docId, sheet)) };
  };
  handle("docs:preview", (_e, docId: string, sheet?: string) => preview(docId, sheet));
  // The hidden PDF print window (its own preload): only the document it was opened for.
  ipcMain.handle("print:preview", (e) => {
    const docId = printDocOf(e.sender);
    if (!docId || !e.senderFrame || e.senderFrame.parent) throw new Error('blocked IPC "print:preview" from an untrusted sender');
    return preview(docId);
  });

  handle("docs:rows", (_e, docId: string, sheet: string, from: number, to: number) =>
    drafts.call("rows", docId, String(sheet), Number(from) || 0, Number(to) || 0),
  );

  handle("docs:suggestions", (_e, docId: string, sheet?: string) =>
    drafts.call("suggestions", String(docId), sheet === undefined ? undefined : String(sheet)),
  );

  handle("docs:compare", async (_e, spec: CompareSpec, sheet?: string) => {
    const ids = spec.kind === "draft" ? [spec.docId] : [spec.leftId, spec.rightId];
    const metas = await Promise.all(ids.map((id) => store.get(String(id))));
    if (metas.some((m) => m.format !== metas[0]!.format) || metas[0]!.format === "report") throw new Error("只能比较同一种格式的 Word 或 Excel 文档");
    return drafts.call("compare", spec, sheet);
  });
  handle("docs:compareRows", (_e, side: CompareSide, sheet: string, from: number, to: number) =>
    drafts.call("compareRows", side, String(sheet), Number(from) || 0, Number(to) || 0),
  );

  // Drafts are written by the agent's tools (eve server); the preview only reviews, undoes and saves them.
  handle("drafts:accept", (_e, docId: string, expected?: string[]) =>
    drafts.call("accept", docId, Array.isArray(expected) ? expected.map(String) : undefined),
  );
  handle("drafts:reject", (_e, docId: string, entryId?: string, blockId?: string) =>
    drafts.call("reject", docId, entryId ?? undefined, blockId ? String(blockId) : undefined),
  );
  // Each of these replaces the document's file: a bound original gets the new content too.
  const thenPush = async <T>(docId: string, run: () => Promise<T>): Promise<T> => {
    try {
      await linked.assertInSync(docId);
    } catch (e) {
      // The original was just changed elsewhere: pull that in first (it becomes a history entry).
      if (e instanceof LinkConflictError) void linked.check(docId).catch(() => {});
      throw e;
    }
    const r = await run();
    await linked.pushOut(docId);
    return r;
  };
  handle("drafts:undo", (_e, docId: string) => thenPush(String(docId), () => drafts.call("undo", String(docId))));
  handle("drafts:redo", (_e, docId: string) => thenPush(String(docId), () => drafts.call("redo", String(docId))));
  handle("drafts:restoreBackup", (_e, docId: string, backupId: string) =>
    thenPush(String(docId), () => drafts.call("restoreBackup", String(docId), String(backupId))),
  );
  // 存为版本: a new document copied from this one (accepting nothing: pending changes stay here).
  handle("drafts:saveVersion", (_e, docId: string, name?: string) =>
    drafts.call("saveVersion", String(docId), typeof name === "string" ? name : undefined),
  );
  handle("drafts:nextVersionName", (_e, docId: string) => drafts.call("nextVersionName", String(docId)));
  handle("drafts:summary", () => drafts.call("summary"));


  handle("docs:saveAs", async (e, docId: string, sheet?: string) => {
    const meta = await store.get(docId);
    const win = BrowserWindow.fromWebContents(e.sender)!;
    const pdf = { name: "PDF", extensions: ["pdf"] };
    const filters =
      meta.format === "report"
        ? [{ name: "Markdown", extensions: ["md"] }, pdf]
        : meta.format === "word"
          ? [{ name: "Word 文档", extensions: ["docx"] }, pdf]
          : [
            // Keep the document's own format: .xlsm bytes saved as .xlsx won't open in Excel.
            { name: "Excel 工作簿", extensions: [["xls", "xlsm", "csv"].includes(meta.ext) ? meta.ext : "xlsx"] },
            { name: "CSV（当前工作表）", extensions: ["csv"] },
          ];
    const res = await dialog.showSaveDialog(win, { title: "另存为", defaultPath: meta.name, filters });
    if (res.canceled || !res.filePath) return null;
    const src = store.filePath(meta);
    const wantCsv = path.extname(res.filePath).toLowerCase() === ".csv" && meta.ext !== "csv";
    const wantPdf = path.extname(res.filePath).toLowerCase() === ".pdf" && (meta.format === "word" || meta.format === "report");
    if (wantPdf) {
      await exportPdf({ appUrl: opts.appUrl, docId, outPath: res.filePath });
    } else if (wantCsv) {
      await writeFile(res.filePath, await drafts.call("sheetCsv", docId, sheet), "utf8");
    } else {
      await copyFile(src, res.filePath);
    }
    return res.filePath;
  });

  // A document in the folder goes to the trash with its file; one elsewhere only leaves the app.
  handle("docs:remove", async (_e, docId: string) => {
    const meta = await store.get(String(docId));
    const folder = await store.filesFolder();
    if (folder && meta.link && !meta.link.missing && isInside(folder, meta.link.path)) return files.trash(meta.link.path);
    await forget(meta.id);
  });

  handle("fs:tree", () => files.tree());
  handle("fs:open", (_e, file: unknown) => files.open(file as string));
  handle("fs:rename", (_e, file: unknown, name: unknown) => files.rename(file as string, String(name ?? "")));
  handle("fs:move", (_e, file: unknown, dest: unknown) => files.move(file as string, dest as string));
  handle("fs:mkdir", (_e, parent: unknown, name: unknown) => files.mkdir(parent as string, typeof name === "string" ? name : undefined));
  handle("fs:trash", (_e, file: unknown) => files.trash(file as string));
  handle("fs:reveal", async (_e, file: unknown) => {
    const folder = await store.filesFolder();
    if (typeof file !== "string" || !folder || !isInside(folder, path.resolve(file))) throw new Error("只能显示文件夹里的文件");
    shell.showItemInFolder(path.resolve(file));
  });
  handle("workspace:reveal", async () => {
    await mkdir(store.docsDir, { recursive: true });
    await shell.openPath(store.root);
  });
  handle("folder:reveal", async () => {
    const dir = await store.filesFolder();
    if (!dir) throw new Error("还没有设置文件夹");
    await mkdir(dir, { recursive: true });
    const error = await shell.openPath(dir);
    if (error) throw new Error(error);
  });
  handle("folder:choose", async (e) => {
    const win = BrowserWindow.fromWebContents(e.sender)!;
    const res = await dialog.showOpenDialog(win, {
      title: "选择文件夹",
      defaultPath: (await store.filesFolder()) ?? undefined,
      properties: ["openDirectory", "createDirectory"],
    });
    if (res.canceled || !res.filePaths[0]) return null;
    await store.setFilesFolder(res.filePaths[0]);
    await files.start();
    return store.filesFolder();
  });

  const view = async () =>
    settings.settingsView({ isDev: opts.isDev, workspace: store.root, filesFolder: await store.filesFolder(), appVersion: app.getVersion() });
  const openUrl = (url: string) => {
    if (/^https:\/\//.test(url)) void shell.openExternal(url);
  };
  handle("settings:get", () => view());
  /** Back to the app once the browser sign-in finished. */
  const focusApp = () => {
    const w = BrowserWindow.getAllWindows()[0];
    if (!w) return;
    if (w.isMinimized()) w.restore();
    w.show();
    app.focus({ steal: true });
  };
  handle("settings:signIn", (_e, id: string) => settings.signIn(String(id), openUrl, focusApp));
  handle("settings:signInStatus", (_e, id: string) => settings.signInStatus(String(id)));
  handle("settings:cancelSignIn", (_e, id: string) => settings.cancelSignIn(String(id)));
  handle("settings:signOut", (_e, id: string) => {
    settings.signOut(String(id));
    return view();
  });
  handle("settings:listModels", (_e, id: string, fresh?: boolean) => settings.models(String(id), Boolean(fresh)));
  handle("settings:setActive", (_e, id: string, model: string) => {
    settings.setActive(String(id), String(model ?? ""));
    return view();
  });
  handle("settings:testSubscription", (_e, id: string, model: string) => settings.testSubscription(String(id), String(model ?? "")));
  handle("settings:usage", (_e, id: string) => settings.usage(String(id)));
  handle("settings:apiSave", async (_e, input: unknown, key: unknown) => {
    const id = await settings.apiSave(input, typeof key === "string" ? key : undefined);
    return { id, view: await view() };
  });
  handle("settings:apiRemove", (_e, id: string) => {
    settings.apiRemove(String(id));
    return view();
  });
  handle("settings:apiModels", (_e, query: unknown) => settings.apiModels(query));
  handle("owlpin:logout", async () => {
    await owlpin.logout();
    return view();
  });
  handle("owlpin:balance", async () => {
    const { balance, credits } = await owlpin.balance();
    return { balance, credits };
  });
  return {
    /** A document's file was replaced (e.g. the agent's autosave): a bound original gets the new content. */
    // track, not just check: a document the agent just created is bound to a file in a folder not yet watched.
    onDocSaved: (docId: string) => void linked.track(docId).catch((e) => broadcast("docs:externalError", (e as Error).message)),
  };
}

/** Notify renderers when documents are added/removed (imports or tool output from the eve server). */
export async function watchDocs(store: DocumentStore, onDocSaved?: (docId: string) => void): Promise<FSWatcher[]> {
  await mkdir(store.docsDir, { recursive: true });
  let timer: NodeJS.Timeout | undefined;
  const saved = new Map<string, NodeJS.Timeout>();
  const docsWatcher = watch(store.docsDir, { recursive: true }, (_event, filename) => {
    const f = String(filename ?? "");
    // A document's meta.json is rewritten whenever its file is replaced.
    const id = /^(d_[a-z0-9]+)[\\/]meta\.json$/.exec(f)?.[1];
    if (id && onDocSaved) {
      clearTimeout(saved.get(id));
      saved.set(
        id,
        setTimeout(() => {
          saved.delete(id);
          onDocSaved(id);
        }, 300),
      );
    }
    // link.json: a bound original was renamed, went missing or came back.
    if (filename && !f.endsWith("meta.json") && !f.endsWith("link.json") && f.includes(path.sep)) return;
    clearTimeout(timer);
    timer = setTimeout(() => {
      for (const w of BrowserWindow.getAllWindows()) w.webContents.send("docs:changed");
    }, 150);
  });
  // Draft changes (manual edits, agent edits, accept/reject) refresh the preview of that document.
  const draftsDir = path.join(store.root, "drafts");
  await mkdir(draftsDir, { recursive: true });
  const pending = new Map<string, NodeJS.Timeout>();
  const draftsWatcher = watch(draftsDir, (_event, filename) => {
    const m = /^(d_[a-z0-9]+)\.json$/.exec(String(filename ?? ""));
    if (!m) return;
    const docId = m[1]!;
    clearTimeout(pending.get(docId));
    pending.set(
      docId,
      setTimeout(() => {
        pending.delete(docId);
        for (const w of BrowserWindow.getAllWindows()) w.webContents.send("drafts:changed", docId);
      }, 60),
    );
  });
  return [docsWatcher, draftsWatcher];
}
