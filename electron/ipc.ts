import { app, BrowserWindow, dialog, ipcMain, nativeImage, shell } from "electron";
import { watch, type FSWatcher } from "node:fs";
import { copyFile, mkdir, readdir, readFile, rm, stat, writeFile } from "node:fs/promises";
import path from "node:path";
import { DocumentStore, type DocMeta } from "../agent/lib/document-store";
import { IMPORT_FILTERS, IMPORTABLE_EXTENSIONS, REFERENCE_FILTERS } from "../agent/lib/formats/registry";
import type { CompareSide, CompareSpec, DocPreview } from "./bridge-types";
import { DraftsClient } from "./drafts-client";
import { clientAppFor } from "./client-app";
import { exportDiagnostics } from "./diagnostics";
import { logDir } from "./log";
import { ExternalEditor } from "./external-edit";
import { LinkedFiles } from "./linked-files";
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

/** App state for the diagnostics zip: which kind of model source is active and how many documents there are (no names). */
export async function diagnosticsExtra(store: DocumentStore): Promise<Record<string, unknown>> {
  const view = await settings.settingsView({ isDev: false, workspace: store.root, appVersion: app.getVersion() }).catch(() => null);
  const docs = await store.list().catch(() => []);
  return {
    modelSource: view?.active ?? null,
    modelError: view?.activeError ?? null,
    documents: { total: docs.length, byExtension: docs.reduce<Record<string, number>>((n, d) => ((n[d.ext] = (n[d.ext] ?? 0) + 1), n), {}) },
  };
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
  // Imported documents bound to their original file: renames followed, outside edits pulled in, written back on 保存.
  const linked = new LinkedFiles({
    store,
    draftVersion: (docId) => drafts.call("draftVersion", docId),
    overwriteIfNoDraft: (docId, file, change, ifSig, ext) => drafts.call("overwriteIfNoDraft", docId, file, change, ext, ifSig),
    validate: (file) => drafts.call("validate", file),
    // The preview of that document reloads.
    onSynced: (docId) => broadcast("drafts:changed", docId),
    onAutoUpdated: (docId) => broadcast("docs:originalPulled", docId),
    onError: (message) => broadcast("docs:externalError", message),
  });
  void linked.start().catch((e) => console.error("[doc-studio] checking linked files:", e));
  // Back from another app (Finder, Word…): look at the originals again.
  app.on("browser-window-focus", () => void linked.checkAll().catch(() => {}));
  // Manual edits are saved to the file once the user pauses: write a pending batch before quitting.
  let editedThisSession = false;
  let flushedForQuit = false;
  app.on("before-quit", (e) => {
    if (!editedThisSession || flushedForQuit) return;
    e.preventDefault();
    flushedForQuit = true;
    const done = () => app.quit();
    const timer = setTimeout(done, 15_000);
    void drafts
      .call("flushAll")
      .catch(() => {})
      .finally(() => {
        clearTimeout(timer);
        done();
      });
  });
  app.on("will-quit", () => {
    external.close();
    linked.close();
  });
  const importLinked = async (p: string) => {
    const meta = await store.importFile(p, { link: true });
    if (meta.link) await linked.track(meta.id).catch(() => {});
    return meta;
  };
  handle("docs:openExternal", async (_e, docId: string) => {
    const meta = await store.get(String(docId));
    if (!meta.link) return external.open(meta.id);
    // A bound document opens as itself: saves there come back through LinkedFiles.
    if ((await drafts.call("draftVersion", meta.id)) !== null) throw new Error("AI 的修改正在写入，请稍后再用客户端打开原文件");
    // The original doesn't have them: edited there, they'd be missing (and saving here would then conflict).
    if (meta.link.unsaved) throw new Error(`「${meta.name}」还有没保存到原文件的修改：请先点「保存」，再用客户端打开`);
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
      // A copy kept in another type (.xls → .xlsx) can be bound to a file of either.
      filters: [{ name: meta.name, extensions: [...new Set([meta.ext, path.extname(meta.link.path).slice(1).toLowerCase()])] }],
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
      title: "导入文件",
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
    for (const n of names) imported.push(await store.importFile(path.join(opts.samplesDir, n)));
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
  handle("docs:filterValues", (_e, docId: string, sheet: string, col: number) =>
    drafts.call("filterValues", String(docId), String(sheet), Math.max(0, Math.floor(Number(col) || 0))),
  );
  handle("docs:find", (_e, docId: string, sheet: string, query: string, opts?: { matchCase?: unknown; whole?: unknown }) =>
    drafts.call("find", String(docId), String(sheet), String(query).slice(0, 255), { matchCase: opts?.matchCase === true, whole: opts?.whole === true }),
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

  // Drafts are written by the agent's tools (eve server) and by manual edits in the spreadsheet preview.
  // These change the working copy only: a bound original is written when the user saves.
  handle("drafts:apply", (_e, docId: string, label: string, ops: unknown, gen?: unknown) => {
    editedThisSession = true;
    return drafts.call("apply", String(docId), String(label).slice(0, 80), ops, typeof gen === "number" ? gen : undefined);
  });
  handle("drafts:undo", (_e, docId: string) => drafts.call("undo", String(docId)));
  handle("drafts:redo", (_e, docId: string) => drafts.call("redo", String(docId)));
  handle("drafts:restoreBackup", (_e, docId: string, backupId: string) => drafts.call("restoreBackup", String(docId), String(backupId)));
  // 保存: write the working copy to the original. Refused (LINK_CONFLICT) when the original changed
  // since; `force` saves over it anyway, keeping its content in the history first.
  handle("docs:saveToOriginal", async (_e, docId: string, force?: boolean) => {
    const id = String(docId);
    if ((await drafts.call("draftVersion", id)) !== null) throw new Error("AI 的修改正在写入，请稍后再保存");
    return linked.save(id, { force: force === true });
  });
  // 更新副本: the working copy takes the original's current content.
  handle("docs:pullOriginal", (_e, docId: string) => linked.pullOriginal(String(docId)));
  // 独立为文件: a derived file becomes a file of its own, with its own conversation.
  handle("docs:detach", (_e, docId: string) => store.detach(String(docId)));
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
      // Manual edits wait ~1.5 s before they reach the file (drafts-worker): the copy must have them.
      if (meta.format !== "report") await drafts.call("flush", docId);
      await copyFile(src, res.filePath);
      // A file made in the app (not bound to one on the computer) becomes bound to where it was saved,
      // as if imported from there: 保存 writes there from now on. A bound document's 另存为 is a copy only;
      // so is a file another document is already bound to. An export to PDF / one sheet's CSV doesn't count.
      if (!meta.link && !meta.backupOf && !meta.external && !(await store.findLinked(res.filePath))) {
        // A derived file shares its original's conversation: it becomes a file of its own (bound to the
        // saved file, with a new conversation) only if the user says so; otherwise the save is a copy.
        if (meta.rootId !== meta.id) {
          const parent = await store.get(meta.rootId).then((p) => p.name, () => "原文件");
          const { response } = await dialog.showMessageBox(win, {
            type: "question",
            message: `把「${path.basename(res.filePath)}」移到文件列表顶层？`,
            detail:
              `移出后它不再挂在「${parent}」下面，开始一段新的对话，之后「保存」会写回刚保存的文件。\n\n` +
              `选「留在原文件下」：它和「${parent}」共用对话，刚保存的只是一份副本。`,
            buttons: ["移到顶层", "留在原文件下"],
            defaultId: 0,
            cancelId: 1,
          });
          if (response !== 0) return { path: res.filePath, detached: false };
          await linked.bind(meta.id, res.filePath);
          await store.detach(meta.id);
          return { path: res.filePath, detached: true };
        }
        await linked.bind(meta.id, res.filePath);
      }
    }
    return { path: res.filePath, detached: false };
  });

  handle("docs:remove", async (_e, docId: string) => {
    await drafts.call("drop", docId);
    // A copy still open in the client must not keep the document from being deleted.
    await external.forget(docId).catch((e) => console.error("[doc-studio] ending the client session:", e));
    await store.remove(docId);
    // Its backups go with it: nothing else shows them.
    for (const b of (await store.list()).filter((d) => d.backupOf === docId)) await store.remove(b.id);
  });
  handle("workspace:reveal", async () => {
    await mkdir(store.docsDir, { recursive: true });
    await shell.openPath(store.root);
  });
  handle("diagnostics:export", async () => exportDiagnostics(await diagnosticsExtra(store)));
  handle("logs:reveal", async () => {
    await mkdir(logDir(), { recursive: true });
    await shell.openPath(logDir());
  });

  const view = () => settings.settingsView({ isDev: opts.isDev, workspace: store.root, appVersion: app.getVersion() });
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
    /** A document's file was replaced (e.g. the agent's autosave): a bound document's unsaved state is updated. */
    onDocSaved: (docId: string) => void linked.check(docId).catch((e) => broadcast("docs:externalError", (e as Error).message)),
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
    if (id) {
      clearTimeout(saved.get(id));
      saved.set(
        id,
        setTimeout(() => {
          saved.delete(id);
          onDocSaved?.(id);
          // Tools that replace the file directly (excel_chart, transforms…) leave no draft change
          // behind: without this an open preview keeps showing the old content.
          for (const w of BrowserWindow.getAllWindows()) w.webContents.send("docs:fileChanged", id);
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
