import "./packaged-env"; // first: drops dev overrides from the environment of packaged builds
import { app, BrowserWindow, dialog, Menu, net, powerMonitor, protocol, shell } from "electron";
import { stat } from "node:fs/promises";
import path from "node:path";
import { pathToFileURL } from "node:url";
import { DocumentStore } from "../agent/lib/document-store";
import { APP_NAME } from "../agent/lib/paths";
import { startKeyBroker } from "./api-keys";
import { startEve, type EveServer } from "./eve-process";
import { pickFolder, registerIpc, watchDocs } from "./ipc";
import { windowFolders } from "./window-folders";
import { migrateToFolder, repairMigration } from "./migrate-to-folder";
import { installMenu } from "./menu";
import { exportPdf } from "./pdf-export";
import { RENDERER_CSP } from "./security-policy";
import { installPermissionHandlers, installWebContentsGuard } from "./security";
import { appWorkspace } from "./store-app";
import { initUpdater, updateUrlOverride, updatesEnabled } from "./updater";

app.setName(APP_NAME);

// Bundled to dist/electron/main.mjs; the project root is two levels up.
const projectRoot = path.resolve(import.meta.dirname, "..", "..");
const rendererDir = path.join(projectRoot, "dist", "renderer");
// Dev / test switches below are only read unpackaged (packaged-env.ts also removes them from the environment).
const devEnv = (name: string): string | undefined => (app.isPackaged ? undefined : process.env[name]);
const devUrl = devEnv("DOC_STUDIO_DEV_URL"); // set by `npm run dev`
const appUrl = devUrl ?? "app://doc-studio/";

const smoke = devEnv("DOC_STUDIO_SMOKE") === "1"; // `npm run smoke`: headless end-to-end check

// One workspace for both processes (the eve server is given it in DOC_STUDIO_WORKSPACE). In dev, `eve dev`
// (started by Vite) computes the same default path from agent/lib/paths.ts.
const workspace = appWorkspace();
const store = new DocumentStore(workspace);

// Production: renderer is served from app://doc-studio/, and /eve/* on that origin is
// proxied to the local eve server with the bearer token attached. The renderer stays
// same-origin with the agent and never sees the token.
protocol.registerSchemesAsPrivileged([
  { scheme: "app", privileges: { standard: true, secure: true, supportFetchAPI: true, stream: true } },
]);

// The eve server keeps durable session/workflow state under <cwd>/.eve. Packaged apps
// are read-only, so use userData there. Unpackaged, use .eve-runtime/ rather than the
// project root: `eve dev` owns <root>/.eve and can't verify queue messages from this server.
const eveCwd = app.isPackaged ? path.join(app.getPath("userData"), "eve-runtime") : path.join(projectRoot, ".eve-runtime");

// Every webContents: no new windows, no navigation away from the app, no <webview>.
installWebContentsGuard(appUrl);

let eve: EveServer | null = null;
let eveStarting: Promise<EveServer> | null = null;

/** Recent unexpected exits of the eve server, to stop restarting one that keeps crashing. */
const eveCrashes: number[] = [];

function launchEve(): Promise<EveServer> {
  // Subscriptions are read by the agent itself (agent/lib/subscriptions), so no restart on change.
  // The agent fetches API keys from the key broker (electron/api-keys.ts): its address and per-launch token.
  eveStarting = startKeyBroker().then(({ url, token }) =>
    startEve({
      projectRoot,
      cwd: eveCwd,
      env: { DOC_STUDIO_WORKSPACE: workspace, DOC_STUDIO_KEY_BROKER: url, DOC_STUDIO_KEY_TOKEN: token },
      onExit: onEveCrash,
    }),
  );
  return eveStarting.then((s) => (eve = s));
}

/** The server died after starting (out of memory, an uncaught error): start a new one. */
function onEveCrash(code: number) {
  console.error(`[doc-studio] eve server exited unexpectedly (code ${code})`);
  eve = null;
  const now = Date.now();
  eveCrashes.push(now);
  while (eveCrashes.length && now - eveCrashes[0]! > 60_000) eveCrashes.shift();
  if (eveCrashes.length > 3) {
    eveStarting = Promise.reject(new Error("eve server keeps crashing"));
    eveStarting.catch(() => {});
    if (!smoke) dialog.showErrorBox("Doc Studio 后台服务异常", "后台服务反复退出，请重启 Doc Studio。");
    return;
  }
  launchEve().catch((error) => {
    console.error("[doc-studio] failed to restart eve:", error);
    if (!smoke) dialog.showErrorBox("Doc Studio 后台服务异常", `后台服务重启失败：${(error as Error).message}。请重启 Doc Studio。`);
  });
}

function registerAppProtocol() {
  protocol.handle("app", async (request) => {
    const url = new URL(request.url);
    if (url.pathname.startsWith("/eve/")) {
      const server = eve ?? (await eveStarting?.catch(() => null));
      if (!server) return new Response("eve server unavailable", { status: 503 });
      const headers = new Headers(request.headers);
      headers.set("authorization", `Bearer ${server.token}`);
      const hasBody = !["GET", "HEAD"].includes(request.method);
      return net.fetch(`${server.baseUrl}${url.pathname}${url.search}`, {
        method: request.method,
        headers,
        body: hasBody ? request.body : undefined,
        // @ts-expect-error -- required by fetch for streaming request bodies
        duplex: hasBody ? "half" : undefined,
      });
    }
    // Static renderer files, SPA fallback to index.html. Block path traversal.
    const rel = decodeURIComponent(url.pathname).replace(/^\/+/, "") || "index.html";
    const file = path.resolve(rendererDir, rel);
    if (!file.startsWith(rendererDir + path.sep)) return new Response("Forbidden", { status: 403 });
    const res = await net.fetch(pathToFileURL(file).toString()).catch(() => null);
    return withCsp(res && res.ok ? res : await net.fetch(pathToFileURL(path.join(rendererDir, "index.html")).toString()));
  });
}

/** Static renderer files carry the Content-Security-Policy (dev runs under Vite without one: HMR needs eval). */
function withCsp(res: Response): Response {
  const headers = new Headers(res.headers);
  headers.set("Content-Security-Policy", RENDERER_CSP);
  return new Response(res.body, { status: res.status, statusText: res.statusText, headers });
}

/** Where documents live until the user opens another folder (and where a closed folder's window goes back to). */
const defaultFolder = () => path.join(app.getPath("documents"), "Doc Studio");

/** Set while quitting: windows closing then stay in the list reopened at the next launch. */
let quitting = false;
app.on("before-quit", () => {
  quitting = true;
});

/** Remember which folders have a window open (reopened at the next launch); every sidebar re-reads them. */
function saveOpenFolders() {
  for (const w of BrowserWindow.getAllWindows()) if (!w.isDestroyed()) w.webContents.send("fs:changed", null);
  if (!quitting) void store.setOpenFolders(windowFolders.all()).catch(() => {});
}

/**
 * Show `dir` in a window: the one already showing it, `replace`'s window, or a new one. With `docId`,
 * that document is opened there.
 */
function openFolder(dir: string, o: { replace?: Electron.WebContents; docId?: string } = {}) {
  const target = path.resolve(dir);
  const shownIn = windowFolders.find(target);
  const existing = shownIn !== undefined ? BrowserWindow.getAllWindows().find((w) => w.webContents.id === shownIn) : undefined;
  if (existing) {
    if (existing.isMinimized()) existing.restore();
    existing.focus();
    if (o.docId) existing.webContents.send("docs:reveal", o.docId);
    return;
  }
  const win = o.replace ? BrowserWindow.fromWebContents(o.replace) : null;
  void store.setFilesFolder(target).then(
    () => {
      if (win && !win.isDestroyed()) showFolder(win, target, o.docId);
      else createWindow(target, o.docId);
    },
    (e: Error) => dialog.showErrorBox("打不开文件夹", e.message),
  );
}

/** Load the app for `dir` in `win` (opening `docId`, when given). */
function showFolder(win: BrowserWindow, dir: string, docId?: string) {
  windowFolders.set(win.webContents.id, dir);
  win.setTitle(`${path.basename(dir)} — ${APP_NAME}`);
  saveOpenFolders();
  const hash = docId ? `#doc=${docId}` : (devEnv("DOC_STUDIO_HASH") ?? "");
  void win.loadURL(`${appUrl}?folder=${encodeURIComponent(dir)}${hash}`);
}

function createWindow(dir: string, docId?: string) {
  // Cascade new windows a little so they don't sit exactly on top of each other.
  const focused = BrowserWindow.getFocusedWindow();
  const at = focused ? { x: focused.getBounds().x + 28, y: focused.getBounds().y + 28 } : {};
  const win = new BrowserWindow({
    show: !smoke && devEnv("DOC_STUDIO_HIDDEN") !== "1", // hidden: smoke test / demo recording
    ...at,
    width: 1360,
    height: 860,
    minWidth: 900,
    minHeight: 560,
    title: APP_NAME,
    // Window/taskbar icon on Windows & Linux in dev (packaged builds embed it).
    ...(app.isPackaged || process.platform === "darwin" ? {} : { icon: path.join(projectRoot, "resources", "icon.png") }),
    // macOS: content under a hidden title bar; traffic lights centred in the 52px (h-13) header row.
    // Windows/Linux: native frame with min/max/close; menu bar shows on Alt.
    ...(process.platform === "darwin" ? { titleBarStyle: "hidden" as const, trafficLightPosition: { x: 18, y: 19 } } : { autoHideMenuBar: true }),
    webPreferences: {
      preload: path.join(import.meta.dirname, "preload.cjs"),
      contextIsolation: true,
      nodeIntegration: false,
      sandbox: true,
    },
  });
  // Never navigate the app window away; open http(s) links in the system browser.
  const openExternal = (url: string) => /^https?:\/\//.test(url) && void shell.openExternal(url);
  win.webContents.setWindowOpenHandler(({ url }) => {
    openExternal(url);
    return { action: "deny" };
  });
  win.webContents.on("will-navigate", (event, url) => {
    if (!url.startsWith(appUrl)) {
      event.preventDefault();
      openExternal(url);
    }
  });
  // The title names the folder (the page's own <title> would replace it).
  win.on("page-title-updated", (e) => e.preventDefault());
  // The folder used last is where the AI puts new files that have no source folder.
  win.on("focus", () => {
    const d = windowFolders.get(win.webContents.id);
    if (d) void store.setFilesFolder(d).catch(() => {});
  });
  const contentsId = win.webContents.id;
  win.on("closed", () => {
    windowFolders.delete(contentsId);
    saveOpenFolders();
  });
  showFolder(win, dir, docId);
  if (smoke && BrowserWindow.getAllWindows().length === 1) win.webContents.once("did-finish-load", () => void runSmoke(win));
  return win;
}

/** 打开文件夹… (this window shows it) / 在新窗口中打开文件夹…: pick a folder. */
async function openFolderDialog(newWindow: boolean) {
  const focused = BrowserWindow.getFocusedWindow();
  const current = focused ? windowFolders.get(focused.webContents.id) : undefined;
  const dir = await pickFolder(focused, newWindow ? "在新窗口中打开文件夹" : "打开文件夹", current);
  if (dir) openFolder(dir, newWindow || !focused ? {} : { replace: focused.webContents });
}

// From inside the renderer: health, create a session, read the stream until the
// turn settles. Proves app:// proxy + token auth + NDJSON streaming end to end.
async function runSmoke(win: BrowserWindow) {
  const result = await win.webContents
    .executeJavaScript(
      `(async () => {
      const out = { title: document.title, root: !!document.getElementById("root"), bridge: typeof window.docStudio?.listDocs };
      out.docs = (await window.docStudio.listDocs()).length;
      out.health = (await fetch("/eve/v1/health")).status;
      const created = await (await fetch("/eve/v1/session", {
        method: "POST", headers: { "content-type": "application/json" },
        body: JSON.stringify({ message: "ping" }),
      })).json();
      out.session = created.ok;
      const res = await fetch("/eve/v1/session/" + created.sessionId + "/stream");
      const reader = res.body.getReader(); const dec = new TextDecoder();
      let buf = "", types = [];
      while (true) {
        const { done, value } = await reader.read(); if (done) break;
        buf += dec.decode(value, { stream: true });
        const lines = buf.split("\\n"); buf = lines.pop();
        for (const line of lines) { try { for (const f of JSON.parse(line).facts ?? []) types.push(f.type); } catch {} }
        if (types.includes("turn.settled")) { reader.cancel(); break; }
      }
      out.events = [...new Set(types)];
      await new Promise((r) => setTimeout(r, 1500)); // let the UI settle for the screenshot
      return out;
    })()`,
    )
    .catch((e: unknown) => ({ error: String(e) }));
  console.log("[SMOKE]", JSON.stringify(result));
  // DOC_STUDIO_SMOKE_MENU=<menu item id>: click a menu item (e.g. "settings", the ⌘, item) before the screenshot.
  const menuId = devEnv("DOC_STUDIO_SMOKE_MENU");
  if (menuId) {
    win.focus();
    Menu.getApplicationMenu()?.getMenuItemById(menuId)?.click();
    await new Promise((r) => setTimeout(r, 800));
  }
  const shot = devEnv("DOC_STUDIO_SMOKE_SHOT");
  if (shot) {
    const { writeFile } = await import("node:fs/promises");
    await writeFile(shot, (await win.webContents.capturePage()).toPNG());
  }
  const ok = !("error" in result) && result.session && result.events?.includes("turn.settled");
  app.exit(ok ? 0 : 1);
}

app.whenReady().then(async () => {
  // Packaged builds get the icon from electron-builder; in dev, replace Electron's default Dock icon.
  if (!app.isPackaged && process.platform === "darwin") app.dock?.setIcon(path.join(projectRoot, "resources", "icon.png"));
  installPermissionHandlers();
  // Unpackaged, `eve dev` (started by Vite) finds the key broker through a file it writes.
  if (devUrl) void startKeyBroker().catch((error) => console.error("[doc-studio] key broker:", error));
  // Where documents live as real files: ~/Documents/Doc Studio until the user picks another folder.
  if (!(await store.filesFolder())) await store.setFilesFolder(defaultFolder());
  // Once: documents that lived only inside the app get a file in the folder (before files are watched).
  await migrateToFolder(store)
    .then((r) => r.failed.length && console.error("[doc-studio] migrating to the file folder:", r.failed.join("; ")))
    .catch((e) => console.error("[doc-studio] migrating to the file folder:", e));
  // Once: copies the first version of that migration made of imports whose original is still there.
  await repairMigration(store, (file) => shell.trashItem(file)).catch((e) => console.error("[doc-studio] repairing the migration:", e));
  const ipc = registerIpc({
    defaultFolder: defaultFolder(),
    openFolder,
    store,
    isDev: Boolean(devUrl),
    appUrl,
    // First-launch samples: shipped as extraResources (electron-builder.yml), read from the repo in development.
    samplesDir: app.isPackaged ? path.join(process.resourcesPath, "samples") : path.join(projectRoot, "resources", "samples"),
  });
  installMenu({ isDev: Boolean(devUrl), openFolder: (newWindow) => void openFolderDialog(newWindow) });
  // Smoke runs check only when pointed at a test source (DOC_STUDIO_UPDATE_URL + DOC_STUDIO_SMOKE_MENU=checkUpdates).
  initUpdater({ enabled: updatesEnabled() && (!smoke || Boolean(updateUrlOverride())) && !devEnv("DOC_STUDIO_EXPORT_PDF") });
  await watchDocs(store, ipc.onDocSaved);
  if (!devUrl) {
    registerAppProtocol();
    // Start eve alongside the window instead of before it: the renderer loads its static files
    // right away, and its /eve/* requests wait for the server in the protocol handler.
    launchEve().catch((error) => {
      console.error("[doc-studio] failed to start eve:", error);
      if (!smoke) dialog.showErrorBox("Doc Studio 无法启动", `后台服务启动失败：${(error as Error).message}`);
      app.exit(1);
    });
  }
  // DOC_STUDIO_EXPORT_PDF=<docId>:<out.pdf>: export one document as PDF and exit (checks the print pipeline).
  const exportSpec = devEnv("DOC_STUDIO_EXPORT_PDF");
  if (exportSpec) {
    const [docId, ...rest] = exportSpec.split(":");
    const code = await exportPdf({ appUrl, docId: docId!, outPath: rest.join(":") }).then(
      () => 0,
      (error: unknown) => (console.error("[doc-studio] PDF export failed:", error), 1),
    );
    app.exit(code);
    return;
  }
  // The windows open at the last quit (their folders still there), else the current folder.
  const reopen = (await Promise.all((await store.openFolders()).map(async (d) => ((await stat(d).catch(() => null))?.isDirectory() ? d : null)))).filter(
    (d): d is string => d !== null,
  );
  const current = (await store.filesFolder())!;
  for (const d of reopen.length ? reopen : [current]) createWindow(d);
  // The current folder's window ends up in front.
  if (reopen.length > 1) openFolder(current);
  app.on("activate", () => {
    if (BrowserWindow.getAllWindows().length === 0) void store.filesFolder().then((d) => d && createWindow(d));
  });
  // Keep the Owlpin access token fresh (it lasts about an hour): off the startup path, every few minutes, and
  // right after the machine wakes up. Only this process refreshes (see owlpin-account.ts); the agent waits for it.
  if (!smoke) {
    const renew = () =>
      void import("./owlpin-account")
        .then((m) => m.refreshIfNeeded())
        .catch((error) => console.error("[doc-studio] renewing the Owlpin sign-in:", error));
    renew();
    setInterval(renew, 5 * 60 * 1000).unref();
    powerMonitor.on("resume", renew);
  }
});

app.on("window-all-closed", () => {
  if (process.platform !== "darwin") app.quit();
});
app.on("will-quit", () => void eve?.stop());
