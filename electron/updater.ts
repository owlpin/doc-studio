// Auto-update via electron-updater, fed from the generic (object storage / CDN) source set as `publish` in
// electron-builder.yml (written into the package as resources/app-update.yml).
// Windows: downloads in the background, installs on "重启更新" or the next quit.
// macOS: the app is ad-hoc signed, which Squirrel.Mac refuses to update: only check, then link to the dmg.
import { app, BrowserWindow, shell } from "electron";
import { readFileSync } from "node:fs";
import path from "node:path";
import type { UpdateState } from "./bridge-types";
import { handle } from "./security";
import { isStoreApp } from "./store-app";
import { pickDmg } from "./update-files";

type AutoUpdater = (typeof import("electron-updater"))["autoUpdater"];

const FIRST_CHECK_MS = 10_000;
const CHECK_EVERY_MS = 4 * 60 * 60 * 1000;
const isMac = process.platform === "darwin";

let state: UpdateState = { status: "idle" };
let updater: Promise<AutoUpdater | null> | null = null;
/** Base URL of the update source (ends with "/"); the dmg link on macOS is relative to it. */
let feedUrl = "";

function setState(next: UpdateState) {
  state = next;
  for (const w of BrowserWindow.getAllWindows()) w.webContents.send("update:state", state);
}

/** `url:` from the packaged app-update.yml (electron-builder writes it from `publish`). */
function packagedFeedUrl(): string {
  try {
    const yml = readFileSync(path.join(process.resourcesPath, "app-update.yml"), "utf8");
    return /^url:\s*['"]?([^'"\s]+)/m.exec(yml)?.[1] ?? "";
  } catch {
    return "";
  }
}

function load(): Promise<AutoUpdater | null> {
  updater ??= import("electron-updater")
    .then((mod) => {
      const autoUpdater = (mod.autoUpdater ?? (mod as unknown as { default: typeof mod }).default.autoUpdater) as AutoUpdater;
      // DOC_STUDIO_UPDATE_URL=<url>: another source (testing against a local server). Unpackaged builds only.
      const override = updateUrlOverride();
      if (override) {
        autoUpdater.setFeedURL({ provider: "generic", url: override });
        autoUpdater.forceDevUpdateConfig = !app.isPackaged;
      }
      feedUrl = (override ?? packagedFeedUrl()).replace(/\/?$/, "/");
      autoUpdater.autoDownload = !isMac;
      autoUpdater.autoInstallOnAppQuit = !isMac;
      autoUpdater.logger = null;

      autoUpdater.on("checking-for-update", () => setState({ status: "checking" }));
      autoUpdater.on("update-not-available", () => setState({ status: "not-available" }));
      autoUpdater.on("update-available", (info) => {
        if (!isMac) return setState({ status: "downloading", version: info.version, percent: 0 });
        // An x64 build running under Rosetta is pointed at the arm64 dmg.
        const arch = process.arch === "arm64" || app.runningUnderARM64Translation ? "arm64" : "x64";
        const dmg = pickDmg(info.files, arch);
        const url = dmg ? new URL(dmg.url, feedUrl).toString() : feedUrl;
        setState({ status: "manual", version: info.version, url });
      });
      autoUpdater.on("download-progress", (p) => {
        const version = state.status === "downloading" ? state.version : "";
        setState({ status: "downloading", version, percent: Math.floor(p.percent) });
      });
      autoUpdater.on("update-downloaded", (info) => setState({ status: "downloaded", version: info.version }));
      autoUpdater.on("error", (error) => {
        console.error("[doc-studio] auto-update:", error);
        // A failed download keeps nothing to install; a failed check after a download keeps the download.
        if (state.status !== "downloaded" && state.status !== "manual") setState({ status: "error", message: error.message });
      });
      return autoUpdater;
    })
    .catch((error: unknown) => {
      console.error("[doc-studio] loading electron-updater:", error);
      return null;
    });
  return updater;
}

async function check() {
  // Already found: checking again would only download it again.
  if (state.status === "downloaded" || state.status === "downloading" || state.status === "checking") return state;
  const u = await load();
  if (!u) return state;
  await u.checkForUpdates().catch(() => {}); // reported through the "error" event
  return state;
}

/** DOC_STUDIO_UPDATE_URL, honoured only by unpackaged (dev / test) builds: an installed app updates from its own feed. */
export function updateUrlOverride(): string | undefined {
  return app.isPackaged ? undefined : process.env.DOC_STUDIO_UPDATE_URL || undefined;
}

/** Only packaged builds update themselves (or an unpackaged build given DOC_STUDIO_UPDATE_URL). */
export function updatesEnabled(): boolean {
  if (isStoreApp) return false; // the Microsoft Store updates it
  return app.isPackaged || Boolean(updateUrlOverride());
}

export function initUpdater({ enabled }: { enabled: boolean }) {
  if (!enabled) state = isStoreApp ? { status: "store" } : { status: "disabled" };
  handle("update:getState", () => state);
  handle("update:check", () => (enabled ? check() : state));
  handle("update:install", async () => {
    if (state.status === "manual") {
      // The URL comes from the update feed: only ever open a web page.
      if (isHttps(state.url)) void shell.openExternal(state.url);
      return;
    }
    if (state.status !== "downloaded") return;
    const u = await load();
    // Silent: the installer reuses the previous install location; relaunch once installed.
    u?.quitAndInstall(true, true);
  });
  if (!enabled) return;
  setTimeout(() => void check(), FIRST_CHECK_MS).unref();
  setInterval(() => void check(), CHECK_EVERY_MS).unref();
}

/** Menu → 检查更新…: check now (the About page shows the outcome). */
export function checkNow() {
  if (state.status !== "disabled" && state.status !== "store") void check();
}

function isHttps(url: string): boolean {
  try {
    return new URL(url).protocol === "https:";
  } catch {
    return false;
  }
}
