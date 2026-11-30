// Main-process guards: IPC only from the app's own window, no new windows or navigation away from the
// app in any webContents, and no web permissions beyond writing to the clipboard.
import { app, ipcMain, session, type IpcMainInvokeEvent, type WebContents } from "electron";
import { isAppUrl } from "./security-policy";

/** Where the renderer is served from (`app://doc-studio/`, or the Vite dev server). */
let appUrl = "app://doc-studio/";
/** webContents of hidden PDF print windows → the document each prints: they may only use the print:* channels. */
const printContents = new Map<number, string>();

export function markPrintWindow(contents: WebContents, docId: string) {
  const id = contents.id;
  printContents.set(id, docId);
  contents.once("destroyed", () => printContents.delete(id));
}

/** The document a print window renders, or undefined for any other webContents. */
export function printDocOf(contents: WebContents): string | undefined {
  return printContents.get(contents.id);
}

export function isPrintWindow(contents: WebContents): boolean {
  return printContents.has(contents.id);
}

/** The event comes from the main frame of an app window (not a print window, not another origin or an iframe). */
export function isTrustedSender(e: IpcMainInvokeEvent | Electron.IpcMainEvent): boolean {
  const frame = e.senderFrame;
  if (!frame || frame.parent) return false; // gone, or an iframe
  if (isPrintWindow(e.sender)) return false;
  return isAppUrl(frame.url, appUrl);
}

/** `ipcMain.handle` that rejects calls from anything but the app window. */
export function handle<A extends unknown[], R>(channel: string, listener: (e: IpcMainInvokeEvent, ...args: A) => R) {
  ipcMain.handle(channel, (e, ...args) => {
    if (!isTrustedSender(e)) throw new Error(`blocked IPC "${channel}" from an untrusted sender`);
    return listener(e, ...(args as A));
  });
}

/** Before any window exists (the web-contents guard must see every webContents). */
export function installWebContentsGuard(url: string) {
  appUrl = url;
  app.on("web-contents-created", (_e, contents) => {
    // Windows that need links opened in the browser install their own handler afterwards (it replaces this one).
    contents.setWindowOpenHandler(() => ({ action: "deny" }));
    contents.on("will-navigate", (event, target) => {
      if (!isAppUrl(target, appUrl)) event.preventDefault();
    });
    contents.on("will-redirect", (event, target) => {
      if (event.isMainFrame && !isAppUrl(target, appUrl)) event.preventDefault();
    });
    contents.on("will-attach-webview", (event) => event.preventDefault());
  });
}

/** After app ready: deny every permission request except clipboard writes from the app (About page "复制"). */
export function installPermissionHandlers() {
  const allowed = (permission: string, url: string | undefined) => permission === "clipboard-sanitized-write" && isAppUrl(url, appUrl);
  session.defaultSession.setPermissionRequestHandler((contents, permission, callback, details) => {
    callback(allowed(permission, details.requestingUrl || contents?.getURL()));
  });
  session.defaultSession.setPermissionCheckHandler((contents, permission, origin, details) =>
    allowed(permission, details.requestingUrl || origin || contents?.getURL()),
  );
}
