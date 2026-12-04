// Crash capture: errors nobody caught in this process, renderer / GPU / helper processes that die, a window
// that stops responding. Everything goes to main.log; native crashes also leave a minidump in
// app.getPath("crashDumps") (kept locally, never uploaded), which 导出诊断信息 includes.
import { app, BrowserWindow, crashReporter, dialog, type WebContents } from "electron";
import { writeLog } from "./log";

/** Recent renderer crashes per window, so one that keeps crashing isn't reloaded forever. */
const rendererCrashes = new WeakMap<WebContents, number[]>();

/** Call as early as possible (before app ready): starts the local crash reporter. */
export function installCrashReporter() {
  try {
    crashReporter.start({ uploadToServer: false, compress: true });
  } catch (error) {
    console.error("[doc-studio] crash reporter:", error);
  }
}

export function installCrashHandlers({ quiet }: { quiet: boolean }) {
  // Without these, Electron shows its own error box for the first one; log instead and keep running.
  process.on("uncaughtException", (error) => console.error("[doc-studio] uncaught exception:", error));
  process.on("unhandledRejection", (reason) => console.error("[doc-studio] unhandled rejection:", reason));

  app.on("child-process-gone", (_e, details) => {
    if (details.reason === "clean-exit") return;
    console.error(`[doc-studio] ${details.type} process gone: ${details.reason} (exit ${details.exitCode})${details.name ? ` ${details.name}` : ""}`);
  });

  app.on("render-process-gone", (_e, contents, details) => {
    if (details.reason === "clean-exit") return;
    console.error(`[doc-studio] renderer gone: ${details.reason} (exit ${details.exitCode}) ${contents.getURL()}`);
    const win = BrowserWindow.fromWebContents(contents);
    if (!win || win.isDestroyed() || quiet) return;
    const now = Date.now();
    const recent = (rendererCrashes.get(contents) ?? []).filter((t) => now - t < 60_000);
    recent.push(now);
    rendererCrashes.set(contents, recent);
    if (recent.length <= 2) {
      // Once or twice: reload quietly. Documents and chats are saved, so nothing is lost.
      contents.reload();
      return;
    }
    void dialog
      .showMessageBox(win, {
        type: "error",
        title: "Doc Studio",
        message: "界面多次意外退出",
        detail: "可以重新加载再试一次。如果问题持续出现，请在「设置 → 关于」里导出诊断信息，附在意见反馈里发给我们。",
        buttons: ["重新加载", "关闭"],
        defaultId: 0,
        cancelId: 1,
      })
      .then(({ response }) => {
        if (response === 0 && !win.isDestroyed()) contents.reload();
      });
  });

  app.on("web-contents-created", (_e, contents) => {
    contents.on("unresponsive", () => console.warn(`[doc-studio] window unresponsive: ${contents.getURL()}`));
    contents.on("responsive", () => console.warn(`[doc-studio] window responsive again: ${contents.getURL()}`));
    contents.on("preload-error", (_ev, preloadPath, error) => console.error(`[doc-studio] preload ${preloadPath} failed:`, error));
    contents.on("did-fail-load", (_ev, code, description, url, isMainFrame) => {
      if (isMainFrame && code !== -3) console.error(`[doc-studio] page failed to load: ${code} ${description} ${url}`);
    });
    // The renderer's warnings and errors (uncaught ones included) go to main.log too.
    contents.on("console-message", (event) => {
      const { level, message, sourceId, lineNumber } = event;
      if (level !== "warning" && level !== "error") return;
      const where = sourceId ? ` (${sourceId.replace(/^.*\//, "")}:${lineNumber})` : "";
      writeLog("main", "renderer", level === "warning" ? "warn" : "error", message + where);
    });
  });
}
