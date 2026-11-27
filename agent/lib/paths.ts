import os from "node:os";
import path from "node:path";

export const APP_NAME = "Doc Studio";

/** Same location Electron's app.getPath("appData") resolves to. */
export function appDataDir(): string {
  const home = os.homedir();
  switch (process.platform) {
    case "darwin":
      return path.join(home, "Library", "Application Support");
    case "win32":
      return process.env.APPDATA ?? path.join(home, "AppData", "Roaming");
    default:
      return process.env.XDG_CONFIG_HOME ?? path.join(home, ".config");
  }
}

/** App state shared by the Electron main process and the eve server (== Electron userData). */
export function appStateDir(): string {
  return process.env.DOC_STUDIO_HOME ?? path.join(appDataDir(), APP_NAME);
}

/** Document workspace. Override with DOC_STUDIO_WORKSPACE. */
export function workspaceRoot(): string {
  return process.env.DOC_STUDIO_WORKSPACE ?? path.join(appStateDir(), "workspace");
}

/** Subscription sign-ins (WorkBuddy / 千问办公) and the chosen model, read by the agent before each model call. */
export function subscriptionsFile(): string {
  return process.env.DOC_STUDIO_SUBSCRIPTIONS ?? path.join(appStateDir(), "subscriptions.json");
}
