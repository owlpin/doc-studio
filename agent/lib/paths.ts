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

/**
 * Root of the document workspace shared by the Electron main process (imports,
 * previews, save-as) and the eve server (tools). Override with DOC_STUDIO_WORKSPACE.
 */
export function workspaceRoot(): string {
  return process.env.DOC_STUDIO_WORKSPACE ?? path.join(appDataDir(), APP_NAME, "workspace");
}
