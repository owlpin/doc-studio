// The Microsoft Store (MSIX) build: the same code as the NSIS build, told apart at run time.
// - The Store installs updates: no electron-updater (it would put the NSIS installer over the package).
// - MSIX redirects the app's writes under %APPDATA% into the package's private folder, which other programs
//   (Word / WPS opening a working copy, Explorer showing the workspace) can't see: the workspace lives in
//   Documents instead. The rest of the app state (sign-ins, eve runtime) is only read by the app itself.
// - No WorkBuddy / 千问办公 sign-in: unofficial clients of third-party services are against Store policy.
import { app } from "electron";
import path from "node:path";
import { APP_NAME, workspaceRoot } from "../agent/lib/paths";

export const isStoreApp = Boolean(process.windowsStore);

/** The document workspace: Documents\Doc Studio in the Store build, else the default (agent/lib/paths.ts). */
export function appWorkspace(): string {
  return isStoreApp ? path.join(app.getPath("documents"), APP_NAME) : workspaceRoot();
}
