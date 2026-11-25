import type { DocStudioBridge } from "../../electron/bridge-types";

export type { DocMeta, DocPreview, SettingsView } from "../../electron/bridge-types";

declare global {
  interface Window {
    docStudio?: DocStudioBridge;
  }
}

/** Undefined when the renderer is opened in a plain browser instead of the Electron shell. */
export const bridge: DocStudioBridge | undefined = window.docStudio;
