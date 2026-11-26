import type { DocStudioBridge } from "../../electron/bridge-types";

export type { Cell, CellStyle, ConditionalFormat, DataValidation, DocMeta, DocPreview, DraftInfo, DraftOp, RecipeInfo, SettingsView, SheetDiff, WordBlock, WordDiff, EditUnit, WordOp } from "../../electron/bridge-types";

declare global {
  interface Window {
    docStudio?: DocStudioBridge;
  }
}

/** Undefined when the renderer is opened in a plain browser instead of the Electron shell. */
export const bridge: DocStudioBridge | undefined = window.docStudio;
