import type { DocStudioBridge } from "../../electron/bridge-types";

export type { MenuCommand } from "../../electron/bridge-types";
export type { CompareSide, CompareSpec, DocCompare, ExcelCompare, SheetAlign, WordCompare, WordRow } from "../../electron/bridge-types";
export type { ApiProfileInput, ApiProfileView, ApiProviderView } from "../../electron/bridge-types";
export type { FileNode, FileTree } from "../../electron/files-folder";
export type { Cell, CellStyle, ConditionalFormat, DataValidation, DocMeta, DocPreview, DraftInfo, DraftOp, SettingsView, SubscriptionView, SignInState, ModelOption, OwlpinBalance, UsageView, TestResult, SheetDiff, WordBlock, WordDiff, ExternalImport, UpdateState } from "../../electron/bridge-types";

declare global {
  interface Window {
    docStudio?: DocStudioBridge;
  }
}

/** Undefined when the renderer is opened in a plain browser instead of the Electron shell. */
export const bridge: DocStudioBridge | undefined = window.docStudio;
