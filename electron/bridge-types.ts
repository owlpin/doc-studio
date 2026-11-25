import type { DocMeta } from "../agent/lib/document-store";
import type { Cell } from "../agent/lib/formats/excel/read";

export type { DocMeta };

export type DocPreview =
  | {
      kind: "excel";
      docId: string;
      sheets: { name: string; hidden: boolean; rowCount: number; colCount: number }[];
      sheet: string;
      /** Raw A1-aligned grid (column headers are letters). */
      rows: Cell[][];
      colCount: number;
      truncatedRows: number;
    }
  | { kind: "report"; docId: string; markdown: string };

export type ProviderView = {
  /** A key is available (the user's own or a preset one). */
  hasKey: boolean;
  keySource?: "user" | "preset";
  /** Masked preview of the user's own key; preset keys are never sent to the renderer. */
  keyPreview?: string;
  /** The user's own values (empty = use preset/default). */
  baseURL?: string;
  model?: string;
  contextWindow?: number;
  /** Values preset by the distributor (bundled defaults.json or env), without the key. */
  preset: { baseURL?: string; model?: string; contextWindow?: number };
};

export type SettingsView = {
  /** The provider in effect (user's choice, else the preset one). */
  activeProvider?: string;
  /** Provider chosen by the bundled defaults, if any. */
  presetProvider?: string;
  providers: Record<string, ProviderView>;
  /** ANTHROPIC_API_KEY is set in the environment (used when no provider is active). */
  envFallback: boolean;
  activeSummary?: string;
  activeError?: string;
  isDev: boolean;
  workspace: string;
  settingsPath: string;
  defaultsPath?: string;
};

/** apiKey: undefined = keep, null = clear, string = replace. */
export type ProviderPatch = {
  apiKey?: string | null;
  baseURL?: string;
  model?: string;
  contextWindow?: number | null;
};

export type DocStudioBridge = {
  platform: string;
  listDocs(): Promise<DocMeta[]>;
  importDialog(): Promise<DocMeta[]>;
  importFiles(files: File[]): Promise<{ imported: DocMeta[]; errors: string[] }>;
  preview(docId: string, sheet?: string): Promise<DocPreview>;
  saveAs(docId: string, sheet?: string): Promise<string | null>;
  removeDoc(docId: string): Promise<void>;
  revealWorkspace(): Promise<void>;
  onDocsChanged(cb: () => void): () => void;
  /** Fired by the app menu (⌘, / Ctrl+,). */
  onOpenSettings(cb: () => void): () => void;
  getSettings(): Promise<SettingsView>;
  saveProvider(id: string, patch: ProviderPatch, activate: boolean): Promise<SettingsView>;
  testProvider(id: string, patch: ProviderPatch): Promise<{ ok: boolean; message: string; ms?: number }>;
  /** Drop the user's own model settings and go back to the bundled defaults. */
  resetToPreset(): Promise<SettingsView>;
};
