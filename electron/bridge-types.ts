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

export type SettingsView = {
  hasApiKey: boolean;
  apiKeySource: "settings" | "environment" | "none";
  model: string;
  isDev: boolean;
  workspace: string;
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
  getSettings(): Promise<SettingsView>;
  saveSettings(patch: { apiKey?: string | null; model?: string }): Promise<SettingsView>;
};
