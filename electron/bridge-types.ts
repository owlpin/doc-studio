import type { DocMeta } from "../agent/lib/document-store";
import type { SheetDiff } from "../agent/lib/drafts/engine";
import type { CellStyle, ConditionalFormat, DataValidation, DraftOp } from "../agent/lib/drafts/ops";
import type { RecipeInfo } from "../agent/lib/drafts/recipes";
import type { Cell } from "../agent/lib/formats/excel/read";
import type { WordDiff } from "../agent/lib/drafts/word-engine";
import type { ExternalImport } from "./external-edit";
import type { CompareSheetTab, CompareSide, CompareSpec, ExcelCompare, SheetWindow, WordCompare } from "../agent/lib/compare/service";
import type { SheetAlign } from "../agent/lib/compare/sheet-align";
import type { WordRow } from "../agent/lib/compare/word-align";
import type { Block as WordBlock } from "../agent/lib/formats/word/model";

export type { CompareSheetTab, CompareSide, CompareSpec, ExcelCompare, SheetAlign, SheetWindow, WordCompare, WordRow };
export type DocCompare = WordCompare | ExcelCompare;

export type { Cell, CellStyle, ConditionalFormat, DataValidation, DocMeta, DraftOp, RecipeInfo, SheetDiff, WordBlock, WordDiff, ExternalImport };

export type DraftInfo = {
  /** clean = no draft; draft = unsaved changes; review = agent changes waiting for accept/reject. */
  mode: "clean" | "draft" | "review";
  entries: { id: string; label: string; author: "user" | "agent"; status: "applied" | "pending" }[];
  canUndo: boolean;
  canRedo: boolean;
};

export type DocPreview =
  | {
      kind: "excel";
      docId: string;
      sheets: { name: string; hidden: boolean; rowCount: number; colCount: number }[];
      sheet: string;
      /** First window of the raw A1-aligned grid; fetch the rest with `rows()`. */
      rows: Cell[][];
      /** Total rows in the sheet. */
      rowCount: number;
      /** Content version: rows fetched under a different rev are stale. */
      rev: string;
      colCount: number;
      /** Frozen panes set in the draft (null: as in the file). */
      freeze: { rows: number; cols: number } | null;
      /** Conditional formats added in the draft. */
      conditional: ConditionalFormat[];
      /** Data validations added in the draft. */
      validations: DataValidation[];
      /** [row, col, formula without "="] for the rows included. */
      formulas: [number, number, string][];
      /** [row, col, formatting override] for the rows included. */
      styles: [number, number, CellStyle][];
      /** Highlights: vs the saved file (draft) or vs before the pending changes (review). */
      diff: SheetDiff | null;
      draft: DraftInfo;
    }
  | {
      kind: "word";
      docId: string;
      /** Current (draft) content, without raw XML. */
      blocks: WordBlock[];
      /** Image zip path -> data URL. */
      images: Record<string, string>;
      /** Highlights: vs the saved file (draft) or vs before the pending changes (review). */
      diff: WordDiff | null;
      draft: DraftInfo;
    }
  | { kind: "report"; docId: string; markdown: string };

export type SheetRows = {
  sheet: string;
  from: number;
  rowCount: number;
  rev: string;
  rows: Cell[][];
  formulas: [number, number, string][];
  styles: [number, number, CellStyle][];
};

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
  /** Rows [from, to) of the sheet's current draft content (lazy loading). */
  rows(docId: string, sheet: string, from: number, to: number): Promise<SheetRows>;
  /** Side-by-side comparison: a draft against its base, or two saved versions (Excel: one sheet, by display name). */
  compare(spec: CompareSpec, sheet?: string): Promise<DocCompare>;
  /** Rows [from, to) of one side of an Excel comparison (lazy loading). */
  compareRows(side: CompareSide, sheet: string, from: number, to: number): Promise<SheetRows>;
  saveAs(docId: string, sheet?: string): Promise<string | null>;
  removeDoc(docId: string): Promise<void>;
  /** Open in the default desktop app (Word, Excel, WPS…) as a working copy, draft included; saves there come back as versions. */
  openExternal(docId: string): Promise<void>;
  /** A new empty Word document or Excel workbook named `name` (extension added, made unique). */
  createBlank(kind: "word" | "excel", name: string): Promise<DocMeta>;
  /** The app the document opens in: its name (macOS) and icon as a data URL; null if unknown. */
  clientApp(docId: string): Promise<{ name: string | null; icon: string | null } | null>;
  onExternalImported(cb: (info: ExternalImport) => void): () => void;
  onExternalError(cb: (message: string) => void): () => void;
  /** Reusable step lists captured from drafts (applied and managed through the AI). */
  recipes: {
    /** Capture the document's accepted draft steps under `name` (same name replaces). */
    save(docId: string, name: string): Promise<{ name: string; steps: number; skipped: number }>;
  };
  drafts: {
    undo(docId: string): Promise<void>;
    redo(docId: string): Promise<void>;
    accept(docId: string): Promise<void>;
    /** Reject a pending entry (or all); for Word, `blockId` rejects only the changes to that block. */
    reject(docId: string, entryId?: string, blockId?: string): Promise<{ dropped: string[] }>;
    discard(docId: string): Promise<void>;
    commit(docId: string, name?: string): Promise<{ meta: DocMeta; warnings: string[] }>;
    summary(): Promise<Record<string, { changes: number; pending: number }>>;
    onChanged(cb: (docId: string) => void): () => void;
  };
  /** Edit menu undo/redo (the renderer decides between text undo and draft undo). */
  onEditCommand(cb: (cmd: "undo" | "redo") => void): () => void;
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
