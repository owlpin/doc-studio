import type { DocMeta } from "../agent/lib/document-store";
import type { SheetDiff } from "../agent/lib/drafts/engine";
import type { CellStyle, ConditionalFormat, DataValidation, DraftOp } from "../agent/lib/drafts/ops";
import type { BatchResult, RecipeInfo } from "../agent/lib/drafts/recipes";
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

export type SubscriptionView = {
  id: "workbuddy" | "qwenwork";
  label: string;
  homepage: string;
  /** Shown on the card: this is an unofficial client of the vendor's subscription. */
  risk: string;
  signedIn: boolean;
  account?: string;
  /** The model chosen for this subscription (empty = the first one listed). */
  model?: string;
};

/** The Owlpin account: signed-in users chat with the free model, or paid models billed in Doc Studio credits. */
export type OwlpinView = {
  signedIn: boolean;
  /** Signed in, but the token has lapsed: sign in again. */
  expired: boolean;
  email?: string;
  name?: string;
  /** The chosen model's display name. */
  model: string;
  /** The chosen paid model's id; unset = the free model. */
  modelId?: string;
  /** Whether the chosen model is paid (billed in Doc Studio credits). */
  paid: boolean;
};

/** Doc Studio credits: 1 credit = 1 Cloudflare Workers AI neuron; can be slightly negative after a paid chat. */
export type OwlpinBalance = { neurons: number };

/** One Doc Studio credit change (the last three months are listed). */
export type CreditEntry = {
  id: string;
  /** ISO time */
  at: string;
  /** positive: redeemed / adjusted; negative: a paid chat */
  delta: number;
  reason: "chat" | "redeem" | "admin_adjust";
  /** the paid model's short name (chats only) */
  model?: string;
  inputTokens?: number;
  outputTokens?: number;
  /** the chat was cut short; charged for what had been used */
  partial: boolean;
};

export type CreditHistory = { entries: CreditEntry[]; hasNextPage: boolean; page: number; since?: string };

export type RedeemResult =
  /** A Doc Studio credit code: `balance` is the new Doc Studio balance. */
  | { kind: "neurons"; added: number; balance: number }
  /** An Ast credit code: redeemed into the Ast (app generation) account instead. */
  | { kind: "credits"; added: number; balance: number };

export type SettingsView = {
  /** The model source in effect. */
  active?: "owlpin" | "workbuddy" | "qwenwork";
  owlpin: OwlpinView;
  subscriptions: SubscriptionView[];
  activeSummary?: string;
  activeError?: string;
  isDev: boolean;
  workspace: string;
  settingsPath: string;
  appVersion: string;
};

export type SignInState = { state: "idle" | "waiting" | "done" | "error"; url?: string; error?: string };

export type ModelOption = { id: string; name: string; context?: number; free?: boolean; rate?: number };

export type TestResult = { ok: boolean; message: string; ms?: number };

export type UsageView = {
  plan?: string;
  windows?: { name: string; used?: number; display?: string }[];
  balance?: string;
  until?: string;
  error?: string;
};

export type DocStudioBridge = {
  platform: string;
  listDocs(): Promise<DocMeta[]>;
  importDialog(): Promise<DocMeta[]>;
  importFiles(files: File[]): Promise<{ imported: DocMeta[]; errors: string[] }>;
  preview(docId: string, sheet?: string): Promise<DocPreview>;
  /** Rows [from, to) of the sheet's current draft content (lazy loading). */
  rows(docId: string, sheet: string, from: number, to: number): Promise<SheetRows>;
  /** Side-by-side comparison: a draft against its base, or two saved versions (Excel: one sheet, by tab id). */
  compare(spec: CompareSpec, sheet?: string): Promise<DocCompare>;
  /** Rows [from, to) of one side of an Excel comparison (lazy loading). */
  compareRows(side: CompareSide, sheet: string, from: number, to: number): Promise<SheetRows>;
  /** Save a copy (Word and reports can also be saved as PDF). */
  saveAs(docId: string, sheet?: string): Promise<string | null>;
  /** Print view (the hidden window exporting a PDF): the document has rendered, or failed to. */
  printReady(error?: string): void;
  removeDoc(docId: string): Promise<void>;
  /** Open in the default desktop app (Word, Excel, WPS…) as a working copy, draft included; saves there come back as versions. */
  openExternal(docId: string): Promise<void>;
  /** A new empty Word document or Excel workbook named `name` (extension added, made unique). */
  createBlank(kind: "word" | "excel", name: string): Promise<DocMeta>;
  /** The app the document opens in: its name (macOS) and icon as a data URL; null if unknown. */
  clientApp(docId: string): Promise<{ name: string | null; icon: string | null } | null>;
  onExternalImported(cb: (info: ExternalImport) => void): () => void;
  onExternalError(cb: (message: string) => void): () => void;
  /** Reusable step lists captured from drafts (applied from the recipe menu or through the AI). */
  recipes: {
    /** Capture the document's accepted draft steps under `name` (same name replaces). */
    save(docId: string, name: string): Promise<{ name: string; steps: number; skipped: number }>;
    list(): Promise<RecipeInfo[]>;
    /** Recipes whose columns all appear in one of the workbook's sheets (and the sheet to apply them to). */
    matches(docId: string): Promise<{ id: string; name: string; sheet: string }[]>;
    rename(id: string, name: string): Promise<RecipeInfo>;
    remove(id: string): Promise<void>;
    /** Spreadsheets the recipe fits; `blocked` says why one can't take part in a batch run. */
    targets(id: string): Promise<{ docId: string; name: string; sheet: string; createdAt: string; blocked?: string }[]>;
    /** Apply to several documents; with `save`, each result is saved as a new version without review. */
    applyMany(id: string, docIds: string[], save: boolean): Promise<{ recipe: string; results: BatchResult[] }>;
    /** Apply to the document's draft (big changes wait for review); `notes` are steps that didn't fit. */
    apply(docId: string, id: string, sheet?: string): Promise<{ name: string; status: "applied" | "pending"; notes: string[] }>;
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
  /** Opens the sign-in page of a subscription or the Owlpin account (`id` "owlpin") in the browser; poll signInStatus for the outcome. */
  signIn(id: string): Promise<void>;
  signInStatus(id: string): Promise<SignInState>;
  cancelSignIn(id: string): Promise<void>;
  signOut(id: string): Promise<SettingsView>;
  listModels(id: string, fresh?: boolean): Promise<ModelOption[]>;
  /** Makes the subscription (and model) the one the agent uses from the next message. */
  setActive(id: string, model: string): Promise<SettingsView>;
  /** `id` may be "owlpin" (`model` empty = the free model). */
  testSubscription(id: string, model: string): Promise<TestResult>;
  usage(id: string): Promise<UsageView>;
  owlpin: {
    logout(): Promise<SettingsView>;
    /** The free model first, then the paid ones. */
    models(): Promise<ModelOption[]>;
    balance(): Promise<OwlpinBalance>;
    redeem(code: string): Promise<RedeemResult>;
    /** The last three months of credit changes, newest first, 30 per page. */
    history(page: number): Promise<CreditHistory>;
  };
};
