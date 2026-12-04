import type { DocMeta } from "../agent/lib/document-store";
import type { SheetDiff } from "../agent/lib/drafts/engine";
import type { CellStyle, ConditionalFormat, DataValidation, DraftOp, SheetFilter } from "../agent/lib/drafts/ops";
import type { Cell } from "../agent/lib/formats/excel/read";
import type { ExternalImport } from "./external-edit";
import type { CompareSheetTab, CompareSide, CompareSpec, ExcelCompare, SheetWindow, WordCompare } from "../agent/lib/compare/service";
import type { SheetAlign } from "../agent/lib/compare/sheet-align";
import type { WordRow } from "../agent/lib/compare/word-align";
import type { Block as WordBlock } from "../agent/lib/formats/word/model";
import type { WordOp, WordRenames } from "../agent/lib/drafts/word-ops";

export type { CompareSheetTab, CompareSide, CompareSpec, ExcelCompare, SheetAlign, SheetWindow, WordCompare, WordRow };
export type DocCompare = WordCompare | ExcelCompare;

export type { Cell, CellStyle, ConditionalFormat, DataValidation, DocMeta, DraftOp, SheetDiff, SheetFilter, WordBlock, WordOp, ExternalImport };

export type DraftInfo = {
  /** clean = no draft; draft = changes not yet written to the file. */
  mode: "clean" | "draft";
  entries: { id: string; label: string; author: "user" | "agent" }[];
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
      /** Column widths in Excel's units (characters), by column; null: the default width. */
      colWidths: (number | null)[];
      /** Hidden rows and columns (0-based). */
      hiddenRows: number[];
      hiddenCols: number[];
      /** The AutoFilter: range and, by column, the texts shown ("" = blank). */
      filter: SheetFilter | null;
      /** [row, height in points] of rows with a height of their own. */
      rowHeights: [number, number][];
      /** Merged ranges ("A1:C1"). */
      merges: string[];
      /** Conditional formats added in the draft. */
      conditional: ConditionalFormat[];
      /** Data validations added in the draft. */
      validations: DataValidation[];
      /** [row, col, formula without "="] for the rows included. */
      formulas: [number, number, string][];
      /** [row, col, formatting override] for the rows included. */
      styles: [number, number, CellStyle][];
      /** Highlights vs the saved file while changes are being written (draft). */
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
      draft: DraftInfo;
      /** Saves of manual edits the block ids reflect (each can renumber blocks); sent back with manual edits. */
      gen: number;
      /** The renames of each of those saves, oldest first (renames[g]: from generation g to g + 1). */
      renames: WordRenames[];
      /** What saving the user's edits did that they should know (e.g. tracked changes accepted): shown once. */
      notices?: string[];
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

/** The Owlpin account (Owlpin Gateway): signed-in users chat with the gateway's "Auto" model, paying with credits. */
export type OwlpinView = {
  signedIn: boolean;
  /** Signed in, but the sign-in can no longer be used: sign in again. */
  expired: boolean;
  email?: string;
  /** The model's display name. */
  model: string;
};

/** The Owlpin account's credit balance. */
export type OwlpinBalance = {
  /** For display, truncated to 2 decimals, e.g. "1,234.5". */
  credits: string;
  /** Micro-credits (1 credit = 1,000,000). */
  balance: number;
};

/** A vendor whose official API can be added with an API key. */
export type ApiProviderView = {
  id: string;
  label: string;
  /** Empty for "custom". */
  baseURL: string;
  /** Where to create an API key (empty for "custom"). */
  homepage: string;
  hint?: string;
  models: { id: string; context?: number }[];
};

/** An official API the user added. The key never leaves the main process: only `keyHint` (`sk-…a1b2`). */
export type ApiProfileView = {
  id: string;
  /** The model source id: `api:<id>`. */
  source: string;
  provider: string;
  providerLabel: string;
  name: string;
  baseURL: string;
  model?: string;
  contextWindow?: number;
  keyHint: string;
};

/** What the API form saves; `id` when editing. */
export type ApiProfileInput = {
  id?: string;
  provider: string;
  name: string;
  baseURL: string;
  model?: string;
  contextWindow?: number;
};

export type SettingsView = {
  /** The model source in effect: "owlpin", a subscription id, or `api:<id>`. */
  active?: string;
  owlpin: OwlpinView;
  subscriptions: SubscriptionView[];
  apis: ApiProfileView[];
  apiProviders: ApiProviderView[];
  activeSummary?: string;
  activeError?: string;
  isDev: boolean;
  workspace: string;
  settingsPath: string;
  appVersion: string;
  /** "macOS 15.1 arm64": goes into feedback links. */
  system: string;
  /** The log folder (main.log, eve.log). */
  logsPath: string;
};

/** Settings pages the menu can open. */
export type SettingsPage = "model" | "about" | "privacy";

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

/** Auto-update. `manual` (macOS): the app can't replace itself, the dmg is downloaded from `url`. */
export type UpdateState =
  | { status: "disabled" }
  /** Microsoft Store build: the Store installs updates. */
  | { status: "store" }
  | { status: "idle" }
  | { status: "checking" }
  | { status: "not-available" }
  | { status: "downloading"; version: string; percent: number }
  | { status: "downloaded"; version: string }
  | { status: "manual"; version: string; url: string }
  | { status: "error"; message: string };

export type DocStudioBridge = {
  platform: string;
  listDocs(): Promise<DocMeta[]>;
  importDialog(): Promise<DocMeta[]>;
  /** Pick files from the computer to reference in a chat message, without adding them to the workspace. */
  referenceDialog(): Promise<DocMeta[]>;
  importFiles(files: File[]): Promise<{ imported: DocMeta[]; errors: string[] }>;
  /** Import the bundled sample files (first-launch guide); the spreadsheet comes first. */
  importSamples(): Promise<DocMeta[]>;
  preview(docId: string, sheet?: string): Promise<DocPreview>;
  /** Rows [from, to) of the sheet's current draft content (lazy loading). */
  rows(docId: string, sheet: string, from: number, to: number): Promise<SheetRows>;
  /** A column's values for the filter list ("" = blank), with row counts; `selected`: the column's criterion, if any. */
  filterValues(
    docId: string,
    sheet: string,
    col: number,
  ): Promise<{ values: { text: string; count: number }[]; total: number; header: Cell; selected: string[] | null }>;
  /** Cells of a sheet whose value matches `query`: [row, col] in reading order (at most 10 000; `total` counts all). */
  find(docId: string, sheet: string, query: string, opts?: { matchCase?: boolean; whole?: boolean }): Promise<{ hits: [number, number][]; total: number; rev: string }>;
  /** Questions to offer on an empty chat, made from the spreadsheet's columns (empty: use the defaults). */
  suggestions(docId: string, sheet?: string): Promise<string[]>;
  /** Side-by-side comparison: a draft against its base, or two saved versions (Excel: one sheet, by tab id). */
  compare(spec: CompareSpec, sheet?: string): Promise<DocCompare>;
  /** Rows [from, to) of one side of an Excel comparison (lazy loading). */
  compareRows(side: CompareSide, sheet: string, from: number, to: number): Promise<SheetRows>;
  /** Save a copy (Word and reports can also be saved as PDF). A derived file saved in its own format
   * becomes a file of its own (`detached`). */
  saveAs(docId: string, sheet?: string): Promise<{ path: string; detached: boolean } | null>;
  /** Print view (the hidden window exporting a PDF): the document has rendered, or failed to. */
  printReady(error?: string): void;
  removeDoc(docId: string): Promise<void>;
  /** 独立为文件: a derived file becomes a file of its own, with its own conversation. */
  detachDoc(docId: string): Promise<DocMeta>;
  /**
   * Open in the default desktop app (Word, Excel, WPS…). A document bound to its original opens that file
   * (saves there are pulled in); others open a working copy, draft included, whose saves come back as versions.
   */
  openExternal(docId: string): Promise<void>;
  /** Show a bound document's original file in Finder / Explorer. */
  revealOriginal(docId: string): Promise<void>;
  /** Pick the new location of a bound document whose original went missing; null when cancelled. */
  relocate(docId: string): Promise<DocMeta | null>;
  /**
   * 保存: write a bound document's working copy to its original. Fails with a message starting with
   * `[LINK_CONFLICT]` when the original changed since; `force` saves over it anyway (its content is
   * kept in the history first).
   */
  saveToOriginal(docId: string, force?: boolean): Promise<DocMeta>;
  /** 更新副本: the working copy takes the original's current content (unsaved changes stay in the history). */
  pullOriginal(docId: string): Promise<DocMeta>;
  /** An edit made to an original outside was pulled into its (unchanged) working copy on its own. */
  onOriginalPulled(cb: (docId: string) => void): () => void;
  /** The app the document opens in: its name (macOS) and icon as a data URL; null if unknown. */
  clientApp(docId: string): Promise<{ name: string | null; icon: string | null } | null>;
  onExternalImported(cb: (info: ExternalImport) => void): () => void;
  onExternalError(cb: (message: string) => void): () => void;
  /**
   * A document's file was replaced in the workspace without going through its draft (the agent
   * inserting a chart, an undo…): an open preview of it reloads.
   */
  onDocFileChanged(cb: (docId: string) => void): () => void;
  drafts: {
    /**
     * A manual edit in the spreadsheet or document preview (ops of the document's format). Shown at
     * once; written to the file (one history entry per batch) once the user pauses. Returns the change's id.
     * `gen`: the Word preview's `gen` the ops' block ids come from.
     */
    apply(docId: string, label: string, ops: DraftOp[] | WordOp[], gen?: number): Promise<string>;
    /** Back to the content before the latest change (recorded in the history too). */
    undo(docId: string): Promise<DocMeta>;
    /** Take back the last undo. */
    redo(docId: string): Promise<DocMeta>;
    /** Put a history entry's content back as the document's content (a new history entry itself). */
    restoreBackup(docId: string, backupId: string): Promise<DocMeta>;
    summary(): Promise<Record<string, { changes: number }>>;
    onChanged(cb: (docId: string) => void): () => void;
  };
  /** Edit menu undo/redo (the renderer decides between text undo and draft undo). */
  onEditCommand(cb: (cmd: "undo" | "redo") => void): () => void;
  /** App menu commands (⌘S save, ⌘O import, ⌘N new conversation…); each panel handles its own. */
  onMenuCommand(cb: (cmd: MenuCommand) => void): () => void;
  revealWorkspace(): Promise<void>;
  onDocsChanged(cb: () => void): () => void;
  /** Fired by the app menu (⌘, / Ctrl+,; 检查更新… opens the "about" page, 隐私说明 the "privacy" one). */
  onOpenSettings(cb: (page?: SettingsPage) => void): () => void;
  /** Saves the logs, recent crash dumps and app/system info as a zip where the user picks; null if cancelled. */
  exportDiagnostics(): Promise<string | null>;
  revealLogs(): Promise<void>;
  updates: {
    getState(): Promise<UpdateState>;
    /** Check now; resolves with the state once the check is done. */
    check(): Promise<UpdateState>;
    /** Restart and install the downloaded update (macOS: open the download link). */
    install(): Promise<void>;
    onState(cb: (state: UpdateState) => void): () => void;
  };
  getSettings(): Promise<SettingsView>;
  /** Opens the sign-in page of a subscription or the Owlpin account (`id` "owlpin") in the browser; poll signInStatus for the outcome. */
  signIn(id: string): Promise<void>;
  signInStatus(id: string): Promise<SignInState>;
  cancelSignIn(id: string): Promise<void>;
  signOut(id: string): Promise<SettingsView>;
  listModels(id: string, fresh?: boolean): Promise<ModelOption[]>;
  /** Makes the subscription (and model) the one the agent uses from the next message. */
  setActive(id: string, model: string): Promise<SettingsView>;
  /** `id` may be "owlpin" (its `model` is ignored: the account has one model). */
  testSubscription(id: string, model: string): Promise<TestResult>;
  usage(id: string): Promise<UsageView>;
  /** Add or edit an official API; `key` is required when adding, optional (unchanged) when editing. */
  apiSave(input: ApiProfileInput, key?: string): Promise<{ id: string; view: SettingsView }>;
  apiRemove(id: string): Promise<SettingsView>;
  /** The vendor's models: with the key typed in the form, or the saved profile's (`id`). */
  apiModels(query: { provider: string; baseURL: string; key?: string; id?: string }): Promise<ModelOption[]>;
  owlpin: {
    logout(): Promise<SettingsView>;
    /** The credit balance (refreshes the sign-in first when it is about to lapse). */
    balance(): Promise<OwlpinBalance>;
  };
};

export type MenuCommand =
  | "save"
  | "saveAs"
  | "import"
  | "newDoc"
  | "openExternal"
  | "toggleSplit"
  | "toggleMaximize"
  | "newSession"
  | "focusChat"
  | "history"
  | "tour";
