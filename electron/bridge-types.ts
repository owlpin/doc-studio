import type { DocMeta } from "../agent/lib/document-store";
import type { SheetDiff } from "../agent/lib/drafts/engine";
import type { CellStyle, ConditionalFormat, DataValidation, DraftOp } from "../agent/lib/drafts/ops";
import type { Cell } from "../agent/lib/formats/excel/read";
import type { WordDiff } from "../agent/lib/drafts/word-engine";
import type { ExternalImport } from "./external-edit";
import type { FileTree } from "./files-folder";
import type { CompareSheetTab, CompareSide, CompareSpec, ExcelCompare, SheetWindow, WordCompare } from "../agent/lib/compare/service";
import type { SheetAlign } from "../agent/lib/compare/sheet-align";
import type { WordRow } from "../agent/lib/compare/word-align";
import type { Block as WordBlock } from "../agent/lib/formats/word/model";

export type { CompareSheetTab, CompareSide, CompareSpec, ExcelCompare, SheetAlign, SheetWindow, WordCompare, WordRow };
export type DocCompare = WordCompare | ExcelCompare;

export type { Cell, CellStyle, ConditionalFormat, DataValidation, DocMeta, DraftOp, SheetDiff, WordBlock, WordDiff, ExternalImport };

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
  /** App data: document snapshots and their history. */
  workspace: string;
  /** The folder documents live in as real files (null until set). */
  filesFolder: string | null;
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
  /**
   * Dropped files are opened: in this window when in its folder (`imported`), else in the window of
   * their folder (`elsewhere`, by name). Dropped folders open in windows of their own (`folders`).
   */
  importFiles(files: File[]): Promise<{ imported: DocMeta[]; errors: string[]; folders: string[]; elsewhere: string[] }>;
  /** Import the bundled sample files (first-launch guide); the spreadsheet comes first. */
  importSamples(): Promise<DocMeta[]>;
  preview(docId: string, sheet?: string): Promise<DocPreview>;
  /** Rows [from, to) of the sheet's current draft content (lazy loading). */
  rows(docId: string, sheet: string, from: number, to: number): Promise<SheetRows>;
  /** Questions to offer on an empty chat, made from the spreadsheet's columns (empty: use the defaults). */
  suggestions(docId: string, sheet?: string): Promise<string[]>;
  /** Side-by-side comparison: a draft against its base, or two saved versions (Excel: one sheet, by tab id). */
  compare(spec: CompareSpec, sheet?: string): Promise<DocCompare>;
  /** Rows [from, to) of one side of an Excel comparison (lazy loading). */
  compareRows(side: CompareSide, sheet: string, from: number, to: number): Promise<SheetRows>;
  /** Save a copy (Word and reports can also be saved as PDF). */
  saveAs(docId: string, sheet?: string): Promise<string | null>;
  /** Print view (the hidden window exporting a PDF): the document has rendered, or failed to. */
  printReady(error?: string): void;
  removeDoc(docId: string): Promise<void>;
  /**
   * Open in the default desktop app (Word, Excel, WPS…). A document bound to its original opens that file
   * (saves there are pulled in); others open a working copy, draft included, whose saves come back as versions.
   */
  openExternal(docId: string): Promise<void>;
  /** Show a bound document's original file in Finder / Explorer. */
  revealOriginal(docId: string): Promise<void>;
  /** Pick the new location of a bound document whose original went missing; null when cancelled. */
  relocate(docId: string): Promise<DocMeta | null>;
  /** A new empty Word document or Excel workbook named `name` (extension added, made unique). */
  /** A new empty document, written to `dir` (in the file folder; default: the folder's top). */
  createBlank(kind: "word" | "excel", name: string, dir?: string): Promise<DocMeta>;
  /** The app the document opens in: its name (macOS) and icon as a data URL; null if unknown. */
  clientApp(docId: string): Promise<{ name: string | null; icon: string | null } | null>;
  onExternalImported(cb: (info: ExternalImport) => void): () => void;
  onExternalError(cb: (message: string) => void): () => void;
  drafts: {
    /** Back to the content before the latest change (recorded in the history too). */
    undo(docId: string): Promise<DocMeta>;
    /** Take back the last undo. */
    redo(docId: string): Promise<DocMeta>;
    /** `expected`: ids of the pending changes the user was shown; refused if the AI added others meanwhile. */
    accept(docId: string, expected?: string[]): Promise<void>;
    /** Reject a pending entry (or all); for Word, `blockId` rejects only the changes to that block. */
    reject(docId: string, entryId?: string, blockId?: string): Promise<{ dropped: string[] }>;
    /** Put a history entry's content back as the document's content (a new history entry itself). */
    restoreBackup(docId: string, backupId: string): Promise<DocMeta>;
    summary(): Promise<Record<string, { changes: number; pending: number }>>;
    onChanged(cb: (docId: string) => void): () => void;
  };
  /** Edit menu undo/redo (the renderer decides between text undo and draft undo). */
  onEditCommand(cb: (cmd: "undo" | "redo") => void): () => void;
  /** App menu commands (⌘S save, ⌘O import, ⌘N new conversation…); each panel handles its own. */
  onMenuCommand(cb: (cmd: MenuCommand) => void): () => void;
  revealWorkspace(): Promise<void>;
  /**
   * Once after the upgrade: how many app-only documents went to 「从旧版迁移」, how many old imports were
   * bound back to their originals (their copies there trashed), and the copies kept (changed since).
   */
  migrationNotice(): Promise<{ moved: number; rebound: number; kept: string[] } | null>;
  /** The file folder shown in the sidebar. Paths must be inside it. */
  files: {
    tree(): Promise<FileTree>;
    /** The document of a file in the folder (bound to it on first open). */
    open(path: string): Promise<DocMeta>;
    /** Returns the new path; a file keeps its extension. */
    rename(path: string, name: string): Promise<string>;
    move(path: string, destDir: string): Promise<string>;
    mkdir(parentDir: string, name?: string): Promise<string>;
    /** 创建副本: a copy next to it ("名 副本.ext"); returns its path. */
    duplicate(path: string): Promise<string>;
    /** To the system trash; documents of files in it leave the app. */
    trash(path: string): Promise<void>;
    reveal(path: string): Promise<void>;
    /** The folder's contents changed (or another folder was chosen). */
    onChanged(cb: () => void): () => void;
  };
  /** Open the file folder in Finder / Explorer. */
  revealFolder(): Promise<void>;
  /** Show another folder in this window (or switch to the window showing it); null when cancelled. */
  chooseFolder(): Promise<string | null>;
  /** Pick a folder and open it in a window of its own; null when cancelled. */
  openFolder(): Promise<string | null>;
  /** The folders opened so far that still exist, the current one first; and the default folder. */
  recentFolders(): Promise<{ folders: string[]; defaultFolder: string }>;
  /** Take a folder off recentFolders() (it and its files stay). */
  forgetFolder(dir: string): Promise<void>;
  /** This window goes back to the default folder; its folder leaves recentFolders(). */
  closeFolder(): Promise<void>;
  /** Show one of recentFolders() in this window. */
  switchFolder(dir: string): Promise<void>;
  onDocsChanged(cb: () => void): () => void;
  /** Another window sent a document of this window's folder here to be opened. */
  onRevealDoc(cb: (docId: string) => void): () => void;
  /** Fired by the app menu (⌘, / Ctrl+,; 检查更新… opens the "about" page). */
  onOpenSettings(cb: (page?: "about") => void): () => void;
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
