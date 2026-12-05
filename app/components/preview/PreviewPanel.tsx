import { AlertCircle, Columns2, Download, Ellipsis, FileSpreadsheet, History, Loader2, Plus, Redo2, Save, Undo2 } from "lucide-react";
import { DropdownMenu } from "radix-ui";
import { lazy, memo, Suspense, useCallback, useEffect, useMemo, useRef, useState } from "react";
import { Markdown } from "@/components/Markdown";
import { Button } from "@/components/ui/button";
import { Tooltip, TooltipContent, TooltipTrigger } from "@/components/ui/tooltip";
import { bridge, type DocMeta, type DocPreview, type DraftOp, type MenuCommand, type WordBlock, type WordOp } from "@/lib/bridge";
import { applyWordOps } from "../../../agent/lib/drafts/word-engine";
import { renameWordOp, type WordRenames } from "../../../agent/lib/drafts/word-ops";
import { cn } from "@/lib/utils";
import { ClientAppIcon, clientAppLabel, useClientApp } from "@/hooks/useClientApp";
import { isMac, MOD } from "@/lib/keys";
import { docIcon } from "../docs/docIcon";
import { changeSummary, changeTime, HistoryPanel, isMark, type HistorySelection } from "./HistoryPanel";
import { SaveConflictDialog } from "./SaveConflictDialog";
import type { SheetOp, SheetSelection } from "./SheetPreview";
import { EDIT_COMMAND_EVENT, EDITOR_ATTR } from "./wordEditorDom";

const SheetPreview = lazy(() => import("./SheetPreview"));
const DocxPreview = lazy(() => import("./DocxPreview"));
const CompareView = lazy(() => import("./CompareView"));

const LAYOUT_KEY = "doc-studio.diffLayout";
function readSplit(): boolean {
  try {
    return localStorage.getItem(LAYOUT_KEY) === "split";
  } catch {
    return false;
  }
}
function writeSplit(split: boolean) {
  try {
    localStorage.setItem(LAYOUT_KEY, split ? "split" : "inline");
  } catch {
    // per-viewer convenience only
  }
}

const HISTORY_KEY = "doc-studio.historyOpen";
function readHistoryOpen(): boolean {
  try {
    return localStorage.getItem(HISTORY_KEY) === "1";
  } catch {
    return false;
  }
}
function writeHistoryOpen(open: boolean) {
  try {
    localStorage.setItem(HISTORY_KEY, open ? "1" : "0");
  } catch {
    // per-viewer convenience only
  }
}


type ExcelPreview = Extract<DocPreview, { kind: "excel" }>;
export type WordSelection = { from: string; to: string; text: string };
export type PreviewSelection = { docId: string; sheet: string; sel: SheetSelection } | { docId: string; word: WordSelection };

const SAVE_KEY = isMac ? "⌘S" : "Ctrl+S";

/**
 * The original's file name when the copy is kept in another type (an .xls whose edits needed .xlsx):
 * 保存 then writes a new file next to it. Null otherwise.
 */
function convertedOriginal(doc: DocMeta): string | null {
  if (!doc.link) return null;
  const base = doc.link.path.split(/[\\/]/).pop() ?? "";
  return base.toLowerCase().endsWith(`.${doc.ext}`) ? null : base;
}
const SAVE_AS_KEY = isMac ? "⇧⌘S" : "Ctrl+Shift+S";
const OPEN_EXTERNAL_KEY = isMac ? "⇧⌘O" : "Ctrl+Shift+O";
const AI_BUSY = "有 AI 对话正在修改文档，完成后再试";

/** An operation running on a document: an edit (undo/restore/save…). */
type Op = "edit";

/** Right-hand panel: the active document by format. Spreadsheets are edited through a draft. */
function PreviewPanelImpl({
  doc,
  opening = false,
  onSave,
  onOpenExternal,
  openRequest = null,
  onOpenDoc,
  onSelectionChange,
  flash,
  docs = [],
  aiBusy = false,
  hasSelection = false,
  onPinSelection,
  reveal = null,
}: {
  doc: DocMeta | undefined;
  /** A document was selected but isn't in the list yet (just produced by a tool). */
  opening?: boolean;
  onSave: (docId: string, sheet?: string) => void;
  onOpenExternal: (docId: string) => void;
  /** Open this document in the client once it is the one shown (a double-click in the list); `n` counts requests. */
  openRequest?: { id: string; n: number } | null;
  onOpenDoc: (docId: string) => void;
  onSelectionChange: (sel: PreviewSelection | null) => void;
  flash: (msg: string) => void;
  /** All documents (the history entries of this one are among them). */
  docs?: DocMeta[];
  /** An AI conversation is still working (it may write to this document): saving waits for it. */
  aiBusy?: boolean;
  /** The app still holds a selection of this document (cleared by the chat chip's ×). */
  hasSelection?: boolean;
  /** Add the current selection to the conversation. */
  onPinSelection?: () => void;
  /** Go to a selection (a reference in the chat was clicked); `n` makes repeats distinct. */
  reveal?: { at: PreviewSelection; n: number } | null;
}) {
  const [preview, setPreview] = useState<DocPreview | null>(null);
  const [sheet, setSheet] = useState<string | undefined>();
  const [error, setError] = useState<string | null>(null);
  const [loading, setLoading] = useState(false);
  /**
   * Undo/restore/save running, per document: each one's buttons are busy only while it is
   * shown, and finishing one document's operation leaves another's alone.
   */
  const [ops, setOps] = useState<Readonly<Record<string, Op>>>({});
  const beginOp = useCallback((id: string, op: Op) => setOps((cur) => ({ ...cur, [id]: op })), []);
  const endOp = useCallback(
    (id: string) =>
      setOps((cur) => {
        if (!(id in cur)) return cur;
        const next = { ...cur };
        delete next[id];
        return next;
      }),
    [],
  );
  const clientApp = useClientApp(doc);
  const gridBox = useRef<HTMLDivElement>(null);
  const seq = useRef(0);
  /**
   * Manual Word edits not yet in the loaded preview, shown on top of it. `after`: the load count when
   * the edit was saved in the draft; a load started after that includes it.
   */
  const [pendingWord, setPendingWord] = useState<PendingWordEdit[]>([]);
  const pendingKey = useRef(0);
  /** Manual edits go to the draft one after another, in the order they were made. */
  const applyQueue = useRef<Promise<unknown>>(Promise.resolve());
  /** Hands over the text typed in the Word preview's open editor now (set by DocxPreview). */
  const wordCommit = useRef<(() => void) | null>(null);
  /** Manual sheet edits that failed (the grid drops the values it showed for them). */
  const [failedEdits, setFailedEdits] = useState(0);
  /** Hands over what the sheet's cell editor or formula bar holds (see SheetPreview). */
  const sheetCommit = useRef<(() => Promise<void>) | null>(null);

  useEffect(() => setSheet(undefined), [doc?.id]);
  // Runs after the reset above: going to a selection on another sheet (or in a document just opened).
  // eslint-disable-next-line react-hooks/exhaustive-deps
  useEffect(() => {
    if (!reveal || reveal.n === revealDone || !("sheet" in reveal.at) || reveal.at.docId !== doc?.id) return;
    const name = reveal.at.sheet; // "": the sheet shown now
    if (!name) return;
    const sheets = preview?.kind === "excel" && preview.docId === doc?.id ? preview.sheets : undefined;
    const hit = sheets?.find((s) => s.name.toLowerCase() === name.toLowerCase());
    if (sheets && !hit) {
      flash(`没有找到工作表「${name}」`);
      setRevealDone(reveal.n);
      return;
    }
    setSheet(hit?.name ?? name);
  }, [reveal, doc?.id, preview?.kind === "excel" && preview.docId === doc?.id]);
  /** The last selection gone to: not selected again when its sheet or document is shown later. */
  const [revealDone, setRevealDone] = useState<number | null>(null);
  const revealHere = reveal && reveal.n !== revealDone && reveal.at.docId === doc?.id ? reveal : null;
  const onRevealed = useCallback(() => reveal && setRevealDone(reveal.n), [reveal]);

  // Side-by-side: drafts toggle between inline and split; a version comparison is always split.
  const [split, setSplitState] = useState(readSplit);
  const setSplit = useCallback((v: boolean) => {
    setSplitState(v);
    writeSplit(v);
  }, []);
  // Another document's load error isn't this one's.
  useEffect(() => setError(null), [doc?.id]);
  // The history: every change is saved as it is made, keeping the content it replaced. Newest first.
  const history = doc ? docs.filter((d) => d.backupOf === doc.id).sort((a, b) => b.createdAt.localeCompare(a.createdAt)) : [];
  const [historyOpen, setHistoryOpenState] = useState(readHistoryOpen);
  const [historySel, setHistorySel] = useState<HistorySelection | null>(null);
  const setHistoryOpen = useCallback((open: boolean) => {
    setHistoryOpenState(open);
    writeHistoryOpen(open);
    // The comparison belongs to the history: closing it closes the comparison too.
    if (!open) setHistorySel(null);
  }, []);
  useEffect(() => setHistorySel(null), [doc?.id]);
  const selIndex = historySel ? history.findIndex((h) => h.id === historySel.id) : -1;
  /** The entry looked at (gone once pruned or the document changed). */
  const picked = selIndex >= 0 ? history[selIndex]! : null;
  /** A change's "after": the next entry, or the document itself for the latest change. */
  const after = picked && historySel?.mode === "change" && selIndex > 0 ? history[selIndex - 1]! : null;
  const pickedMark = picked ? isMark(picked) : false;

  const docId = doc?.id;
  const load = useCallback(async () => {
    if (!docId || !bridge) {
      setPreview(null);
      return;
    }
    const n = ++seq.current;
    setLoading(true);
    try {
      const p = await bridge.preview(docId, sheet);
      if (n === seq.current) {
        setPreview(p);
        setError(null);
        if (p.kind === "word" && p.notices?.length) flash(`注意：${p.notices.join("；")}（可在「变更记录」中找回原文）`);
        setPendingWord((ps) => (ps.some((x) => x.after !== undefined && x.after < n) ? ps.filter((x) => x.after === undefined || x.after >= n) : ps));
      }
    } catch (e) {
      if (n === seq.current) setError((e as Error).message);
    } finally {
      if (n === seq.current) setLoading(false);
    }
  }, [docId, sheet, flash]);

  useEffect(() => {
    setPreview((p) => (p && p.docId === docId ? p : null));
    void load();
  }, [load, docId]);
  useEffect(() => setPendingWord([]), [docId]);
  // The latest load: an action that finishes after the user switched documents must reload the
  // document now shown, not the one it started on (whose preview would then be thrown away).
  const loadRef = useRef(load);
  loadRef.current = load;
  /** The document shown now, for operations that finish after the user may have switched. */
  const shownId = useRef(docId);
  shownId.current = docId;
  const op = docId ? ops[docId] : undefined;
  const busy = op !== undefined;

  // Agent edits arrive as draft-file changes.
  useEffect(() => bridge?.drafts.onChanged((id) => id === docId && void load()), [docId, load]);
  // Others replace the file itself (a chart inserted, a transform): no draft change comes for those.
  useEffect(() => bridge?.onDocFileChanged((id) => id === docId && void load()), [docId, load]);
  // A save in Word/Excel can replace this version's file in place.
  useEffect(() => bridge?.onExternalImported((e) => e.docId === docId && void load()), [docId, load]);

  const excel = preview?.kind === "excel" && preview.docId === doc?.id ? preview : null;
  const word = preview?.kind === "word" && preview.docId === doc?.id ? preview : null;
  /** The preview of a document edited through a draft. */
  const drafted = excel ?? word;
  const mode = drafted?.draft.mode ?? "clean";
  /**
   * AI changes still being written: what the side-by-side view compares. The user's own edits wait in
   * the draft too (about 1.5 s, see drafts-worker) but are not reviewed, so they never open it.
   */
  const reviewable = Boolean(drafted && mode !== "clean" && drafted.draft.entries.some((e) => e.author === "agent"));
  const sheetName = excel?.sheet;
  useEffect(() => onSelectionChange(null), [doc?.id, sheetName, onSelectionChange]);

  const mutate = useCallback(
    async (fn: () => Promise<unknown>, done?: string) => {
      const id = docId;
      // Text typed in the Word editor or a cell and not handed over yet goes first (beginOp makes the
      // document read-only, after which an edit committed would be dropped).
      wordCommit.current?.();
      await sheetCommit.current?.();
      if (id) beginOp(id, "edit");
      try {
        // Manual edits still on their way go first (undo must take back the latest of them, not race it).
        await applyQueue.current.catch(() => {});
        await fn();
        if (done) flash(done);
      } catch (e) {
        flash((e as Error).message.replace(/^Error invoking remote method '[^']+': (Error: )?/, ""));
      } finally {
        if (id) endOp(id);
        await loadRef.current();
      }
    },
    [flash, docId, beginOp, endOp],
  );

  const onSheetSelection = useCallback(
    (sel: SheetSelection | null) => onSelectionChange(sel && doc && sheetName ? { docId: doc.id, sheet: sheetName, sel } : null),
    [doc, sheetName, onSelectionChange],
  );

  /**
   * A manual edit in the sheet. Not an "operation" (no busy state): edits follow one another while
   * typing. The draft-change notification reloads the preview; an error reloads it too (the grid
   * may show an optimistic value that didn't apply).
   */
  const applyOps = useCallback(
    (ops: DraftOp[], label: string): Promise<boolean> => {
      if (!doc || !bridge) return Promise.resolve(false);
      const id = doc.id;
      // Queued like Word edits: undo, export and the like wait for the edits made before them.
      const run = applyQueue.current.then(async () => {
        try {
          await bridge!.drafts.apply(id, label, ops);
          return true;
        } catch (e) {
          flash((e as Error).message.replace(/^Error invoking remote method '[^']+': (Error: )?/, ""));
          if (shownId.current === id) {
            await loadRef.current();
            // The grid shows the edit already (optimistically), and the revision didn't change: reload its rows.
            setFailedEdits((n) => n + 1);
          }
          return false;
        }
      });
      applyQueue.current = run;
      return run;
    },
    [doc, flash],
  );
  /** A manual edit in the Word preview: shown at once (on top of the loaded content), then saved in the draft. */
  const onWordEdit = useCallback(
    // `gen`: the block ids it was made on (saving earlier edits may renumber them: the worker translates).
    // Several ops (the whole-document editor's) are one change: applied, and undone, together.
    function send(op: WordOp | WordOp[], label: string, gen: number) {
      if (!doc || !bridge) return;
      const id = doc.id;
      const key = ++pendingKey.current;
      const ops = Array.isArray(op) ? op : [op];
      if (!ops.length) return;
      setPendingWord((ps) => [...ps, { ops, key, gen }]);
      const run = applyQueue.current.then(async () => {
        try {
          await bridge!.drafts.apply(id, label, ops, gen);
          const after = seq.current;
          setPendingWord((ps) => ps.map((x) => (x.key === key ? { ...x, after } : x)));
          // The draft-change notification reloads the preview; make sure a load starts after this edit.
          setTimeout(() => seq.current === after && shownId.current === id && void loadRef.current(), 300);
        } catch (e) {
          setPendingWord((ps) => ps.filter((x) => x.key !== key));
          flash((e as Error).message.replace(/^Error invoking remote method '[^']+': (Error: )?/, ""));
          if (shownId.current === id) await loadRef.current();
        }
      });
      applyQueue.current = run;
    },
    [doc, flash],
  );
  const onSheetEdit = useCallback(
    (ops: SheetOp[], label: string) => {
      if (!sheetName) return;
      void applyOps(ops.map((o) => ({ ...o, sheet: sheetName }) as DraftOp), label);
    },
    [sheetName, applyOps],
  );
  /** Why the sheet can't be edited right now (undefined: it can). */
  const readOnlyReason = !doc
    ? ""
    : doc.external
      ? "临时引用的文件只能查看；需要修改请先导入工作区"
      : aiBusy
        ? "AI 正在修改，完成后可以编辑"
        : busy
          ? "正在处理…"
          : undefined;
  const editable = Boolean(excel ?? word) && readOnlyReason === undefined;
  /** The Word content shown: the loaded preview with the manual edits still on their way. */
  const wordBlocks = useMemo(() => (word ? withPending(word.blocks, pendingWord, word.renames) : null), [word, pendingWord]);

  // Not while an AI conversation may be writing: undo would take back a step it builds on.
  const undo = useCallback(() => {
    if (!doc || !bridge) return;
    if (aiBusy) return flash(AI_BUSY);
    void mutate(() => bridge!.drafts.undo(doc.id));
  }, [doc, mutate, aiBusy, flash]);
  const redo = useCallback(() => {
    if (!doc || !bridge) return;
    if (aiBusy) return flash(AI_BUSY);
    void mutate(() => bridge!.drafts.redo(doc.id));
  }, [doc, mutate, aiBusy, flash]);

  // Edit menu / ⌘Z: text fields get native undo; the sheet (or nothing focused) gets draft undo.
  useEffect(
    () =>
      bridge?.onEditCommand((cmd) => {
        const el = document.activeElement as HTMLElement | null;
        const inGrid = Boolean(el && gridBox.current?.contains(el));
        // The chat input keeps its own undo history (ChatPanel handles the command).
        if (el?.hasAttribute("data-chat-input")) return;
        // The Word preview's editor has its own history too.
        const wordEditor = el?.closest(`[${EDITOR_ATTR}]`);
        if (wordEditor) return void wordEditor.dispatchEvent(new CustomEvent(EDIT_COMMAND_EVENT, { detail: cmd }));
        const textual = el && (el.tagName === "INPUT" || el.tagName === "TEXTAREA" || el.isContentEditable);
        // Text fields that sit with the grid (formula bar, find/replace, filter search, sheet rename) undo their own typing.
        if (textual && (!inGrid || el.hasAttribute("data-own-undo"))) return void document.execCommand(cmd);
        if (!drafted) return;
        if (cmd === "undo" && drafted.draft.canUndo) undo();
        else if (cmd === "redo" && drafted.draft.canRedo) redo();
      }),
    [drafted, undo, redo],
  );

  /** Put the file on the computer (Save As dialog). Every change is already saved. */
  function exportDoc() {
    if (!doc) return;
    const { id } = doc;
    const sheet = excel?.sheet;
    // The file must have what was just typed in the Word editor or a cell.
    wordCommit.current?.();
    void (sheetCommit.current?.() ?? Promise.resolve())
      .then(() => applyQueue.current.catch(() => {}))
      .then(() => onSave(id, sheet));
  }

  /** The document whose 保存 found its original changed elsewhere (the conflict dialog is open). */
  const [conflict, setConflict] = useState<string | null>(null);
  useEffect(() => setConflict(null), [doc?.id]);

  /**
   * 保存: write the working copy to the original on the computer. When the original changed elsewhere
   * since, the conflict dialog asks; `force` saves over it (its content kept in the history first).
   * `then` runs once the save went through.
   */
  function saveOriginal(force = false, then?: () => void) {
    if (!doc?.link || !bridge) return;
    if (aiBusy) return flash(AI_BUSY);
    const { id, name } = doc;
    const original = convertedOriginal(doc);
    void mutate(async () => {
      let saved: DocMeta;
      try {
        saved = await bridge!.saveToOriginal(id, force);
      } catch (e) {
        if ((e as Error).message.includes("[LINK_CONFLICT]")) return setConflict(id);
        throw e;
      }
      setConflict(null);
      flash(
        original
          ? `已在原文件旁边保存为「${saved.name}」，原来的「${original}」没有改动`
          : force
            ? `已保存到原文件「${name}」，覆盖前的原文件内容在变更记录里`
            : `已保存到原文件「${name}」`,
      );
      then?.();
    });
  }

  /** Open the original in Word/Excel/WPS; changes not yet saved to it are saved first, once the user agrees. */
  function openInClient() {
    if (!doc) return;
    if (doc.link && !doc.link.missing && doc.link.unsaved) {
      if (aiBusy) return flash(AI_BUSY);
      const id = doc.id;
      if (!window.confirm(`「${doc.name}」还有没保存到原文件的修改。\n\n先保存到原文件，再${clientAppLabel(clientApp)}？`)) return;
      return saveOriginal(false, () => onOpenExternal(id));
    }
    onOpenExternal(doc.id);
  }

  /** 更新副本: the working copy takes the original's current content. `asked`: the user already agreed. */
  function pullOriginal(asked = false) {
    if (!doc?.link || !bridge) return;
    if (aiBusy) return flash(AI_BUSY);
    if (
      !asked &&
      doc.link.unsaved &&
      !window.confirm(`用电脑上的原文件替换「${doc.name}」的副本？\n\n副本里还没保存的修改会被替换，之后仍可在变更记录里找回。`)
    )
      return;
    const id = doc.id;
    void mutate(async () => {
      await bridge!.pullOriginal(id);
      setConflict(null);
    }, "已更新为电脑上的原文件");
  }

  /** Make a history entry's content (`what` names it) the document's content again: a new change itself. */
  function restore(entryId: string, what: string) {
    if (!doc || !bridge) return;
    if (aiBusy) return flash(AI_BUSY);
    if (!window.confirm(`把「${doc.name}」恢复为${what}的内容？\n\n这次恢复也会记入变更记录，之后仍可撤销。`)) return;
    const id = doc.id;
    void mutate(async () => {
      await bridge!.drafts.restoreBackup(id, entryId);
      // A comparison opened on another document meanwhile stays.
      if (shownId.current === id) setHistorySel(null);
    }, `已恢复为${what}的内容`);
  }

  // The menu's shortcuts (⌘S, ⇧⌘S…). The handler reads the latest render through a ref so the
  // listener subscribes once.
  const shortcuts = useRef<{ menu: (cmd: MenuCommand) => void }>({ menu: () => {} });
  shortcuts.current = {
    menu: (cmd) => {
      if (!doc) return;
      if (cmd === "save") {
        // A document not bound to a file on the computer is saved with Save As.
        if (doc.link && !doc.link.missing) saveOriginal();
        else exportDoc();
      } else if (cmd === "saveAs") {
        exportDoc();
      } else if (cmd === "openExternal") {
        openInClient();
      } else if (cmd === "toggleSplit") {
        // A history comparison is always side by side.
        if (picked) return;
        if (reviewable) setSplit(!split);
        else flash("没有修改可以对比");
      }
    },
  };
  useEffect(
    () =>
      bridge?.onMenuCommand((cmd) => shortcuts.current.menu(cmd)),
    [],
  );
  // A request may come before the document is shown (just selected): handle it once it is.
  const openHandled = useRef(0);
  useEffect(() => {
    if (!openRequest || openRequest.n === openHandled.current || doc?.id !== openRequest.id) return;
    openHandled.current = openRequest.n;
    shortcuts.current.menu("openExternal");
  }, [openRequest, doc?.id]);
  if (!doc) {
    return (
      <div className="flex flex-1 flex-col">
        {/* No title row here: keep the window top draggable on macOS anyway. */}
        <div className={cn("h-13 shrink-0", isMac && "[-webkit-app-region:drag]")} />
        <div className="flex flex-1 flex-col items-center justify-center gap-2 pb-13 text-sm text-muted-foreground">
          {opening ? <Loader2 className="size-6 animate-spin opacity-60" /> : <FileSpreadsheet className="size-8 opacity-40" />}
          {opening ? "正在打开…" : "在左侧选择或导入一个文档，或在对话里让 AI 新写一个"}
        </div>
      </div>
    );
  }

  const { Icon } = docIcon(doc.format);

  return (
    <div className="flex min-h-0 flex-1 flex-col">
      <div className={cn("flex h-13 shrink-0 items-center gap-1.5 border-b px-3", isMac && "[-webkit-app-region:drag]")}>
        <Icon className="size-4 shrink-0 text-muted-foreground" />
        <span className="min-w-0 truncate text-sm font-medium" title={doc.name}>
          {doc.name}
        </span>
        {(loading || busy) && <Loader2 className="size-3.5 shrink-0 animate-spin text-muted-foreground" />}
        <div data-tour="preview-toolbar" className="ml-auto flex shrink-0 items-center gap-1 [-webkit-app-region:no-drag]">
          {drafted && (
            <>
              <IconButton label={aiBusy ? AI_BUSY : `撤销（${MOD}Z）`} disabled={!drafted.draft.canUndo || busy || aiBusy} onClick={undo}>
                <Undo2 />
              </IconButton>
              <IconButton label={aiBusy ? AI_BUSY : `重做（${isMac ? "⇧⌘Z" : "Ctrl+Y"}）`} disabled={!drafted.draft.canRedo || busy || aiBusy} onClick={redo}>
                <Redo2 />
              </IconButton>
            </>
          )}
          {reviewable && !picked && (
            <IconButton label={`${split ? "切换为内联视图" : "左右并排对比修改"}（${MOD}\\）`} onClick={() => setSplit(!split)}>
              <Columns2 className={cn(split && "text-primary")} />
            </IconButton>
          )}
          {(doc.format === "word" || doc.format === "excel") && (
            <IconButton label={historyOpen ? "关闭变更记录" : "变更记录：每次修改都会记下来，可以逐条对比、撤销或恢复"} onClick={() => setHistoryOpen(!historyOpen)}>
              <History className={cn(historyOpen && "text-primary")} />
            </IconButton>
          )}
          <IconButton
            label={
              doc.link
                ? `${clientAppLabel(clientApp)}（${OPEN_EXTERNAL_KEY}）· 打开电脑上的原文件，在其中保存后同步到这里${doc.link.unsaved ? "（请先保存这里的修改）" : ""}`
                : `${clientAppLabel(clientApp)}（${OPEN_EXTERNAL_KEY}）· 在其中保存后自动导入，记入变更记录`
            }
            onClick={openInClient}
          >
            <ClientAppIcon app={clientApp} />
          </IconButton>
          {/* 保存 writes back to the file on the computer. A file only in the app (a derived one) is saved
              automatically and has just 另存为; a linked file keeps 另存为 in the ⋯ menu. */}
          {doc.link ? (
            <>
              <Tooltip>
                <TooltipTrigger asChild>
                  <span>
                    <Button
                      size="xs"
                      className="ml-1"
                      disabled={!doc.link.unsaved || doc.link.missing || busy || aiBusy}
                      onClick={() => saveOriginal()}
                    >
                      <Save /> 保存
                    </Button>
                  </span>
                </TooltipTrigger>
                <TooltipContent>
                  {doc.link.missing
                    ? "找不到电脑上的原文件，请先重新定位"
                    : !doc.link.unsaved
                      ? "已和电脑上的原文件一致"
                      : aiBusy
                        ? AI_BUSY
                        : convertedOriginal(doc)
                          ? `「${convertedOriginal(doc)}」存不下这些修改：保存为原文件旁边的「${doc.name}」，原文件不动（${SAVE_KEY}）`
                          : `把修改写入电脑上的原文件（${SAVE_KEY}）`}
                </TooltipContent>
              </Tooltip>
              <DropdownMenu.Root>
                <Tooltip>
                  <TooltipTrigger asChild>
                    <DropdownMenu.Trigger asChild>
                      <Button variant="ghost" size="icon-sm" aria-label="更多">
                        <Ellipsis />
                      </Button>
                    </DropdownMenu.Trigger>
                  </TooltipTrigger>
                  <TooltipContent>更多</TooltipContent>
                </Tooltip>
                <DropdownMenu.Portal>
                  <DropdownMenu.Content align="end" sideOffset={4} className="z-50 min-w-40 rounded-md border bg-popover p-1 text-sm text-popover-foreground shadow-md">
                    <DropdownMenu.Item
                      onSelect={exportDoc}
                      className="flex cursor-default items-center gap-2 rounded-sm px-2 py-1.5 outline-none select-none data-[disabled]:opacity-50 data-[highlighted]:bg-accent [&_svg]:size-4 [&_svg]:text-muted-foreground"
                    >
                      <Download />
                      <span className="flex-1">另存为…</span>
                      <span className="text-xs text-muted-foreground">{SAVE_AS_KEY}</span>
                    </DropdownMenu.Item>
                  </DropdownMenu.Content>
                </DropdownMenu.Portal>
              </DropdownMenu.Root>
            </>
          ) : (
            <Tooltip>
              <TooltipTrigger asChild>
                <span>
                  <Button variant="outline" size="xs" className="ml-1" onClick={exportDoc}>
                    <Download /> 另存为
                  </Button>
                </span>
              </TooltipTrigger>
              <TooltipContent>{`修改已自动保存在应用里；把文件存到电脑上…（${SAVE_AS_KEY}）`}</TooltipContent>
            </Tooltip>
          )}
        </div>
      </div>

      <div className="flex min-h-0 flex-1">
        <div className="flex min-w-0 flex-1 flex-col">
          {doc.link?.outsideChanged && !doc.link.missing && (
            <div className="flex shrink-0 items-center gap-2 border-b bg-amber-500/10 px-3 py-1.5">
              <AlertCircle className="size-3.5 shrink-0 text-amber-600" />
              <span className="min-w-0 flex-1 text-xs">
                电脑上的原文件在别处被修改过，和这里的副本不一致{doc.link.unsaved ? "；副本里还有没保存的修改" : ""}。
              </span>
              <Button variant="outline" size="xs" disabled={busy || aiBusy} onClick={() => pullOriginal()} title={aiBusy ? AI_BUSY : "用原文件的内容替换副本（副本的修改留在变更记录里）"}>
                更新副本
              </Button>
              {doc.link.unsaved && (
                <Button variant="ghost" size="xs" disabled={busy || aiBusy} onClick={() => saveOriginal()} title={aiBusy ? AI_BUSY : "把副本写入原文件"}>
                  保存到原文件…
                </Button>
              )}
            </div>
          )}
          <SaveConflictDialog
            name={doc.name}
            converted={convertedOriginal(doc)}
            open={conflict === doc.id}
            busy={busy}
            onPull={() => pullOriginal(true)}
            onOverwrite={() => saveOriginal(true)}
            onSaveAs={() => {
              setConflict(null);
              exportDoc();
            }}
            onClose={() => setConflict(null)}
          />

          {picked && (
            <div className="flex shrink-0 items-center gap-2 border-b bg-amber-500/10 px-3 py-1.5">
              <span className="min-w-0 flex-1 truncate text-xs text-muted-foreground" title={changeSummary(picked)}>
                {changeTime(picked)} · <span className="font-medium text-foreground">{changeSummary(picked)}</span>
              </span>
              <Button variant="ghost" size="xs" onClick={() => onSave(picked.id)} title={pickedMark ? "把标记时的内容存到电脑上" : "把这次修改之前的内容存到电脑上"}>
                另存为…
              </Button>
              {pickedMark ? (
                <Button
                  variant="outline"
                  size="xs"
                  disabled={busy || aiBusy}
                  onClick={() => restore(picked.id, `标记「${changeSummary(picked)}」时`)}
                  title={aiBusy ? AI_BUSY : "用标记时的内容替换当前内容（这次恢复也会记入变更记录）"}
                >
                  恢复到这个标记
                </Button>
              ) : (
                <Button
                  variant="outline"
                  size="xs"
                  disabled={busy || aiBusy}
                  onClick={() => restore(picked.id, `${changeTime(picked)}「${changeSummary(picked)}」之前`)}
                  title={aiBusy ? AI_BUSY : "用这次修改之前的内容替换当前内容（这次恢复也会记入变更记录）"}
                >
                  恢复到修改前
                </Button>
              )}
              {after && !pickedMark && (
                <Button
                  size="xs"
                  disabled={busy || aiBusy}
                  onClick={() => restore(after.id, `${changeTime(picked)}「${changeSummary(picked)}」之后`)}
                  title={aiBusy ? AI_BUSY : "用这次修改之后的内容替换当前内容（这次恢复也会记入变更记录）"}
                >
                  恢复到修改后
                </Button>
              )}
            </div>
          )}

          {picked && historySel ? (
            <Suspense fallback={null}>
              <CompareView
                key={`${picked.id}:${historySel.mode}`}
                spec={{ kind: "versions", leftId: picked.id, rightId: after?.id ?? doc.id }}
                labels={
                  pickedMark
                    ? [`标记「${changeSummary(picked)}」`, "当前内容"]
                    : historySel.mode === "current"
                      ? [`${changeTime(picked)} 修改前`, "当前内容"]
                      : ["修改前", after ? "修改后" : "修改后（当前内容）"]
                }
                onClose={() => setHistorySel(null)}
              />
            </Suspense>
          ) : split && reviewable && !error ? (
            <Suspense fallback={null}>
              <CompareView
                spec={{ kind: "draft", docId: doc.id }}
                labels={["已保存的文件", "含正在写入的修改"]}
                onInline={() => setSplit(false)}
              />
            </Suspense>
          ) : error ? (
            <div className="m-4 flex items-start gap-2 rounded-md border border-destructive/40 p-3 text-sm text-destructive">
              <AlertCircle className="mt-0.5 size-4 shrink-0" /> {error}
            </div>
          ) : preview?.kind === "report" && preview.docId === doc.id ? (
            <div className="min-h-0 flex-1 overflow-y-auto px-6 py-5">
              <Markdown text={preview.markdown} />
            </div>
          ) : preview?.kind === "word" && preview.docId === doc.id ? (
            <Suspense fallback={null}>
              <DocxPreview
                blocks={wordBlocks!}
                images={word!.images}
                editable={editable}
                readOnlyReason={readOnlyReason}
                onEdit={onWordEdit}
                gen={word!.gen}
                renames={word!.renames}
                commitRef={wordCommit}
                onNotice={flash}
                onHistory={(cmd) => {
                  if (cmd === "undo" && drafted?.draft.canUndo) undo();
                  else if (cmd === "redo" && drafted?.draft.canRedo) redo();
                }}
                onSelect={(sel) => onSelectionChange(sel ? { docId: doc.id, word: sel } : null)}
                onPin={hasSelection ? onPinSelection : undefined}
                reveal={revealHere && "word" in revealHere.at ? { ...revealHere.at.word, n: revealHere.n } : null}
                onRevealed={onRevealed}
              />
            </Suspense>
          ) : excel ? (
            <>
              <div ref={gridBox} className="relative min-h-0 flex-1">
                <Suspense fallback={null}>
                  <SheetPreview
                    key={`${excel.docId}:${excel.sheet}`}
                    commitRef={sheetCommit}
                    failedEdits={failedEdits}
                    docId={excel.docId}
                    sheet={excel.sheet}
                    rev={excel.rev}
                    initialRows={excel.rows}
                    initialFormulas={excel.formulas}
                    initialStyles={excel.styles}
                    rowCount={excel.rowCount}
                    freeze={excel.freeze}
                    colWidths={excel.colWidths}
                    hiddenRows={excel.hiddenRows}
                    hiddenCols={excel.hiddenCols}
                    filter={excel.filter}
                    rowHeights={excel.rowHeights}
                    merges={excel.merges}
                    conditional={excel.conditional}
                    validations={excel.validations}
                    colCount={excel.colCount}
                    diff={excel.diff}
                    editable={editable}
                    readOnlyReason={readOnlyReason}
                    csv={doc.ext === "csv"}
                    onEdit={onSheetEdit}
                    onSelectionChange={onSheetSelection}
                    selected={hasSelection}
                    onPin={onPinSelection}
                    reveal={revealHere && "sheet" in revealHere.at && (revealHere.at.sheet === "" || revealHere.at.sheet.toLowerCase() === excel.sheet.toLowerCase()) ? { sel: revealHere.at.sel, n: revealHere.n } : null}
                    onRevealed={onRevealed}
                  />
                </Suspense>
              </div>
              <SheetTabs
                sheets={excel.sheets}
                active={excel.sheet}
                editable={editable}
                onSelect={setSheet}
                onOp={(op, label, next) => {
                  // Only once the operation went through: a refused rename or copy leaves the view where it is.
                  // …and only if the same document is still shown (switching files meanwhile resets the sheet).
                  const id = doc.id;
                  void applyOps([op], label).then((ok) => ok && next !== undefined && shownId.current === id && setSheet(next));
                }}
              />
            </>
          ) : null}
        </div>
        {historyOpen && (doc.format === "word" || doc.format === "excel") && (
          <HistoryPanel
            entries={history}
            selected={picked ? historySel : null}
            onSelect={setHistorySel}
            onClose={() => setHistoryOpen(false)}
          />
        )}
      </div>
    </div>
  );
}

type SheetInfo = ExcelPreview["sheets"][number];

type SheetMenu = { x: number; y: number; name: string };

/** Bottom sheet tabs: switch; when editable also add, rename (double-click), duplicate, move and delete. */
function SheetTabs({
  sheets,
  active,
  editable,
  onSelect,
  onOp,
}: {
  sheets: SheetInfo[];
  active: string;
  editable: boolean;
  onSelect: (name: string) => void;
  /** `next`: the sheet to show once the op applied (a new, renamed or neighbouring one). */
  onOp: (op: DraftOp, label: string, next?: string) => void;
}) {
  const [renaming, setRenaming] = useState<string | null>(null);
  const [menu, setMenu] = useState<SheetMenu | null>(null);
  useEffect(() => {
    if (!menu) return;
    const close = () => setMenu(null);
    window.addEventListener("pointerdown", close);
    window.addEventListener("blur", close);
    return () => {
      window.removeEventListener("pointerdown", close);
      window.removeEventListener("blur", close);
    };
  }, [menu]);
  // Editing turned off (the AI started): drop a rename or menu in progress.
  useEffect(() => {
    if (editable) return;
    setRenaming(null);
    setMenu(null);
  }, [editable]);

  const freeName = (base: string) => {
    const taken = new Set(sheets.map((s) => s.name.toLowerCase()));
    for (let i = 1; ; i++) {
      const n = i === 1 && base !== "工作表" ? base : `${base}${i}`;
      if (!taken.has(n.toLowerCase())) return n;
    }
  };
  // Enter and the blur that follows when the input unmounts would both rename: handle it once.
  const renamingRef = useRef<string | null>(null);
  renamingRef.current = renaming;
  const rename = (from: string, to: string) => {
    if (renamingRef.current !== from) return;
    renamingRef.current = null;
    setRenaming(null);
    const name = to.trim();
    if (name && name !== from) onOp({ kind: "renameSheet", sheet: from, name }, `重命名工作表「${from}」为「${name}」`, from === active ? name : undefined);
  };
  const run = (action: string, name: string) => {
    setMenu(null);
    const i = sheets.findIndex((s) => s.name === name);
    if (action === "rename") setRenaming(name);
    else if (action === "duplicate") {
      const copy = freeName(`${name} 副本`);
      onOp({ kind: "duplicateSheet", sheet: name, name: copy }, `复制工作表「${name}」`, copy);
    } else if (action === "left" && i > 0) onOp({ kind: "moveSheet", sheet: name, to: i - 1 }, `移动工作表「${name}」`);
    else if (action === "right" && i < sheets.length - 1) onOp({ kind: "moveSheet", sheet: name, to: i + 1 }, `移动工作表「${name}」`);
    else if (action === "delete") {
      if (sheets.length <= 1) return void window.alert("至少要保留一个工作表");
      if (window.confirm(`删除工作表「${name}」？之后可以撤销。`))
        onOp({ kind: "deleteSheet", sheet: name }, `删除工作表「${name}」`, name === active ? sheets[i === 0 ? 1 : i - 1]?.name : undefined);
    }
  };

  return (
    <div className="flex shrink-0 items-center gap-0.5 overflow-x-auto border-t bg-muted/30 px-2 py-1">
      {sheets.map((s) =>
        renaming === s.name ? (
          <input
            key={s.name}
            autoFocus
            data-own-undo
            defaultValue={s.name}
            maxLength={31}
            className="w-28 shrink-0 rounded border bg-background px-2 py-0.5 text-xs outline-none"
            onFocus={(e) => e.target.select()}
            onBlur={(e) => rename(s.name, e.target.value)}
            onKeyDown={(e) => {
              if (e.key === "Enter" && !e.nativeEvent.isComposing) rename(s.name, (e.target as HTMLInputElement).value);
              else if (e.key === "Escape") setRenaming(null);
            }}
          />
        ) : (
          <button
            key={s.name}
            type="button"
            onClick={() => onSelect(s.name)}
            onDoubleClick={() => editable && setRenaming(s.name)}
            onContextMenu={(e) => {
              if (!editable) return;
              e.preventDefault();
              setMenu({ x: e.clientX, y: e.clientY, name: s.name });
            }}
            className={cn(
              "shrink-0 rounded px-2.5 py-1 text-xs text-muted-foreground hover:bg-accent",
              s.name === active && "bg-background font-medium text-foreground shadow-xs",
              s.hidden && "italic opacity-60",
            )}
            title={`${s.rowCount} 行 × ${s.colCount} 列${editable ? "（双击重命名，右键更多操作）" : ""}`}
          >
            {s.name}
          </button>
        ),
      )}
      {editable && (
        <button
          type="button"
          aria-label="新建工作表"
          title="新建工作表"
          className="ml-0.5 flex size-6 shrink-0 items-center justify-center rounded text-muted-foreground hover:bg-accent"
          onClick={() => {
            const name = freeName("工作表");
            onOp({ kind: "addSheet", sheet: name }, `新建工作表「${name}」`, name);
          }}
        >
          <Plus className="size-3.5" />
        </button>
      )}
      {menu && (
        <div
          className="fixed z-50 min-w-32 rounded-md border bg-popover p-1 text-sm text-popover-foreground shadow-md"
          style={{ left: Math.min(menu.x, window.innerWidth - 150), top: Math.max(8, menu.y - 190) }}
          onPointerDown={(e) => e.stopPropagation()}
        >
          {[
            ["rename", "重命名"],
            ["duplicate", "复制"],
            ["left", "左移"],
            ["right", "右移"],
            ["delete", "删除"],
          ].map(([k, label]) => (
            <button
              key={k}
              type="button"
              className={cn("flex w-full rounded-sm px-2 py-1.5 text-left hover:bg-accent", k === "delete" && "text-destructive")}
              onClick={() => run(k!, menu.name)}
            >
              {label}
            </button>
          ))}
        </div>
      )}
    </div>
  );
}

function IconButton({ label, disabled, onClick, children }: { label: string; disabled?: boolean; onClick: () => void; children: React.ReactNode }) {
  return (
    <Tooltip>
      <TooltipTrigger asChild>
        {/* span keeps the tooltip working on a disabled button */}
        <span>
          <Button variant="ghost" size="icon-sm" disabled={disabled} onClick={onClick} aria-label={label}>
            {children}
          </Button>
        </span>
      </TooltipTrigger>
      <TooltipContent>{label}</TooltipContent>
    </Tooltip>
  );
}

/** Memoized: App re-renders on every streamed token; this only needs to when its props change. */
export const PreviewPanel = memo(PreviewPanelImpl);

/**
 * `blocks` with manual edits applied that the loaded preview may not have yet. Only edits that can be
 * applied twice without harm are shown early: an edit or insert whose new blocks are already there
 * is skipped, rewriting text or styling again changes nothing. Deletions wait for the reload.
 */
type PendingWordEdit = { ops: WordOp[]; key: number; gen: number; after?: number };

/**
 * Deletions are shown early too (the whole-document editor has already removed the block; showing
 * it again until the reload would make the text jump), but only until the draft has them: once
 * saved, the deleted id may be another block's.
 */
const SHOWN_EARLY = new Set<WordOp["kind"]>(["edit", "insert", "style", "addRows", "delete"]);

function withPending(blocks: WordBlock[], pending: PendingWordEdit[], renames: WordRenames[]): WordBlock[] {
  if (!pending.some((p) => p.ops.some((op) => SHOWN_EARLY.has(op.kind)))) return blocks;
  const state = [...blocks];
  for (const p of pending) {
    const since = renames.slice(p.gen);
    for (const raw of p.ops) {
      if (!SHOWN_EARLY.has(raw.kind)) continue;
      // A merge or deletion already in the draft may be in the save since: the id it removed may now
      // be the next block's, which it would remove again. Wait for the reload.
      if (((raw.kind === "edit" && raw.merge?.length) || raw.kind === "delete") && p.after !== undefined && since.length) continue;
      // Made on the ids before a save renumbered the blocks: translate (or wait for the reload).
      const op = renameWordOp(raw, since);
      if (!op) continue;
      // Its new blocks are there already (or were, renamed by a save since): don't add them twice.
      if ("prefix" in op && (hasPrefix(state, op.prefix) || renamedFrom(since, op.prefix))) continue;
      try {
        applyWordOps(state, [op]);
      } catch {
        // Already applied (a merged or deleted paragraph is gone) or no longer applicable: the reload shows the outcome.
      }
    }
  }
  return state;
}

/** Whether a save renamed blocks with ids starting with `prefix` (so they were saved). */
function renamedFrom(renames: WordRenames[], prefix: string): boolean {
  return renames.some((m) => !!m && Object.keys(m).some((id) => id.startsWith(prefix)));
}

function hasPrefix(blocks: WordBlock[], prefix: string): boolean {
  return blocks.some(
    (b) =>
      b.id.startsWith(prefix) ||
      (b.type === "table" && b.rows.some((r) => r.cells.some((c) => c.paras.some((p) => p.id.startsWith(prefix) || p.id.includes(`.${prefix}`))))),
  );
}
