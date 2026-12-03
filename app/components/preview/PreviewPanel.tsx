import { AlertCircle, Check, Columns2, Download, Ellipsis, FileSpreadsheet, History, Loader2, Redo2, Save, Sparkles, Undo2, X } from "lucide-react";
import { DropdownMenu } from "radix-ui";
import { lazy, memo, Suspense, useCallback, useEffect, useRef, useState } from "react";
import { Markdown } from "@/components/Markdown";
import { Button } from "@/components/ui/button";
import { Tooltip, TooltipContent, TooltipTrigger } from "@/components/ui/tooltip";
import { bridge, type DocMeta, type DocPreview, type MenuCommand } from "@/lib/bridge";
import { cn } from "@/lib/utils";
import { ClientAppIcon, clientAppLabel, useClientApp } from "@/hooks/useClientApp";
import { BACKSPACE_KEY, ENTER_KEY, isMac, MOD, modOnly, openLayer, typingText } from "@/lib/keys";
import { docIcon } from "../docs/docIcon";
import { changeSummary, changeTime, HistoryPanel, isMark, type HistorySelection } from "./HistoryPanel";
import { SaveConflictDialog } from "./SaveConflictDialog";
import type { SheetSelection } from "./SheetPreview";

const SheetPreview = lazy(() => import("./SheetPreview"));
const WordReview = lazy(() => import("./WordReview"));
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

/** Ask the panel to compare `docId` with `leftId` (from the document list); `n` makes repeats distinct. */
export type CompareRequest = { docId: string; leftId: string; n: number };

type ExcelPreview = Extract<DocPreview, { kind: "excel" }>;
type WordPreview = Extract<DocPreview, { kind: "word" }>;
export type WordSelection = { from: string; to: string; text: string };
export type PreviewSelection = { docId: string; sheet: string; sel: SheetSelection } | { docId: string; word: WordSelection };

const SAVE_KEY = isMac ? "⌘S" : "Ctrl+S";
const SAVE_AS_KEY = isMac ? "⇧⌘S" : "Ctrl+Shift+S";
const OPEN_EXTERNAL_KEY = isMac ? "⇧⌘O" : "Ctrl+Shift+O";
const AI_BUSY = "有 AI 对话正在修改文档，完成后再试";

/** An operation running on a document: an edit (accept/reject/undo/restore…). */
type Op = "edit";

/** Right-hand panel: the active document by format. Spreadsheets are edited through a draft. */
function PreviewPanelImpl({
  doc,
  opening = false,
  onSave,
  onOpenExternal,
  onOpenDoc,
  onSelectionChange,
  flash,
  docs = [],
  compareRequest = null,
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
  onOpenDoc: (docId: string) => void;
  onSelectionChange: (sel: PreviewSelection | null) => void;
  flash: (msg: string) => void;
  /** All documents (to offer versions to compare with). */
  docs?: DocMeta[];
  compareRequest?: CompareRequest | null;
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
   * Accept/reject/undo/save running, per document: each one's buttons are busy only while it is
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
  const [versusId, setVersusId] = useState<string | null>(null);
  useEffect(() => setVersusId(null), [doc?.id]);
  // Another document's load error isn't this one's.
  useEffect(() => setError(null), [doc?.id]);
  // Runs after the reset above when a request selects the document at the same time.
  // eslint-disable-next-line react-hooks/exhaustive-deps
  useEffect(() => {
    if (compareRequest && compareRequest.docId === doc?.id) setVersusId(compareRequest.leftId);
  }, [compareRequest]);
  const versus = versusId ? docs.find((d) => d.id === versusId) : undefined;
  // The history: every change is saved as it is made, keeping the content it replaced. Newest first.
  const history = doc ? docs.filter((d) => d.backupOf === doc.id).sort((a, b) => b.createdAt.localeCompare(a.createdAt)) : [];
  const [historyOpen, setHistoryOpenState] = useState(readHistoryOpen);
  const setHistoryOpen = useCallback((open: boolean) => {
    setHistoryOpenState(open);
    writeHistoryOpen(open);
  }, []);
  const [historySel, setHistorySel] = useState<HistorySelection | null>(null);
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
      }
    } catch (e) {
      if (n === seq.current) setError((e as Error).message);
    } finally {
      if (n === seq.current) setLoading(false);
    }
  }, [docId, sheet]);

  useEffect(() => {
    setPreview((p) => (p && p.docId === docId ? p : null));
    void load();
  }, [load, docId]);
  // The latest load: an action that finishes after the user switched documents must reload the
  // document now shown, not the one it started on (whose preview would then be thrown away).
  const loadRef = useRef(load);
  loadRef.current = load;
  /** The document shown now, for operations that finish after the user may have switched. */
  const shownId = useRef(docId);
  shownId.current = docId;
  const op = docId ? ops[docId] : undefined;
  const busy = op !== undefined;

  // Agent edits and accept/reject from elsewhere arrive as draft-file changes.
  useEffect(() => bridge?.drafts.onChanged((id) => id === docId && void load()), [docId, load]);
  // A save in Word/Excel can replace this version's file in place.
  useEffect(() => bridge?.onExternalImported((e) => e.docId === docId && void load()), [docId, load]);

  const excel = preview?.kind === "excel" && preview.docId === doc?.id ? preview : null;
  const word = preview?.kind === "word" && preview.docId === doc?.id ? preview : null;
  /** The preview of a document edited through a draft. */
  const drafted = excel ?? word;
  const mode = drafted?.draft.mode ?? "clean";
  const sheetName = excel?.sheet;
  useEffect(() => onSelectionChange(null), [doc?.id, sheetName, onSelectionChange]);

  const mutate = useCallback(
    async (fn: () => Promise<unknown>, done?: string) => {
      const id = docId;
      if (id) beginOp(id, "edit");
      try {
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

  const rejectChange = useCallback(
    (entryId?: string, blockId?: string) =>
      doc &&
      bridge &&
      void mutate(async () => {
        const { dropped } = await bridge!.drafts.reject(doc.id, entryId, blockId);
        if (dropped.length) flash(`以下修改依赖被拒绝的内容，已一并移除：${dropped.join("、")}`);
      }),
    [doc, mutate, flash],
  );

  const undo = useCallback(() => doc && bridge && void mutate(() => bridge!.drafts.undo(doc.id)), [doc, mutate]);
  const redo = useCallback(() => doc && bridge && void mutate(() => bridge!.drafts.redo(doc.id)), [doc, mutate]);

  // Edit menu / ⌘Z: text fields get native undo; the sheet (or nothing focused) gets draft undo.
  useEffect(
    () =>
      bridge?.onEditCommand((cmd) => {
        const el = document.activeElement as HTMLElement | null;
        const inGrid = Boolean(el && gridBox.current?.contains(el));
        // The chat input keeps its own undo history (ChatPanel handles the command).
        if (el?.hasAttribute("data-chat-input")) return;
        const textual = el && (el.tagName === "INPUT" || el.tagName === "TEXTAREA" || el.isContentEditable);
        if (textual && !inGrid) return void document.execCommand(cmd);
        if (!drafted) return;
        if (cmd === "undo" && drafted.draft.canUndo) undo();
        else if (cmd === "redo" && drafted.draft.canRedo) redo();
      }),
    [drafted, undo, redo],
  );

  /** Put the file on the computer (Save As dialog). Every change is already saved. */
  function exportDoc() {
    if (!doc) return;
    if (mode === "review") return flash("先接受或拒绝 AI 提议的修改，再另存为");
    onSave(doc.id, excel?.sheet);
  }

  /** The document whose 保存 found its original changed elsewhere (the conflict dialog is open). */
  const [conflict, setConflict] = useState<string | null>(null);
  useEffect(() => setConflict(null), [doc?.id]);

  /**
   * 保存: write the working copy to the original on the computer. When the original changed elsewhere
   * since, the conflict dialog asks; `force` saves over it (its content kept in the history first).
   */
  function saveOriginal(force = false) {
    if (!doc?.link || !bridge) return;
    if (mode === "review") return flash("先接受或拒绝 AI 提议的修改，再保存");
    if (aiBusy) return flash(AI_BUSY);
    const { id, name } = doc;
    void mutate(async () => {
      try {
        await bridge!.saveToOriginal(id, force);
      } catch (e) {
        if ((e as Error).message.includes("[LINK_CONFLICT]")) return setConflict(id);
        throw e;
      }
      setConflict(null);
      flash(force ? `已保存到原文件「${name}」，覆盖前的原文件内容在变更记录里` : `已保存到原文件「${name}」`);
    });
  }

  /** 更新副本: the working copy takes the original's current content. `asked`: the user already agreed. */
  function pullOriginal(asked = false) {
    if (!doc?.link || !bridge) return;
    if (mode === "review") return flash("先接受或拒绝 AI 提议的修改，再更新副本");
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

  const pending = drafted?.draft.entries.filter((e) => e.status === "pending") ?? [];
  // Only what the user sees: a proposal the AI added meanwhile makes the backend refuse (shown as a notice).
  const accept = () => {
    if (!doc || !bridge) return;
    const seen = pending.map((e) => e.id);
    void mutate(() => bridge!.drafts.accept(doc.id, seen), "已接受修改");
  };

  /** Make a history entry's content (`what` names it) the document's content again: a new change itself. */
  function restore(entryId: string, what: string) {
    if (!doc || !bridge) return;
    if (aiBusy) return flash(AI_BUSY);
    if (mode === "review") return flash("先接受或拒绝 AI 提议的修改，再恢复");
    if (!window.confirm(`把「${doc.name}」恢复为${what}的内容？\n\n这次恢复也会记入变更记录，之后仍可撤销。`)) return;
    const id = doc.id;
    void mutate(async () => {
      await bridge!.drafts.restoreBackup(id, entryId);
      // A comparison opened on another document meanwhile stays.
      if (shownId.current === id) setHistorySel(null);
    }, `已恢复为${what}的内容`);
  }

  // Shortcuts: the menu's ⌘S / ⇧⌘S, and ⌘↩ / ⌘⌫ to accept / reject the AI's proposal. The handlers
  // read the latest render through a ref so the listeners subscribe once.
  const shortcuts = useRef<{ menu: (cmd: MenuCommand) => void; reviewing: boolean; accept: () => void; reject: () => void }>({
    menu: () => {},
    reviewing: false,
    accept: () => {},
    reject: () => {},
  });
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
        onOpenExternal(doc.id);
      } else if (cmd === "toggleSplit") {
        // A version comparison is always side by side.
        if (versus || picked) return;
        if (drafted && mode !== "clean") setSplit(!split);
        else flash("没有修改可以对比");
      }
    },
    reviewing: mode === "review",
    accept: () => !busy && accept(),
    reject: () => !busy && rejectChange(),
  };
  useEffect(
    () =>
      bridge?.onMenuCommand((cmd) => shortcuts.current.menu(cmd)),
    [],
  );
  useEffect(() => {
    const onKey = (e: KeyboardEvent) => {
      if (!modOnly(e) || (e.key !== "Enter" && e.key !== "Backspace")) return;
      // The chat box sends on ⌘↩ when it has text, and ⌘⌫ deletes text: only an empty field passes it on.
      if (!shortcuts.current.reviewing || e.defaultPrevented || e.isComposing || typingText(e) || openLayer()) return;
      e.preventDefault();
      if (e.key === "Enter") shortcuts.current.accept();
      else shortcuts.current.reject();
    };
    window.addEventListener("keydown", onKey);
    return () => window.removeEventListener("keydown", onKey);
  }, []);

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
  const pendingCount = pending.length;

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
              <IconButton label={`撤销（${MOD}Z）`} disabled={!drafted.draft.canUndo || busy} onClick={undo}>
                <Undo2 />
              </IconButton>
              <IconButton label={`重做（${isMac ? "⇧⌘Z" : "Ctrl+Y"}）`} disabled={!drafted.draft.canRedo || busy} onClick={redo}>
                <Redo2 />
              </IconButton>
            </>
          )}
          {drafted && mode !== "clean" && !versus && !picked && (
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
                ? `${clientAppLabel(clientApp)}（${OPEN_EXTERNAL_KEY}）· 打开电脑上的原文件，在其中保存后同步到这里${pendingCount ? "（请先接受或拒绝 AI 提议的修改）" : doc.link.unsaved ? "（请先保存这里的修改）" : ""}`
                : `${clientAppLabel(clientApp)}（${OPEN_EXTERNAL_KEY}）${pendingCount ? "，含待确认的 AI 修改" : ""} · 在其中保存后自动导入，记入变更记录`
            }
            onClick={() => onOpenExternal(doc.id)}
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
                      disabled={!doc.link.unsaved || doc.link.missing || mode === "review" || busy || aiBusy}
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
                      : mode === "review"
                        ? "先接受或拒绝 AI 提议的修改，再保存"
                        : aiBusy
                          ? AI_BUSY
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
                      disabled={mode === "review"}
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
                  <Button variant="outline" size="xs" className="ml-1" disabled={mode === "review"} onClick={exportDoc}>
                    <Download /> 另存为
                  </Button>
                </span>
              </TooltipTrigger>
              <TooltipContent>
                {mode === "review" ? "先接受或拒绝 AI 提议的修改，再另存为" : `修改已自动保存在应用里；把文件存到电脑上…（${SAVE_AS_KEY}）`}
              </TooltipContent>
            </Tooltip>
          )}
        </div>
      </div>

      <div className="flex min-h-0 flex-1">
        <div className="flex min-w-0 flex-1 flex-col">
          {mode === "review" && drafted && (
            <ReviewBar
              entries={pending}
              stats={excel ? sheetStats(excel.diff) : wordStats(word!.diff)}
              empty={excel ? "当前工作表没有变化（可能在其他工作表）" : "没有内容变化"}
              legend={excel ? undefined : [["bg-amber-500/40", "改写/格式"], ["bg-green-500/40", "新增"], ["bg-red-500/30", "删除"], ["bg-sky-500/40", "移动"]]}
              hint={word ? "鼠标移到改动处可单独拒绝" : undefined}
              busy={busy}
              onAccept={accept}
              onReject={rejectChange}
            />
          )}

          {doc.link?.outsideChanged && !doc.link.missing && (
            <div className="flex shrink-0 items-center gap-2 border-b bg-amber-500/10 px-3 py-1.5">
              <AlertCircle className="size-3.5 shrink-0 text-amber-600" />
              <span className="min-w-0 flex-1 text-xs">
                电脑上的原文件在别处被修改过，和这里的副本不一致{doc.link.unsaved ? "；副本里还有没保存的修改" : ""}。
              </span>
              <Button variant="outline" size="xs" disabled={busy || aiBusy || mode === "review"} onClick={() => pullOriginal()} title={aiBusy ? AI_BUSY : "用原文件的内容替换副本（副本的修改留在变更记录里）"}>
                更新副本
              </Button>
              {doc.link.unsaved && (
                <Button variant="ghost" size="xs" disabled={busy || aiBusy || mode === "review"} onClick={() => saveOriginal()} title={aiBusy ? AI_BUSY : "把副本写入原文件"}>
                  保存到原文件…
                </Button>
              )}
            </div>
          )}
          <SaveConflictDialog
            name={doc.name}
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
          ) : versus && doc ? (
            <Suspense fallback={null}>
              <CompareView
                spec={{ kind: "versions", leftId: versus.id, rightId: doc.id }}
                labels={[versus.name, `${doc.name}${pendingCount ? "（不含待确认的修改）" : ""}`]}
                onClose={() => setVersusId(null)}
              />
            </Suspense>
          ) : split && drafted && mode !== "clean" && !error ? (
            <Suspense fallback={null}>
              <CompareView
                spec={{ kind: "draft", docId: doc.id }}
                labels={mode === "review" ? ["修改前", "AI 提议的修改"] : ["已保存的文件", "含正在写入的修改"]}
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
              <WordReview
                preview={word!}
                mode={mode}
                busy={busy}
                onRejectBlock={(id) => rejectChange(undefined, id)}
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
                    docId={excel.docId}
                    sheet={excel.sheet}
                    rev={excel.rev}
                    initialRows={excel.rows}
                    initialFormulas={excel.formulas}
                    initialStyles={excel.styles}
                    rowCount={excel.rowCount}
                    freeze={excel.freeze}
                    conditional={excel.conditional}
                    validations={excel.validations}
                    colCount={excel.colCount}
                    diff={excel.diff}
                    mode={mode}
                    onSelectionChange={onSheetSelection}
                    selected={hasSelection}
                    onPin={onPinSelection}
                    reveal={revealHere && "sheet" in revealHere.at && (revealHere.at.sheet === "" || revealHere.at.sheet.toLowerCase() === excel.sheet.toLowerCase()) ? { sel: revealHere.at.sel, n: revealHere.n } : null}
                    onRevealed={onRevealed}
                  />
                </Suspense>
              </div>
              <SheetTabs sheets={excel.sheets} active={excel.sheet} onSelect={setSheet} />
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

/** Bottom sheet tabs (switch only; sheets are added, renamed and deleted by the AI). */
function SheetTabs({ sheets, active, onSelect }: { sheets: SheetInfo[]; active: string; onSelect: (name: string) => void }) {
  return (
    <div className="flex shrink-0 items-center gap-0.5 overflow-x-auto border-t bg-muted/30 px-2 py-1">
      {sheets.map((s) => (
        <button
          key={s.name}
          type="button"
          onClick={() => onSelect(s.name)}
          className={cn(
            "shrink-0 rounded px-2.5 py-1 text-xs text-muted-foreground hover:bg-accent",
            s.name === active && "bg-background font-medium text-foreground shadow-xs",
            s.hidden && "italic opacity-60",
          )}
          title={`${s.rowCount} 行 × ${s.colCount} 列`}
        >
          {s.name}
        </button>
      ))}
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

function sheetStats(diff: ExcelPreview["diff"]): string[] {
  if (!diff) return [];
  return [
    diff.changedCount && `修改 ${diff.changedCount.toLocaleString()} 个单元格`,
    diff.addedRows.length && `新增 ${diff.addedRows.length} 行`,
    diff.removedRowCount && `删除 ${diff.removedRowCount} 行`,
    diff.addedCols.length && `新增 ${diff.addedCols.length} 列`,
    diff.removedColCount && `删除 ${diff.removedColCount} 列`,
  ].filter((x): x is string => Boolean(x));
}

function wordStats(diff: WordPreview["diff"]): string[] {
  if (!diff) return [];
  const rewritten = diff.changed.filter((c) => c.textChanged).length;
  const formatted = diff.changed.length - rewritten;
  const deleted = diff.deleted.filter((d) => !(d.block.type === "opaque" && d.block.hidden)).length;
  return [
    rewritten && `改写 ${rewritten} 处`,
    diff.inserted.length && `新增 ${diff.inserted.length} 段`,
    deleted && `删除 ${deleted} 段`,
    diff.moved.length && `移动 ${diff.moved.length} 段`,
    formatted && `格式 ${formatted} 处`,
  ].filter((x): x is string => Boolean(x));
}

function ReviewBar({
  entries,
  stats,
  empty,
  legend = [["bg-amber-500/40", "修改"], ["bg-green-500/40", "新增"], ["bg-red-500/30", "删除"]],
  hint,
  busy,
  onAccept,
  onReject,
}: {
  entries: ExcelPreview["draft"]["entries"];
  stats: string[];
  empty: string;
  legend?: [string, string][];
  hint?: string;
  busy: boolean;
  onAccept: () => void;
  onReject: (entryId?: string) => void;
}) {
  return (
    <div className="shrink-0 border-b bg-amber-500/10 px-3 py-2">
      <div className="flex items-center gap-2">
        <Sparkles className="size-4 shrink-0 text-amber-600" />
        <div className="min-w-0 flex-1">
          <div className="truncate text-sm font-medium">AI 提议的修改</div>
          <div className="truncate text-xs text-muted-foreground">
            {stats.length ? stats.join("，") : empty}
          </div>
        </div>
        <Button variant="outline" size="sm" disabled={busy} onClick={() => onReject()} title={`拒绝全部（${MOD}${BACKSPACE_KEY}）`}>
          <X /> 拒绝
        </Button>
        <Button size="sm" disabled={busy} onClick={onAccept} title={`接受全部（${MOD}${ENTER_KEY}）`}>
          <Check /> 接受
        </Button>
      </div>
      {entries.length > 1 && (
        <ul className="mt-1.5 flex flex-col gap-0.5 pl-6">
          {entries.map((e) => (
            <li key={e.id} className="group flex items-center gap-2 text-xs text-muted-foreground">
              <span className="truncate">{e.label}</span>
              <button
                type="button"
                className="invisible shrink-0 underline group-hover:visible"
                disabled={busy}
                onClick={() => onReject(e.id)}
              >
                拒绝这项
              </button>
            </li>
          ))}
        </ul>
      )}
      <div className="mt-1 flex flex-wrap gap-3 pl-6 text-[11px] text-muted-foreground">
        {legend.map(([cls, label]) => (
          <Legend key={label} className={cls} label={label} />
        ))}
        {hint && <span className="ml-auto">{hint}</span>}
      </div>
    </div>
  );
}

function Legend({ className, label }: { className: string; label: string }) {
  return (
    <span className="flex items-center gap-1">
      <span className={cn("size-2.5 rounded-sm", className)} />
      {label}
    </span>
  );
}

/** Memoized: App re-renders on every streamed token; this only needs to when its props change. */
export const PreviewPanel = memo(PreviewPanelImpl);
