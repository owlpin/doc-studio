import { AlertCircle, Check, Columns2, Download, GitCompare, FileSpreadsheet, Loader2, Redo2, Sparkles, Undo2, X } from "lucide-react";
import { DropdownMenu } from "radix-ui";
import { lazy, memo, Suspense, useCallback, useEffect, useRef, useState } from "react";
import { Markdown } from "@/components/Markdown";
import { Button } from "@/components/ui/button";
import { Tooltip, TooltipContent, TooltipTrigger } from "@/components/ui/tooltip";
import { bridge, type DocMeta, type DocPreview, type MenuCommand } from "@/lib/bridge";
import { cn } from "@/lib/utils";
import { ClientAppIcon, clientAppLabel, useClientApp } from "@/hooks/useClientApp";
import { BLANK_PROMPTS } from "@/lib/blank";
import { BACKSPACE_KEY, ENTER_KEY, isMac, MOD, modOnly, openLayer, typingText } from "@/lib/keys";
import { docIcon } from "../docs/docIcon";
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

/** Ask the panel to compare `docId` with `leftId` (from the document list); `n` makes repeats distinct. */
export type CompareRequest = { docId: string; leftId: string; n: number };

type ExcelPreview = Extract<DocPreview, { kind: "excel" }>;
type WordPreview = Extract<DocPreview, { kind: "word" }>;
export type WordSelection = { from: string; to: string; text: string };
export type PreviewSelection = { docId: string; sheet: string; sel: SheetSelection } | { docId: string; word: WordSelection };

const SAVE_AS_KEY = isMac ? "⇧⌘S" : "Ctrl+Shift+S";
const OPEN_EXTERNAL_KEY = isMac ? "⇧⌘O" : "Ctrl+Shift+O";
const SAVE_VERSION_KEY = isMac ? "⌥⌘S" : "Ctrl+Alt+S";
const AI_BUSY = "有 AI 对话正在处理，完成后再保存";

/** An operation running on a document: a draft edit (accept/reject/undo/…), 保存, or 保存为新版本. */
type Op = "edit" | "save" | "version";

/** Right-hand panel: the active document by format. Spreadsheets are edited through a draft. */
function PreviewPanelImpl({
  doc,
  opening = false,
  onSave,
  onOpenExternal,
  onOpenDoc,
  onSelectionChange,
  flash,
  onAskAI,
  blank = false,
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
  /** Put text in the chat box (e.g. "ask AI about this column"). */
  onAskAI?: (text: string) => void;
  /** A blank document nothing has been written to: show how to fill it instead of an empty page. */
  blank?: boolean;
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
  // Other versions of this document, plus the backups its own saves kept.
  const versions = doc
    ? docs.filter((d) => d.rootId === doc.rootId && d.id !== doc.id && d.format === doc.format && (!d.backupOf || d.backupOf === doc.id))
    : [];
  const parentId = doc?.source.kind === "derived" ? doc.source.parentIds.find((id) => versions.some((v) => v.id === id)) : undefined;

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
  const saving = op === "save" || op === "version" ? op : null;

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
  // .xls / .xlsm can't be written back as they are (saving produces an .xlsx), nor a CSV that now
  // has several sheets: new version only.
  const canSaveInPlace = Boolean(
    doc && doc.ext !== "xls" && doc.ext !== "xlsm" && !(doc.ext === "csv" && (excel?.sheets.length ?? 1) > 1),
  );
  /** Versions derived from this document: their 上一版本 comparison follows what a save writes here. */
  const dependents = doc ? docs.filter((d) => !d.backupOf && d.source.kind === "derived" && d.source.parentIds.includes(doc.id)) : [];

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

  /** Save the changes as a new version; resolves to its id (null: failed). `quiet`: no notice on success. */
  async function commit(quiet = false): Promise<string | null> {
    if (!doc || !bridge) return null;
    if (aiBusy) return (flash(AI_BUSY), null);
    const id = doc.id;
    beginOp(id, "version");
    try {
      const { meta, warnings } = await bridge.drafts.commit(id);
      if (!quiet || warnings.length) flash(`已保存为「${meta.name}」${warnings.length ? `（${warnings.join("；")}）` : ""}`);
      // Only when the user is still on it: switching documents meanwhile must not be undone.
      if (shownId.current === id) onOpenDoc(meta.id);
      return meta.id;
    } catch (e) {
      flash((e as Error).message.replace(/^Error invoking remote method '[^']+': (Error: )?/, ""));
      return null;
    } finally {
      endOp(id);
    }
  }

  /**
   * Save over this document; the previous file stays reachable as a backup in 版本对比. Resolves to the
   * saved document's id (a new version when this one can't be saved in place), null when not saved.
   */
  async function save(quiet = false): Promise<string | null> {
    if (!doc || !bridge) return null;
    if (aiBusy) return (flash(AI_BUSY), null);
    if (!canSaveInPlace) {
      if (doc.ext === "csv") flash("CSV 只能保存一个工作表，已改为保存为新版本（.xlsx）");
      return commit(quiet && doc.ext !== "csv");
    }
    if (
      dependents.length &&
      !window.confirm(
        `「${dependents.map((d) => d.name).join("」「")}」是基于当前版本生成的。保存后，它们与「上一版本」的对比将以保存后的内容为准。\n\n继续保存？（如需保留当前版本原样，请选择「保存为新版本」）`,
      )
    )
      return null;
    const id = doc.id;
    beginOp(id, "save");
    try {
      const { warnings } = await bridge.drafts.save(id);
      if (warnings.length) flash(`已保存（${warnings.join("；")}）`);
      else if (!quiet) flash(firstSave() ? "已保存，保存前的内容可在「与其他版本对比」中查看或恢复。要把文件存到电脑上，点右上角「另存为」" : "已保存，保存前的内容可在「与其他版本对比」中查看或恢复");
      return id;
    } catch (e) {
      flash((e as Error).message.replace(/^Error invoking remote method '[^']+': (Error: )?/, ""));
      return null;
    } finally {
      endOp(id);
      await loadRef.current();
    }
  }

  /** Put the file on the computer (Save As dialog); unsaved changes are saved first. */
  async function exportDoc() {
    if (!doc) return;
    if (mode === "review") return flash("先接受或拒绝 AI 提议的修改，再另存为");
    if (mode === "clean") return onSave(doc.id, excel?.sheet);
    if (busy) return;
    const id = await save(true);
    if (id) onSave(id, excel?.sheet);
  }

  const pending = drafted?.draft.entries.filter((e) => e.status === "pending") ?? [];
  // Only what the user sees: a proposal the AI added meanwhile makes the backend refuse (shown as a notice).
  const accept = () => {
    if (!doc || !bridge) return;
    const seen = pending.map((e) => e.id);
    void mutate(() => bridge!.drafts.accept(doc.id, seen), "已接受修改");
  };

  /** Put the backup being compared back as this document's content. */
  function restore(backup: DocMeta) {
    if (!doc || !bridge) return;
    if (aiBusy) return flash(AI_BUSY);
    if (mode !== "clean") return flash(mode === "review" ? "先接受或拒绝 AI 提议的修改，再恢复备份" : "有未保存的修改：请先保存或放弃，再恢复备份");
    if (!window.confirm(`把「${doc.name}」恢复为${backupLabel(backup)}的内容？\n\n当前内容会自动备份，之后仍可找回。`)) return;
    const id = doc.id;
    void mutate(async () => {
      await bridge!.drafts.restoreBackup(id, backup.id);
      // A comparison opened on another document meanwhile stays.
      if (shownId.current === id) setVersusId(null);
    }, `已恢复为${backupLabel(backup)}的内容`);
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
        if (busy) return;
        if (mode === "draft") void save();
        else flash(mode === "review" ? "先接受或拒绝 AI 提议的修改" : "没有未保存的修改");
      } else if (cmd === "saveVersion") {
        if (busy) return;
        if (mode === "draft") void commit();
        else flash(mode === "review" ? "先接受或拒绝 AI 提议的修改" : "没有未保存的修改");
      } else if (cmd === "saveAs") {
        void exportDoc();
      } else if (cmd === "discard") {
        if (busy) return;
        if (mode === "draft") discard();
        else flash(mode === "review" ? "AI 提议的修改请用「拒绝」" : "没有未保存的修改");
      } else if (cmd === "openExternal") {
        onOpenExternal(doc.id);
      } else if (cmd === "toggleSplit") {
        // A version comparison is always side by side.
        if (versus) return;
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

  function discard() {
    if (!doc || !drafted) return;
    // Undoable: the undo button brings the changes back.
    void mutate(() => bridge!.drafts.discard(doc.id), `已放弃修改，可按撤销（${MOD}Z）恢复`);
  }

  if (!doc) {
    return (
      <div className="flex flex-1 flex-col">
        {/* No title row here: keep the window top draggable on macOS anyway. */}
        <div className={cn("h-13 shrink-0", isMac && "[-webkit-app-region:drag]")} />
        <div className="flex flex-1 flex-col items-center justify-center gap-2 pb-13 text-sm text-muted-foreground">
          {opening ? <Loader2 className="size-6 animate-spin opacity-60" /> : <FileSpreadsheet className="size-8 opacity-40" />}
          {opening ? "正在打开…" : "在左侧选择或导入一个文档"}
        </div>
      </div>
    );
  }

  const { Icon } = docIcon(doc.format);
  const unsaved = drafted?.draft.entries.length ?? 0;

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
          {drafted && mode !== "clean" && !versus && (
            <IconButton label={`${split ? "切换为内联视图" : "左右并排对比修改"}（${MOD}\\）`} onClick={() => setSplit(!split)}>
              <Columns2 className={cn(split && "text-primary")} />
            </IconButton>
          )}
          {(doc.format === "word" || doc.format === "excel") && versions.length > 0 && (
            <CompareMenu
              versions={versions}
              parentId={parentId}
              activeId={versus?.id}
              onPick={(id) => setVersusId(id)}
              onClear={versus ? () => setVersusId(null) : undefined}
            />
          )}
          <IconButton
            label={`${clientAppLabel(clientApp)}（${OPEN_EXTERNAL_KEY}）${unsaved ? "，含未保存的 AI 修改" : ""} · 在其中保存后自动导入为新版本`}
            onClick={() => onOpenExternal(doc.id)}
          >
            <ClientAppIcon app={clientApp} />
          </IconButton>
          <Tooltip>
            <TooltipTrigger asChild>
              <span>
                <Button variant="outline" size="xs" className="ml-1" disabled={mode === "review" || busy || (mode === "draft" && aiBusy)} onClick={() => void exportDoc()}>
                  <Download /> 另存为
                </Button>
              </span>
            </TooltipTrigger>
            <TooltipContent>
              {mode === "review"
                ? "先接受或拒绝 AI 提议的修改，再另存为"
                : mode === "draft" && aiBusy
                  ? AI_BUSY
                  : `另存为…${mode === "draft" ? "（会先保存修改）" : ""}（${SAVE_AS_KEY}）`}
            </TooltipContent>
          </Tooltip>
        </div>
      </div>

      {mode === "draft" && drafted && (
        <div className="flex shrink-0 items-center gap-2 border-b bg-sky-500/10 px-3 py-1.5">
          <span className="size-1.5 shrink-0 rounded-full bg-sky-500" />
          <span className="min-w-0 flex-1 truncate text-xs text-muted-foreground" title={drafted.draft.entries.map((e) => e.label).join("、")}>
            <span className="font-medium text-foreground">{unsaved} 处未保存的修改</span>
            {" · "}
            {drafted.draft.entries.slice(-3).map((e) => e.label).join("、")}
          </span>
          <Button variant="ghost" size="xs" disabled={busy} onClick={discard}>
            放弃
          </Button>
          <Button
            variant={canSaveInPlace ? "outline" : "default"}
            size="xs"
            disabled={busy || aiBusy}
            onClick={() => void commit()}
            title={aiBusy ? AI_BUSY : `另存为一个新版本，当前版本不变（${canSaveInPlace ? SAVE_VERSION_KEY : `${MOD}S`}）`}
          >
            {saving === "version" ? (
              <>
                <Loader2 className="animate-spin" /> 保存中…
              </>
            ) : (
              "保存为新版本"
            )}
          </Button>
          {canSaveInPlace && (
            <Button
              size="xs"
              disabled={busy || aiBusy}
              onClick={() => void save()}
              title={aiBusy ? AI_BUSY : `保存到当前版本，保存前的内容会自动备份（${MOD}S）`}
            >
              {saving === "save" ? (
                <>
                  <Loader2 className="animate-spin" /> 保存中…
                </>
              ) : (
                "保存"
              )}
            </Button>
          )}
        </div>
      )}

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

      {versus?.backupOf === doc.id && (
        <div className="flex shrink-0 items-center gap-2 border-b bg-amber-500/10 px-3 py-1.5">
          <span className="min-w-0 flex-1 truncate text-xs text-muted-foreground">
            左侧是<span className="font-medium text-foreground">{backupLabel(versus)}</span>的内容
          </span>
          <Button variant="ghost" size="xs" onClick={() => onSave(versus.id)}>
            另存为…
          </Button>
          <Button
            size="xs"
            disabled={busy || aiBusy}
            onClick={() => restore(versus)}
            title={aiBusy ? AI_BUSY : "用这份备份替换当前内容（当前内容也会自动备份）"}
          >
            恢复此版本
          </Button>
        </div>
      )}

      {versus && doc ? (
        <Suspense fallback={null}>
          <CompareView
            spec={{ kind: "versions", leftId: versus.id, rightId: doc.id }}
            labels={[versus.backupOf ? backupLabel(versus) : versus.name, `${doc.name}${unsaved ? "（已保存的内容，不含未保存的修改）" : ""}`]}
            onClose={() => setVersusId(null)}
          />
        </Suspense>
      ) : split && drafted && mode !== "clean" && !error ? (
        <Suspense fallback={null}>
          <CompareView
            spec={{ kind: "draft", docId: doc.id }}
            labels={mode === "review" ? ["修改前", "AI 提议的修改"] : ["已保存的文件", "含未保存的修改"]}
            onInline={() => setSplit(false)}
          />
        </Suspense>
      ) : error ? (
        <div className="m-4 flex items-start gap-2 rounded-md border border-destructive/40 p-3 text-sm text-destructive">
          <AlertCircle className="mt-0.5 size-4 shrink-0" /> {error}
        </div>
      ) : blank && (doc.format === "word" || doc.format === "excel") ? (
        <BlankHint
          format={doc.format}
          appName={clientApp?.name ?? null}
          onPrompt={onAskAI}
          onOpenExternal={() => onOpenExternal(doc.id)}
        />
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
  );
}

/** "11/30 14:20 保存前的备份" — backups all share their document's name; the time tells them apart. */
function backupLabel(backup: DocMeta) {
  const at = new Date(backup.createdAt).toLocaleString(undefined, { month: "numeric", day: "numeric", hour: "2-digit", minute: "2-digit" });
  return `${at} 保存前的备份`;
}

const SAVE_HINT_KEY = "doc-studio.saveHintShown";
/** True the first time anything is saved in place (once per install): ⌘S used to save a new version. */
function firstSave(): boolean {
  try {
    if (localStorage.getItem(SAVE_HINT_KEY)) return false;
    localStorage.setItem(SAVE_HINT_KEY, "1");
    return true;
  } catch {
    return false;
  }
}

/** Header menu: compare this document with another version of it (side by side). */
function CompareMenu({
  versions,
  parentId,
  activeId,
  onPick,
  onClear,
}: {
  versions: DocMeta[];
  parentId?: string;
  activeId?: string;
  onPick: (id: string) => void;
  onClear?: () => void;
}) {
  const ordered = [...versions].sort((a, b) => (a.id === parentId ? -1 : b.id === parentId ? 1 : b.createdAt.localeCompare(a.createdAt)));
  return (
    <DropdownMenu.Root>
      <Tooltip>
        <TooltipTrigger asChild>
          <DropdownMenu.Trigger asChild>
            <Button variant="ghost" size="icon-sm" aria-label="与其他版本对比">
              <GitCompare className={cn(activeId && "text-primary")} />
            </Button>
          </DropdownMenu.Trigger>
        </TooltipTrigger>
        <TooltipContent>与其他版本对比</TooltipContent>
      </Tooltip>
      <DropdownMenu.Portal>
        <DropdownMenu.Content align="end" sideOffset={4} className="z-50 max-h-80 min-w-56 overflow-y-auto rounded-md border bg-popover p-1 text-sm text-popover-foreground shadow-md">
          <DropdownMenu.Label className="px-2 py-1 text-xs text-muted-foreground">左右并排对比（左为所选版本）</DropdownMenu.Label>
          {ordered.map((v) => (
            <DropdownMenu.Item
              key={v.id}
              onSelect={() => onPick(v.id)}
              className={cn("flex cursor-default items-center gap-2 rounded-sm px-2 py-1.5 outline-none data-highlighted:bg-accent", v.id === activeId && "font-medium")}
            >
              <span className="min-w-0 flex-1 truncate">{v.backupOf ? backupLabel(v) : v.name}</span>
              {v.id === parentId && <span className="shrink-0 text-[11px] text-muted-foreground">上一版本</span>}
              {v.id === activeId && <Check className="size-3.5 shrink-0" />}
            </DropdownMenu.Item>
          ))}
          {onClear && (
            <>
              <DropdownMenu.Separator className="my-1 h-px bg-border" />
              <DropdownMenu.Item onSelect={onClear} className="flex cursor-default rounded-sm px-2 py-1.5 outline-none data-highlighted:bg-accent">
                退出对比
              </DropdownMenu.Item>
            </>
          )}
        </DropdownMenu.Content>
      </DropdownMenu.Portal>
    </DropdownMenu.Root>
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

/** Shown for a blank document: it's filled by asking the AI (or in the desktop client). */
function BlankHint({
  format,
  appName,
  onPrompt,
  onOpenExternal,
}: {
  format: "word" | "excel";
  appName: string | null;
  onPrompt?: (text: string) => void;
  onOpenExternal: () => void;
}) {
  const { Icon, color } = docIcon(format);
  return (
    <div className="flex min-h-0 flex-1 flex-col items-center justify-center gap-4 overflow-y-auto px-8 py-10 text-center">
      <Icon className={cn("size-10 opacity-80", color)} />
      <div className="space-y-1.5">
        <div className="text-sm font-medium">这是一个空白{format === "word" ? "文档" : "表格"}</div>
        <p className="max-w-sm text-sm text-muted-foreground">
          在左侧告诉 AI 要写什么，写好后在这里审阅；也可以
          <button type="button" className="mx-0.5 text-foreground underline underline-offset-2 hover:text-primary" onClick={onOpenExternal}>
            {appName ? `用 ${appName} 打开` : "在客户端中打开"}
          </button>
          自己写。
        </p>
      </div>
      {onPrompt && (
        <div className="flex max-w-md flex-col gap-2">
          {BLANK_PROMPTS[format].map((p) => (
            <Button key={p} variant="outline" size="sm" className="h-auto justify-start py-1.5 text-left font-normal whitespace-normal" onClick={() => onPrompt(p)}>
              <Sparkles className="text-muted-foreground" />
              {p}
            </Button>
          ))}
        </div>
      )}
    </div>
  );
}

/** Memoized: App re-renders on every streamed token; this only needs to when its props change. */
export const PreviewPanel = memo(PreviewPanelImpl);
