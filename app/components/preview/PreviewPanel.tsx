import { AlertCircle, Check, Columns2, GitCompare, Save, FileSpreadsheet, Loader2, MoreHorizontal, Redo2, Sparkles, Undo2, X } from "lucide-react";
import { DropdownMenu } from "radix-ui";
import { lazy, memo, Suspense, useCallback, useEffect, useRef, useState } from "react";
import { Markdown } from "@/components/Markdown";
import { Button } from "@/components/ui/button";
import { Tooltip, TooltipContent, TooltipTrigger } from "@/components/ui/tooltip";
import { bridge, type DocMeta, type DocPreview } from "@/lib/bridge";
import { cn } from "@/lib/utils";
import { ClientAppIcon, clientAppLabel, useClientApp } from "@/hooks/useClientApp";
import { BLANK_PROMPTS } from "@/lib/blank";
import { docIcon } from "../docs/docIcon";
import { colLetter } from "./rangeLabel";
import { RecipeMenu, RecipeSuggestion } from "./RecipeMenu";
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

const isMac = bridge ? bridge.platform === "darwin" : /mac/i.test(navigator.platform);
const MOD = isMac ? "⌘" : "Ctrl+";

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
}) {
  const [preview, setPreview] = useState<DocPreview | null>(null);
  const [sheet, setSheet] = useState<string | undefined>();
  const [error, setError] = useState<string | null>(null);
  const [loading, setLoading] = useState(false);
  const [busy, setBusy] = useState(false);
  const clientApp = useClientApp(doc);
  const [saving, setSaving] = useState(false);
  const gridBox = useRef<HTMLDivElement>(null);
  const seq = useRef(0);

  useEffect(() => setSheet(undefined), [doc?.id]);

  // Side-by-side: drafts toggle between inline and split; a version comparison is always split.
  const [split, setSplitState] = useState(readSplit);
  const setSplit = useCallback((v: boolean) => {
    setSplitState(v);
    writeSplit(v);
  }, []);
  const [versusId, setVersusId] = useState<string | null>(null);
  useEffect(() => setVersusId(null), [doc?.id]);
  // Runs after the reset above when a request selects the document at the same time.
  // eslint-disable-next-line react-hooks/exhaustive-deps
  useEffect(() => {
    if (compareRequest && compareRequest.docId === doc?.id) setVersusId(compareRequest.leftId);
  }, [compareRequest]);
  const versus = versusId ? docs.find((d) => d.id === versusId) : undefined;
  const versions = doc ? docs.filter((d) => d.rootId === doc.rootId && d.id !== doc.id && d.format === doc.format) : [];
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
      setBusy(true);
      try {
        await fn();
        if (done) flash(done);
      } catch (e) {
        flash((e as Error).message.replace(/^Error invoking remote method '[^']+': (Error: )?/, ""));
      } finally {
        setBusy(false);
        await load();
      }
    },
    [flash, load],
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
        const textual = el && (el.tagName === "INPUT" || el.tagName === "TEXTAREA" || el.isContentEditable);
        if (textual && !inGrid) return void document.execCommand(cmd);
        if (!drafted) return;
        if (cmd === "undo" && drafted.draft.canUndo) undo();
        else if (cmd === "redo" && drafted.draft.canRedo) redo();
      }),
    [drafted, undo, redo],
  );

  async function commit() {
    if (!doc || !bridge) return;
    setBusy(true);
    setSaving(true);
    try {
      const { meta, warnings } = await bridge.drafts.commit(doc.id);
      flash(`已保存为「${meta.name}」${warnings.length ? `（${warnings.join("；")}）` : ""}`);
      onOpenDoc(meta.id);
    } catch (e) {
      flash((e as Error).message.replace(/^Error invoking remote method '[^']+': (Error: )?/, ""));
    } finally {
      setBusy(false);
      setSaving(false);
    }
  }

  function discard() {
    if (!doc || !drafted) return;
    const n = drafted.draft.entries.length;
    if (!window.confirm(`放弃草稿中的 ${n} 处修改？此操作不能撤销。`)) return;
    void mutate(() => bridge!.drafts.discard(doc.id), "已放弃修改");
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
  const pending = drafted?.draft.entries.filter((e) => e.status === "pending") ?? [];
  const unsaved = drafted?.draft.entries.length ?? 0;

  return (
    <div className="flex min-h-0 flex-1 flex-col">
      <div className={cn("flex h-13 shrink-0 items-center gap-1.5 border-b px-3", isMac && "[-webkit-app-region:drag]")}>
        <Icon className="size-4 shrink-0 text-muted-foreground" />
        <span className="min-w-0 truncate text-sm font-medium" title={doc.name}>
          {doc.name}
        </span>
        {(loading || busy) && <Loader2 className="size-3.5 shrink-0 animate-spin text-muted-foreground" />}
        <div className="ml-auto flex shrink-0 items-center gap-1 [-webkit-app-region:no-drag]">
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
            <IconButton label={split ? "切换为内联视图" : "左右并排对比修改"} onClick={() => setSplit(!split)}>
              <Columns2 className={cn(split && "text-primary")} />
            </IconButton>
          )}
          {excel && !versus && (
            <RecipeMenu
              docId={doc.id}
              sheet={excel.sheet}
              disabled={busy || pending.length > 0}
              onApplied={() => void load()}
              flash={flash}
            />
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
            label={`${clientAppLabel(clientApp)}${unsaved ? "（含未保存的 AI 修改）" : ""} · 在其中保存后自动导入为新版本`}
            onClick={() => onOpenExternal(doc.id)}
          >
            <ClientAppIcon app={clientApp} />
          </IconButton>
          <IconButton
            label={mode === "clean" ? "另存为…" : "有未保存的修改：先保存为新版本再导出"}
            disabled={mode !== "clean"}
            onClick={() => onSave(doc.id, excel?.sheet)}
          >
            <Save />
          </IconButton>
        </div>
      </div>

      {excel && mode === "clean" && !versus && (
        <RecipeSuggestion
          docId={doc.id}
          flash={flash}
          onApplied={(s) => (s === excel.sheet ? void load() : setSheet(s))}
        />
      )}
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
          <Button size="xs" disabled={busy} onClick={() => void commit()}>
            {saving ? (
              <>
                <Loader2 className="animate-spin" /> 保存中…
              </>
            ) : (
              "保存为新版本"
            )}
          </Button>
          {excel && (
          <DraftMore
            disabled={busy}
            onSaveRecipe={async (name) => {
              try {
                const r = await bridge!.recipes.save(doc.id, name);
                flash(`已存为配方「${r.name}」（${r.steps} 步${r.skipped ? `，${r.skipped} 步与具体数据有关未存入` : ""}）`);
                return true;
              } catch (e) {
                flash((e as Error).message.replace(/^Error invoking remote method '[^']+': (Error: )?/, ""));
                return false;
              }
            }}
          />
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
          onAccept={() => void mutate(() => bridge!.drafts.accept(doc.id), "已接受修改")}
          onReject={rejectChange}
        />
      )}

      {versus && doc ? (
        <Suspense fallback={null}>
          <CompareView
            spec={{ kind: "versions", leftId: versus.id, rightId: doc.id }}
            labels={[versus.name, `${doc.name}${unsaved ? "（已保存的内容，不含草稿）" : ""}`]}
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
                onAskColumn={
                  onAskAI &&
                  ((c) => {
                    const header = excel.rows.slice(0, 20).map((r) => r[c]).find((v) => typeof v === "string" && v.trim());
                    onAskAI(`对「${excel.sheet}」的 ${colLetter(c)} 列${header ? `（${String(header).trim()}）` : ""}：`);
                  })
                }
              />
            </Suspense>
          </div>
          <SheetTabs sheets={excel.sheets} active={excel.sheet} onSelect={setSheet} />
        </>
      ) : null}
    </div>
  );
}

/** Draft bar "⋯" menu. Its one item, 存为配方, keeps the current steps for reuse (applied from the toolbar's 配方 menu or via the AI). */
function DraftMore({ disabled, onSaveRecipe }: { disabled: boolean; onSaveRecipe: (name: string) => Promise<boolean> }) {
  const [open, setOpen] = useState<null | "menu" | "recipe">(null);
  const [name, setName] = useState("");
  const [saving, setSaving] = useState(false);
  useEffect(() => {
    if (!open) return;
    const close = () => setOpen(null);
    window.addEventListener("pointerdown", close);
    return () => window.removeEventListener("pointerdown", close);
  }, [open]);
  const submit = async () => {
    if (!name.trim() || saving) return;
    setSaving(true);
    const ok = await onSaveRecipe(name.trim());
    setSaving(false);
    if (ok) {
      setOpen(null);
      setName("");
    }
  };
  return (
    <div className="relative" onPointerDown={(e) => e.stopPropagation()}>
      <Button variant="ghost" size="icon-xs" aria-label="更多" title="更多" disabled={disabled} onClick={() => setOpen((o) => (o ? null : "menu"))}>
        <MoreHorizontal />
      </Button>
      {open === "menu" && (
        <div className="absolute top-8 right-0 z-50 min-w-36 rounded-md border bg-popover p-1 text-sm text-popover-foreground shadow-md">
          <button type="button" className="flex w-full rounded-sm px-2 py-1.5 text-left hover:bg-accent" onClick={() => setOpen("recipe")}>
            存为配方…
          </button>
        </div>
      )}
      {open === "recipe" && (
        <div className="absolute top-8 right-0 z-50 flex w-64 flex-col gap-2 rounded-md border bg-popover p-2.5 text-xs text-popover-foreground shadow-md">
          <div className="font-medium">把这次的处理步骤存成配方</div>
          <div className="text-muted-foreground">下次拿到同样结构的表，在工具栏的「配方」里一键套用，或对 AI 说「用这个配方处理」。</div>
          <input
            autoFocus
            value={name}
            maxLength={40}
            placeholder="配方名称，如：月度销售清洗"
            className="h-7 rounded border bg-background px-2 outline-none focus:ring-1 focus:ring-ring"
            onChange={(e) => setName(e.target.value)}
            onKeyDown={(e) => {
              if (e.key === "Enter" && !e.nativeEvent.isComposing) void submit();
              else if (e.key === "Escape") setOpen(null);
            }}
          />
          <Button size="xs" className="self-end" disabled={!name.trim() || saving} onClick={() => void submit()}>
            {saving ? "保存中…" : "保存"}
          </Button>
        </div>
      )}
    </div>
  );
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
              <span className="min-w-0 flex-1 truncate">{v.name}</span>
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
        <Button variant="outline" size="sm" disabled={busy} onClick={() => onReject()}>
          <X /> 拒绝
        </Button>
        <Button size="sm" disabled={busy} onClick={onAccept}>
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
