import { AlertCircle, BookMarked, Check, Download, FileSpreadsheet, FileText, Loader2, Plus, Redo2, Sparkles, Trash2, Undo2, X } from "lucide-react";
import { lazy, Suspense, useCallback, useEffect, useRef, useState } from "react";
import { Markdown } from "@/components/Markdown";
import { Button } from "@/components/ui/button";
import { Tooltip, TooltipContent, TooltipTrigger } from "@/components/ui/tooltip";
import { bridge, type DocMeta, type DocPreview, type DraftOp, type RecipeInfo } from "@/lib/bridge";
import { cn } from "@/lib/utils";
import { colLetter } from "./rangeLabel";
import type { CellEdit, SheetSelection, StructureOp } from "./SheetPreview";

const SheetPreview = lazy(() => import("./SheetPreview"));

type ExcelPreview = Extract<DocPreview, { kind: "excel" }>;
export type PreviewSelection = { docId: string; sheet: string; sel: SheetSelection };

const isMac = bridge ? bridge.platform === "darwin" : /mac/i.test(navigator.platform);
const MOD = isMac ? "⌘" : "Ctrl+";

/** Right-hand panel: the active document by format. Spreadsheets are edited through a draft. */
export function PreviewPanel({
  doc,
  opening = false,
  onSave,
  onOpenDoc,
  onSelectionChange,
  flash,
  onAskAI,
}: {
  doc: DocMeta | undefined;
  /** A document was selected but isn't in the list yet (just produced by a tool). */
  opening?: boolean;
  onSave: (docId: string, sheet?: string) => void;
  onOpenDoc: (docId: string) => void;
  onSelectionChange: (sel: PreviewSelection | null) => void;
  flash: (msg: string) => void;
  /** Put text in the chat box (e.g. "ask AI about this column"). */
  onAskAI?: (text: string) => void;
}) {
  const [preview, setPreview] = useState<DocPreview | null>(null);
  const [sheet, setSheet] = useState<string | undefined>();
  const [error, setError] = useState<string | null>(null);
  const [loading, setLoading] = useState(false);
  const [busy, setBusy] = useState(false);
  const [saving, setSaving] = useState(false);
  const gridBox = useRef<HTMLDivElement>(null);
  const seq = useRef(0);

  useEffect(() => setSheet(undefined), [doc?.id]);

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

  const excel = preview?.kind === "excel" && preview.docId === doc?.id ? preview : null;
  const mode = excel?.draft.mode ?? "clean";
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

  const applyOps = useCallback(
    (ops: DraftOp[], label: string) => doc && bridge && void mutate(() => bridge!.drafts.apply(doc.id, label, ops)),
    [doc, mutate],
  );

  const onEdit = useCallback(
    (cells: CellEdit[], label: string) => {
      if (!excel) return;
      applyOps([{ kind: "setCells", sheet: excel.sheet, cells }], label);
    },
    [excel, applyOps],
  );

  const onStructure = useCallback(
    (op: StructureOp, label: string) => excel && applyOps([{ ...op, sheet: excel.sheet } as DraftOp], label),
    [excel, applyOps],
  );

  const onSheetSelection = useCallback(
    (sel: SheetSelection | null) => onSelectionChange(sel && doc && sheetName ? { docId: doc.id, sheet: sheetName, sel } : null),
    [doc, sheetName, onSelectionChange],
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
        if (!excel) return;
        if (cmd === "undo" && excel.draft.canUndo) undo();
        else if (cmd === "redo" && excel.draft.canRedo) redo();
      }),
    [excel, undo, redo],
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
    if (!doc || !excel) return;
    const n = excel.draft.entries.length;
    if (!window.confirm(`放弃草稿中的 ${n} 处修改？此操作不能撤销。`)) return;
    void mutate(() => bridge!.drafts.discard(doc.id), "已放弃修改");
  }

  if (!doc) {
    return (
      <div className="flex flex-1 flex-col items-center justify-center gap-2 text-sm text-muted-foreground">
        {opening ? <Loader2 className="size-6 animate-spin opacity-60" /> : <FileSpreadsheet className="size-8 opacity-40" />}
        {opening ? "正在打开…" : "在左侧选择或导入一个文档"}
      </div>
    );
  }

  const Icon = doc.format === "report" ? FileText : FileSpreadsheet;
  const pending = excel?.draft.entries.filter((e) => e.status === "pending") ?? [];
  const unsaved = excel?.draft.entries.length ?? 0;
  const editable = Boolean(excel && bridge && mode !== "review" && !busy);

  return (
    <div className="flex min-h-0 flex-1 flex-col">
      <div className="flex h-11 shrink-0 items-center gap-1.5 border-b px-3">
        <Icon className="size-4 shrink-0 text-muted-foreground" />
        <span className="min-w-0 truncate text-sm font-medium" title={doc.name}>
          {doc.name}
        </span>
        {(loading || busy) && <Loader2 className="size-3.5 shrink-0 animate-spin text-muted-foreground" />}
        <div className="ml-auto flex shrink-0 items-center gap-1">
          {excel && bridge && (
            <RecipeMenu
              disabled={busy || mode === "review"}
              onApply={(r) =>
                void mutate(async () => {
                  const { name, notes } = await bridge!.recipes.apply(doc.id, r.id, excel.sheet);
                  flash(`已套用配方「${name}」${notes.length ? `（${notes.join("；")}）` : ""}，可撤销`);
                })
              }
              flash={flash}
            />
          )}
          {excel && (
            <>
              <IconButton label={`撤销（${MOD}Z）`} disabled={!excel.draft.canUndo || busy} onClick={undo}>
                <Undo2 />
              </IconButton>
              <IconButton label={`重做（${isMac ? "⇧⌘Z" : "Ctrl+Y"}）`} disabled={!excel.draft.canRedo || busy} onClick={redo}>
                <Redo2 />
              </IconButton>
            </>
          )}
          <IconButton
            label={mode === "clean" ? "另存为…" : "有未保存的修改：先保存为新版本再导出"}
            disabled={mode !== "clean"}
            onClick={() => onSave(doc.id, excel?.sheet)}
          >
            <Download />
          </IconButton>
        </div>
      </div>

      {mode === "draft" && excel && (
        <div className="flex shrink-0 items-center gap-2 border-b bg-sky-500/10 px-3 py-1.5">
          <span className="size-1.5 shrink-0 rounded-full bg-sky-500" />
          <span className="min-w-0 flex-1 truncate text-xs text-muted-foreground" title={excel.draft.entries.map((e) => e.label).join("、")}>
            <span className="font-medium text-foreground">{unsaved} 处未保存的修改</span>
            {" · "}
            {excel.draft.entries.slice(-3).map((e) => e.label).join("、")}
          </span>
          <SaveRecipe
            disabled={busy}
            onSave={async (name) => {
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
        </div>
      )}

      {mode === "review" && excel && (
        <ReviewBar
          entries={pending}
          diff={excel.diff}
          busy={busy}
          onAccept={() => void mutate(() => bridge!.drafts.accept(doc.id), "已接受修改")}
          onReject={(id) =>
            void mutate(async () => {
              const { dropped } = await bridge!.drafts.reject(doc.id, id);
              if (dropped.length) flash(`以下修改依赖被拒绝的内容，已一并移除：${dropped.join("、")}`);
            })
          }
        />
      )}

      {error ? (
        <div className="m-4 flex items-start gap-2 rounded-md border border-destructive/40 p-3 text-sm text-destructive">
          <AlertCircle className="mt-0.5 size-4 shrink-0" /> {error}
        </div>
      ) : preview?.kind === "report" && preview.docId === doc.id ? (
        <div className="min-h-0 flex-1 overflow-y-auto px-6 py-5">
          <Markdown text={preview.markdown} />
        </div>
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
                editable={editable}
                onEdit={onEdit}
                onStructure={onStructure}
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
          <SheetTabs
            sheets={excel.sheets}
            active={excel.sheet}
            editable={editable}
            onSelect={setSheet}
            onOp={(op, label, next) => {
              applyOps([op], label);
              if (next !== undefined) setSheet(next);
            }}
          />
        </>
      ) : null}
    </div>
  );
}

/** Header menu: saved recipes, click to apply (undoable), trash to delete. */
function RecipeMenu({ disabled, onApply, flash }: { disabled: boolean; onApply: (r: RecipeInfo) => void; flash: (m: string) => void }) {
  const [open, setOpen] = useState(false);
  const [list, setList] = useState<RecipeInfo[] | null>(null);
  useEffect(() => {
    if (!open) return;
    void bridge?.recipes.list().then(setList);
    const close = () => setOpen(false);
    window.addEventListener("pointerdown", close);
    return () => window.removeEventListener("pointerdown", close);
  }, [open]);
  return (
    <div className="relative" onPointerDown={(e) => e.stopPropagation()}>
      <IconButton label="套用配方" disabled={disabled} onClick={() => setOpen((o) => !o)}>
        <BookMarked />
      </IconButton>
      {open && (
        <div className="absolute top-8 right-0 z-50 w-72 rounded-md border bg-popover p-1 text-sm text-popover-foreground shadow-md">
          <div className="px-2 py-1.5 text-xs text-muted-foreground">套用配方到当前工作表</div>
          {list === null ? (
            <div className="px-2 py-2 text-xs text-muted-foreground">加载中…</div>
          ) : list.length === 0 ? (
            <div className="px-2 py-2 text-xs text-muted-foreground">还没有配方。编辑完一份表后，在草稿栏点「存为配方」。</div>
          ) : (
            list.map((r) => (
              <div key={r.id} className="group flex items-start gap-1 rounded-sm hover:bg-accent">
                <button
                  type="button"
                  className="min-w-0 flex-1 px-2 py-1.5 text-left"
                  title={r.steps.join("\n")}
                  onClick={() => {
                    setOpen(false);
                    onApply(r);
                  }}
                >
                  <div className="truncate font-medium">{r.name}</div>
                  <div className="truncate text-xs text-muted-foreground">
                    {r.steps.length} 步 · 来自 {r.source}
                  </div>
                </button>
                <button
                  type="button"
                  aria-label={`删除配方 ${r.name}`}
                  className="invisible mt-1.5 mr-1 rounded p-1 text-muted-foreground group-hover:visible hover:text-destructive"
                  onClick={async () => {
                    if (!window.confirm(`删除配方「${r.name}」？`)) return;
                    await bridge!.recipes.remove(r.id);
                    setList((l) => l?.filter((x) => x.id !== r.id) ?? null);
                    flash(`已删除配方「${r.name}」`);
                  }}
                >
                  <Trash2 className="size-3.5" />
                </button>
              </div>
            ))
          )}
        </div>
      )}
    </div>
  );
}

/** Draft bar action: name the current steps and keep them as a recipe. */
function SaveRecipe({ disabled, onSave }: { disabled: boolean; onSave: (name: string) => Promise<boolean> }) {
  const [open, setOpen] = useState(false);
  const [name, setName] = useState("");
  const [saving, setSaving] = useState(false);
  useEffect(() => {
    if (!open) return;
    const close = () => setOpen(false);
    window.addEventListener("pointerdown", close);
    return () => window.removeEventListener("pointerdown", close);
  }, [open]);
  const submit = async () => {
    if (!name.trim() || saving) return;
    setSaving(true);
    const ok = await onSave(name.trim());
    setSaving(false);
    if (ok) {
      setOpen(false);
      setName("");
    }
  };
  return (
    <div className="relative" onPointerDown={(e) => e.stopPropagation()}>
      <Button variant="ghost" size="xs" disabled={disabled} onClick={() => setOpen((o) => !o)}>
        存为配方
      </Button>
      {open && (
        <div className="absolute top-8 right-0 z-50 flex w-64 flex-col gap-2 rounded-md border bg-popover p-2.5 text-xs text-popover-foreground shadow-md">
          <div className="font-medium">把这次的处理步骤存成配方</div>
          <div className="text-muted-foreground">清洗、排序、格式、条件格式、数据验证和冻结会被存下，下次可一键套用到同样结构的表。</div>
          <input
            autoFocus
            value={name}
            maxLength={40}
            placeholder="配方名称，如：月度销售清洗"
            className="h-7 rounded border bg-background px-2 outline-none focus:ring-1 focus:ring-ring"
            onChange={(e) => setName(e.target.value)}
            onKeyDown={(e) => {
              if (e.key === "Enter" && !e.nativeEvent.isComposing) void submit();
              else if (e.key === "Escape") setOpen(false);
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

type SheetInfo = ExcelPreview["sheets"][number];

/** Bottom sheet tabs: switch, add (+), rename (double-click), and a right-click menu. */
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
  /** `next`: the sheet to show afterwards. */
  onOp: (op: DraftOp, label: string, next?: string) => void;
}) {
  const [renaming, setRenaming] = useState<string | null>(null);
  const [menu, setMenu] = useState<{ x: number; y: number; name: string } | null>(null);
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
    if (name && name !== from) onOp({ kind: "renameSheet", sheet: from, name }, `重命名工作表「${from}」`, name);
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
    else if (action === "delete" && window.confirm(`删除工作表「${name}」？保存前可以撤销。`))
      onOp({ kind: "deleteSheet", sheet: name }, `删除工作表「${name}」`, name === active ? sheets[i === 0 ? 1 : i - 1]?.name : undefined);
  };

  return (
    <div className="flex shrink-0 items-center gap-0.5 overflow-x-auto border-t bg-muted/30 px-2 py-1">
      {sheets.map((s) =>
        renaming === s.name ? (
          <input
            key={s.name}
            autoFocus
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

function ReviewBar({
  entries,
  diff,
  busy,
  onAccept,
  onReject,
}: {
  entries: ExcelPreview["draft"]["entries"];
  diff: ExcelPreview["diff"];
  busy: boolean;
  onAccept: () => void;
  onReject: (entryId?: string) => void;
}) {
  const stats = diff
    ? [
        diff.changedCount && `修改 ${diff.changedCount.toLocaleString()} 个单元格`,
        diff.addedRows.length && `新增 ${diff.addedRows.length} 行`,
        diff.removedRowCount && `删除 ${diff.removedRowCount} 行`,
        diff.addedCols.length && `新增 ${diff.addedCols.length} 列`,
        diff.removedColCount && `删除 ${diff.removedColCount} 列`,
      ].filter(Boolean)
    : [];
  return (
    <div className="shrink-0 border-b bg-amber-500/10 px-3 py-2">
      <div className="flex items-center gap-2">
        <Sparkles className="size-4 shrink-0 text-amber-600" />
        <div className="min-w-0 flex-1">
          <div className="truncate text-sm font-medium">AI 提议的修改</div>
          <div className="truncate text-xs text-muted-foreground">
            {stats.length ? stats.join("，") : "当前工作表没有变化（可能在其他工作表）"}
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
      <div className="mt-1 flex gap-3 pl-6 text-[11px] text-muted-foreground">
        <Legend className="bg-amber-500/40" label="修改" />
        <Legend className="bg-green-500/40" label="新增" />
        <Legend className="bg-red-500/30" label="删除" />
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
