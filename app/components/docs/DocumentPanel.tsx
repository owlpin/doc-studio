import { ChevronRight, Download, FileInput, FileQuestion, FolderSearch, FileSpreadsheet, FileType2, FolderOpen, GitCompare, Loader2, MessageCircleQuestion, Plus, Settings, Trash2 } from "lucide-react";
import { memo, useEffect, useMemo, useRef, useState } from "react";
import { Button } from "@/components/ui/button";
import { Tooltip, TooltipContent, TooltipTrigger } from "@/components/ui/tooltip";
import type { DraftSummary } from "@/hooks/useDocs";
import { bridge, type DocMeta } from "@/lib/bridge";
import { isMac, MOD } from "@/lib/keys";
import { cn } from "@/lib/utils";
import { ContextMenu, DropdownMenu } from "radix-ui";
import type { Activity } from "@/lib/background-sessions";
import { DOC_DRAG_TYPE } from "@/lib/mentions";
import { UpdateButton } from "@/components/update/UpdateButton";
import { derivedTime, shortDerivedName, stripKindPrefix } from "@/lib/derived-label";
import { docIcon } from "./docIcon";
import { FileName } from "./FileName";
import type { BlankKind } from "./NewDocDialog";


/** Root ids whose derived versions the user folded away (survives restarts). */
const COLLAPSED_KEY = "doc-studio.collapsedGroups";
function readCollapsed(): Set<string> {
  try {
    const raw = JSON.parse(localStorage.getItem(COLLAPSED_KEY) ?? "[]");
    return new Set(Array.isArray(raw) ? raw.filter((x): x is string => typeof x === "string") : []);
  } catch {
    return new Set();
  }
}
function writeCollapsed(ids: Set<string>) {
  try {
    localStorage.setItem(COLLAPSED_KEY, JSON.stringify([...ids]));
  } catch {
    // Storage unavailable: folding just won't persist.
  }
}

type Draft = { changes: number; pending: number };
/** One dot for a folded group: its own draft plus every hidden version's. */
function sumDrafts(list: (Draft | undefined)[]): Draft | undefined {
  const present = list.filter((d): d is Draft => !!d);
  if (present.length === 0) return undefined;
  return present.reduce((a, d) => ({ changes: a.changes + d.changes, pending: a.pending + d.pending }), { changes: 0, pending: 0 });
}

type Props = {
  docs: DocMeta[];
  drafts: DraftSummary;
  activeId: string | null;
  onSelect: (id: string) => void;
  onImport: () => void;
  /** Start creating a blank document (asks for its name). */
  onNew: (kind: BlankKind) => void;
  onRemove: (doc: DocMeta) => void;
  onSettings: () => void;
  /** Compare a version with the one it was derived from (side by side). */
  onCompare?: (doc: DocMeta, parentId: string) => void;
  /** Document groups (by rootId) whose conversation works, or waits on the user, off screen. */
  activity?: Record<string, Activity>;
  /** Right-click actions on a file. */
  actions?: RowActions;
};

/** What a file's right-click menu (and its hover buttons) can do. */
export type RowActions = {
  saveAs: (doc: DocMeta) => void;
  duplicate: (doc: DocMeta) => void;
  /** 独立为文件: a derived file becomes a file of its own, with its own conversation. */
  detach: (doc: DocMeta) => void;
  /** Show the message of this conversation that made the derived file. */
  locate: (doc: DocMeta) => void;
};

/** What kind of derived file it is, from the tool that made it (a short tag in the list). */
export function derivedKind(doc: DocMeta): string | undefined {
  if (doc.source.kind !== "derived") return undefined;
  switch (doc.source.tool) {
    case "report_generate":
      return "报告";
    case "excel_write":
      return /^按「/.test(doc.source.summary) ? "拆分" : "表格";
    case "word_create":
      return "文档";
    case "excel_chart":
      return "图表";
    case "version":
      return "版本副本";
    case "copy":
      return "副本";
    case "draft":
      return "编辑";
    case "client":
      return "客户端编辑";
    default:
      return undefined;
  }
}

/** Derived files made by the AI in a conversation (what 定位到对话 can find). */
const AI_TOOLS = new Set(["report_generate", "excel_write", "word_create", "excel_chart"]);

/** Files, each with the files its conversation made nested underneath (by rootId). */
function DocumentPanelImpl({ docs, drafts, activeId, onSelect, onImport, onNew, onRemove, onSettings, onCompare, activity, actions }: Props) {
  const groups = useMemo(() => {
    const ids = new Set(docs.map((d) => d.id));
    const roots = docs.filter((d) => d.rootId === d.id || !ids.has(d.rootId));
    return roots.map((root) => ({ root, children: docs.filter((d) => d.rootId === root.id && d.id !== root.id) })).reverse(); // newest imports first
  }, [docs]);

  // Menu ⌘O and 新建文档…: "new" opens the format menu below rather than guessing a format.
  const [newOpen, setNewOpen] = useState(false);
  const importRef = useRef(onImport);
  importRef.current = onImport;
  useEffect(
    () =>
      bridge?.onMenuCommand((cmd) => {
        if (cmd === "import") importRef.current();
        else if (cmd === "newDoc") setNewOpen(true);
      }),
    [],
  );

  const [collapsed, setCollapsed] = useState(readCollapsed);
  const setGroupOpen = (rootId: string, open: boolean) =>
    setCollapsed((prev) => {
      if (prev.has(rootId) !== open) return prev;
      const next = new Set(prev);
      if (open) next.delete(rootId);
      else next.add(rootId);
      writeCollapsed(next);
      return next;
    });

  // Unfold a group when the open document is one of its hidden versions, or when it gains a new version.
  // Only on a change, so folding the open document's own group sticks.
  const seen = useRef<{ children: Map<string, number>; activeId: string | null } | null>(null);
  useEffect(() => {
    const prev = seen.current;
    const children = new Map<string, number>();
    for (const g of groups) {
      children.set(g.root.id, g.children.length);
      const grew = prev !== null && g.children.length > (prev.children.get(g.root.id) ?? 0);
      const openedHere = activeId !== prev?.activeId && g.children.some((c) => c.id === activeId);
      if (grew || openedHere) setGroupOpen(g.root.id, true);
    }
    seen.current = { children, activeId };
  }, [groups, activeId]);

  return (
    <aside className="flex min-w-0 flex-1 flex-col bg-muted/60">
      {/* Top row is the window title bar on macOS: traffic lights sit at its left, the row drags the window. */}
      <div className={cn("flex h-13 shrink-0 items-center justify-end pr-3", isMac ? "pl-20 [-webkit-app-region:drag]" : "pl-3")}>
        <div data-tour="docs-actions" className="flex items-center gap-0.5 [-webkit-app-region:no-drag]">
          <Tooltip>
            <TooltipTrigger asChild>
              <Button variant="ghost" size="icon-sm" onClick={onImport} disabled={!bridge} aria-label="导入文件">
                <FileInput />
              </Button>
            </TooltipTrigger>
            <TooltipContent>导入文件（{MOD}O，也可拖入窗口）</TooltipContent>
          </Tooltip>
          <DropdownMenu.Root open={newOpen} onOpenChange={setNewOpen}>
            <Tooltip>
              <TooltipTrigger asChild>
                <DropdownMenu.Trigger asChild>
                  <Button variant="ghost" size="icon-sm" disabled={!bridge} aria-label="新建文档">
                    <Plus />
                  </Button>
                </DropdownMenu.Trigger>
              </TooltipTrigger>
              <TooltipContent>新建文档</TooltipContent>
            </Tooltip>
            <DropdownMenu.Portal>
              <DropdownMenu.Content
                align="end"
                sideOffset={4}
                className="z-50 min-w-44 rounded-md border bg-popover p-1 text-sm text-popover-foreground shadow-md"
              >
                <MenuItem icon={<FileType2 className="text-blue-600" />} label="新建 Word 文档" onSelect={() => onNew("word")} />
                <MenuItem icon={<FileSpreadsheet className="text-green-600" />} label="新建 Excel 表格" onSelect={() => onNew("excel")} />
              </DropdownMenu.Content>
            </DropdownMenu.Portal>
          </DropdownMenu.Root>
        </div>
      </div>

      <div className="px-4 pt-1 pb-4 text-base font-semibold">Doc Studio</div>
      <div className="px-4 pb-1.5 text-xs font-medium tracking-wide text-muted-foreground">文档</div>

      <div data-tour="doc-list" className="min-h-0 flex-1 overflow-y-auto px-2 pb-2">
        {groups.length === 0 && (
          <div className="mt-2 grid gap-1.5">
            {(
              [
                [<FileType2 key="w" className="size-4 text-blue-600" />, "新建 Word 文档", () => onNew("word")],
                [<FileSpreadsheet key="x" className="size-4 text-green-600" />, "新建 Excel 表格", () => onNew("excel")],
                [<FileInput key="i" className="size-4" />, "导入 Excel / CSV / Word", onImport],
              ] as const
            ).map(([icon, label, run]) => (
              <button
                key={label}
                type="button"
                onClick={run}
                disabled={!bridge}
                className="flex w-full items-center gap-2 rounded-lg border border-dashed px-3 py-2.5 text-xs text-muted-foreground hover:bg-accent/50 hover:text-foreground"
              >
                {icon}
                {label}
              </button>
            ))}
          </div>
        )}
        {groups.map(({ root, children }) => {
          const open = children.length > 0 && !collapsed.has(root.id);
          return (
            <div key={root.id} className="mb-1">
              <DocRow
                doc={root}
                draft={children.length > 0 && !open ? sumDrafts([root, ...children].map((d) => drafts[d.id])) : drafts[root.id]}
                active={root.id === activeId}
                activity={activity?.[root.rootId]}
                onSelect={onSelect}
                onRemove={onRemove}
                actions={actions}
                fold={children.length > 0 ? { open, count: children.length, toggle: () => setGroupOpen(root.id, !open) } : null}
              />
              {open && (
                <div className="ml-8 border-l pl-1.5">
                  {children.map((d) => (
                    <DocRow
                      key={d.id}
                      doc={d}
                      draft={drafts[d.id]}
                      active={d.id === activeId}
                      onSelect={onSelect}
                      onRemove={onRemove}
                      actions={actions}
                      onCompare={onCompare && compareParent(d, docs) ? () => onCompare(d, compareParent(d, docs)!) : undefined}
                      child
                      parentName={root.name}
                    />
                  ))}
                </div>
              )}
            </div>
          );
        })}
      </div>

      <UpdateButton />
      <div data-tour="settings" className="flex items-center gap-1 border-t p-2">
        <Button variant="ghost" size="sm" className="flex-1 justify-start text-muted-foreground" onClick={onSettings}>
          <Settings /> 设置
          <kbd className="ml-auto text-[10px] text-muted-foreground/70">{bridge?.platform === "darwin" ? "⌘," : "Ctrl+,"}</kbd>
        </Button>
        <Tooltip>
          <TooltipTrigger asChild>
            <Button variant="ghost" size="icon-sm" disabled={!bridge} onClick={() => void bridge?.revealWorkspace()}>
              <FolderOpen />
            </Button>
          </TooltipTrigger>
          <TooltipContent>打开工作区文件夹</TooltipContent>
        </Tooltip>
      </div>
    </aside>
  );
}

function DocRow(props: Parameters<typeof DocRowBody>[0] & { actions?: RowActions }) {
  const { doc, child, actions, onRemove } = props;
  if (!actions || doc.backupOf) return <DocRowBody {...props} />;
  const canCopy = doc.format === "word" || doc.format === "excel" || doc.format === "report";
  const madeByAI = doc.source.kind === "derived" && AI_TOOLS.has(doc.source.tool);
  return (
    <ContextMenu.Root>
      <ContextMenu.Trigger asChild>
        <div>
          <DocRowBody {...props} onSaveAs={doc.link ? undefined : () => actions.saveAs(doc)} />
        </div>
      </ContextMenu.Trigger>
      <ContextMenu.Portal>
        <ContextMenu.Content className="z-50 min-w-44 rounded-md border bg-popover p-1 text-sm text-popover-foreground shadow-md">
          {child && madeByAI && <RowItem label="定位到对话" hint="生成它的那条消息" onSelect={() => actions.locate(doc)} />}
          {child && <RowItem label="独立为文件" hint="有自己的对话" onSelect={() => actions.detach(doc)} />}
          {child && <ContextMenu.Separator className="my-1 h-px bg-border" />}
          <RowItem label={doc.link ? "另存为…" : "保存到电脑…"} onSelect={() => actions.saveAs(doc)} />
          {canCopy && <RowItem label="创建副本" onSelect={() => actions.duplicate(doc)} />}
          <ContextMenu.Separator className="my-1 h-px bg-border" />
          <RowItem label="从列表移除" danger onSelect={() => onRemove(doc)} />
        </ContextMenu.Content>
      </ContextMenu.Portal>
    </ContextMenu.Root>
  );
}

function RowItem({ label, hint, danger, onSelect }: { label: string; hint?: string; danger?: boolean; onSelect: () => void }) {
  return (
    <ContextMenu.Item
      onSelect={onSelect}
      className={cn("flex cursor-default items-center gap-3 rounded-sm px-2 py-1.5 outline-none select-none data-[highlighted]:bg-accent", danger && "text-destructive")}
    >
      <span className="flex-1">{label}</span>
      {hint && <span className="text-xs text-muted-foreground">{hint}</span>}
    </ContextMenu.Item>
  );
}

function DocRowBody({
  doc,
  active,
  child,
  parentName,
  onSelect,
  onRemove,
  onCompare,
  onSaveAs,
  draft,
  activity,
  fold,
}: {
  doc: DocMeta;
  draft?: { changes: number; pending: number };
  /** Its group's conversation, when working or waiting off screen. */
  activity?: Activity;
  active: boolean;
  child?: boolean;
  /** A derived file's original: its row shows only what differs from that name. */
  parentName?: string;
  onSelect: (id: string) => void;
  onRemove: (doc: DocMeta) => void;
  onCompare?: () => void;
  /** 保存到电脑 (a file that lives only in the app). */
  onSaveAs?: () => void;
  /** Root rows only: null when it has no derived files to fold, so the icon still lines up. */
  fold?: { open: boolean; count: number; toggle: () => void } | null;
}) {
  const { Icon, color } = docIcon(doc.format);
  const fullSummary = doc.source.kind === "derived" ? doc.source.summary : undefined;
  const kind = child ? derivedKind(doc) : undefined;
  // Only derived files under their original say what made them; a file of its own reads like any other
  // (what made it stays in the tooltip). A client edit's summary just repeats its tag.
  const summary = child && fullSummary && doc.source.kind === "derived" && doc.source.tool !== "client" ? stripKindPrefix(fullSummary, kind) : undefined;
  const name = child && parentName ? shortDerivedName(doc.name, parentName) : doc.name;
  const made = child ? derivedTime(doc.createdAt) : "";
  const missing = Boolean(doc.link?.missing);
  const fail = (e: Error) => window.alert(e.message.replace(/^Error invoking remote method '[^']+': (Error: )?/, ""));
  return (
    <div
      role="button"
      tabIndex={0}
      onClick={() => onSelect(doc.id)}
      onKeyDown={(e) => e.key === "Enter" && onSelect(doc.id)}
      // A document with derived files folds / unfolds them.
      onDoubleClick={() => fold?.toggle()}
      draggable
      onDragStart={(e) => {
        e.dataTransfer.setData(DOC_DRAG_TYPE, doc.id);
        e.dataTransfer.setData("text/plain", `@${doc.name} `);
        e.dataTransfer.effectAllowed = "copy";
      }}
      className={cn("group flex cursor-default items-start gap-2 rounded-md px-2 py-1.5 text-sm hover:bg-foreground/5", active && "bg-foreground/[0.07]")}
      title={child ? [doc.name, fullSummary, made].filter(Boolean).join("\n") : fullSummary ? `${doc.name}\n${fullSummary}` : (doc.link ? (missing ? `找不到原文件：${doc.link.path}` : doc.link.path) : doc.name)}
    >
      {fold !== undefined && (
        <span className="-mr-1 -ml-1 flex size-5 shrink-0 items-center justify-center">
          {fold && (
            <button
              type="button"
              aria-label={fold.open ? "收起衍生文件" : "展开衍生文件"}
              aria-expanded={fold.open}
              title={fold.open ? "收起衍生文件" : `展开 ${fold.count} 个 AI 衍生文件`}
              onClick={(e) => {
                e.stopPropagation();
                fold.toggle();
              }}
              onDoubleClick={(e) => e.stopPropagation()}
              className="flex size-5 items-center justify-center rounded text-muted-foreground hover:bg-foreground/10 hover:text-foreground"
            >
              <ChevronRight className={cn("size-3.5 transition-transform", fold.open && "rotate-90")} />
            </button>
          )}
        </span>
      )}
      <Icon className={cn("mt-0.5 size-4 shrink-0", color, child && "size-3.5")} />
      <div className="min-w-0 flex-1">
        <div className="flex min-w-0 items-center gap-1.5">
          <FileName name={name} className={cn(child && "text-xs", missing && "text-muted-foreground line-through")} />
          {missing && (
            <span className="flex shrink-0 items-center gap-0.5 rounded bg-amber-500/15 px-1 text-[10px] leading-4 text-amber-700 dark:text-amber-400">
              <FileQuestion className="size-3" />
              找不到原文件
            </span>
          )}
          {fold && !fold.open && (
            <span className="shrink-0 rounded bg-foreground/[0.06] px-1 text-[10px] leading-4 text-muted-foreground" title={`${fold.count} 个 AI 衍生文件已收起`}>
              {fold.count} 个衍生
            </span>
          )}
          {draft && (
            <span
              className={cn("size-1.5 shrink-0 rounded-full", draft.pending ? "bg-amber-500" : "bg-sky-500")}
              title={draft.pending ? `${draft.pending} 处 AI 修改待确认` : "正在保存修改…"}
            />
          )}
          {activity === "busy" && (
            <span className="ml-auto flex shrink-0 items-center" title="这个文档的对话正在后台处理">
              <Loader2 className="size-3.5 animate-spin text-muted-foreground" />
            </span>
          )}
          {activity === "waiting" && (
            <span className="ml-auto flex shrink-0 items-center" title="这个文档的对话在等你确认或回答">
              <MessageCircleQuestion className="size-3.5 text-amber-500" />
            </span>
          )}
        </div>
        {(summary || kind || made) && (
          <div className="flex min-w-0 items-center gap-1 text-[11px] text-muted-foreground">
            {kind && <span className="shrink-0 rounded bg-foreground/[0.06] px-1 leading-4">{kind}</span>}
            {summary && <span className="truncate">{summary}</span>}
            {made && <span className="ml-auto shrink-0 pl-1 tabular-nums text-muted-foreground/70">{made}</span>}
          </div>
        )}
      </div>
      {doc.link && (
        <button
          type="button"
          aria-label={missing ? "重新定位原文件" : "在文件夹中显示"}
          title={missing ? "重新定位原文件…" : "在文件夹中显示原文件"}
          onClick={(e) => {
            e.stopPropagation();
            if (missing) void bridge?.relocate(doc.id).catch(fail);
            else void bridge?.revealOriginal(doc.id).catch(fail);
          }}
          className={cn("shrink-0 rounded p-0.5 text-muted-foreground hover:text-foreground", missing ? "text-amber-600" : "invisible group-hover:visible")}
        >
          <FolderSearch className="size-3.5" />
        </button>
      )}
      {onSaveAs && (
        <button
          type="button"
          aria-label="保存到电脑"
          title="只在 Doc Studio 里，保存到电脑上…"
          onClick={(e) => {
            e.stopPropagation();
            onSaveAs();
          }}
          className="invisible shrink-0 rounded p-0.5 text-muted-foreground group-hover:visible hover:text-foreground"
        >
          <Download className="size-3.5" />
        </button>
      )}
      {onCompare && (
        <button
          type="button"
          aria-label="与来源文件对比"
          title="与来源文件对比"
          onClick={(e) => {
            e.stopPropagation();
            onCompare();
          }}
          className="invisible shrink-0 rounded p-0.5 text-muted-foreground group-hover:visible hover:text-foreground"
        >
          <GitCompare className="size-3.5" />
        </button>
      )}
      <button
        type="button"
        aria-label="从工作区移除"
        onClick={(e) => {
          e.stopPropagation();
          onRemove(doc);
        }}
        className="invisible shrink-0 rounded p-0.5 text-muted-foreground group-hover:visible hover:text-destructive"
      >
        <Trash2 className="size-3.5" />
      </button>
    </div>
  );
}

function MenuItem({ icon, label, onSelect }: { icon: React.ReactNode; label: string; onSelect: () => void }) {
  return (
    <DropdownMenu.Item
      onSelect={onSelect}
      className="flex cursor-default items-center gap-2 rounded-sm px-2 py-1.5 outline-none select-none data-[highlighted]:bg-accent [&_svg]:size-4"
    >
      {icon}
      <span>{label}</span>
    </DropdownMenu.Item>
  );
}

/** The version `doc` was derived from, when it is a comparable Word/Excel document still in the workspace. */
function compareParent(doc: DocMeta, docs: DocMeta[]): string | undefined {
  if (doc.source.kind !== "derived" || (doc.format !== "word" && doc.format !== "excel")) return undefined;
  return doc.source.parentIds.find((id) => docs.some((d) => d.id === id && d.format === doc.format));
}

/** Memoized: App re-renders on every streamed token; this only needs to when its props change. */
export const DocumentPanel = memo(DocumentPanelImpl);
