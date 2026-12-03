import { FileInput, FileQuestion, FolderSearch, FolderOpen, Loader2, MessageCircleQuestion, Plus, Settings, Trash2 } from "lucide-react";
import { memo, useEffect, useMemo, useRef } from "react";
import { Button } from "@/components/ui/button";
import { Tooltip, TooltipContent, TooltipTrigger } from "@/components/ui/tooltip";
import type { DraftSummary } from "@/hooks/useDocs";
import { bridge, type DocMeta } from "@/lib/bridge";
import { isMac, MOD } from "@/lib/keys";
import { cn } from "@/lib/utils";
import { ContextMenu } from "radix-ui";
import type { Activity } from "@/lib/background-sessions";
import { DOC_DRAG_TYPE } from "@/lib/mentions";
import { UpdateButton } from "@/components/update/UpdateButton";
import { derivedTime, shortDerivedName, stripKindPrefix } from "@/lib/derived-label";
import { docIcon } from "./docIcon";
import { FileName } from "./FileName";


type Props = {
  docs: DocMeta[];
  drafts: DraftSummary;
  activeId: string | null;
  onSelect: (id: string) => void;
  onImport: () => void;
  /** A conversation of no file, to have the AI write a new one. */
  onNew: () => void;
  onRemove: (doc: DocMeta) => void;
  onSettings: () => void;
  /** Document groups (by rootId) whose conversation works, or waits on the user, off screen. */
  activity?: Record<string, Activity>;
  /** Right-click actions on a file. */
  actions?: RowActions;
  /** Double-click: open the file in Word/Excel/WPS. */
  onOpenInClient?: (id: string) => void;
};

/** What a file's right-click menu can do. */
export type RowActions = {
  saveAs: (doc: DocMeta) => void;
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
    case "excel_create":
      return "表格";
    case "excel_chart":
      return "图表";
    default:
      return undefined;
  }
}

/** Derived files made by the AI in a conversation (what 定位到对话 can find). */
const AI_TOOLS = new Set(["report_generate", "excel_write", "word_create", "excel_create", "excel_chart"]);

/** Files, each with the files its conversation made nested underneath (by rootId). */
function DocumentPanelImpl({ docs, drafts, activeId, onSelect, onImport, onNew, onRemove, onSettings, activity, actions, onOpenInClient }: Props) {
  const groups = useMemo(() => {
    const ids = new Set(docs.map((d) => d.id));
    const roots = docs.filter((d) => d.rootId === d.id || !ids.has(d.rootId));
    return roots.map((root) => ({ root, children: docs.filter((d) => d.rootId === root.id && d.id !== root.id) })).reverse(); // newest imports first
  }, [docs]);

  // Menu ⌘O and 让 AI 新写文件….
  const importRef = useRef(onImport);
  importRef.current = onImport;
  const newRef = useRef(onNew);
  newRef.current = onNew;
  useEffect(
    () =>
      bridge?.onMenuCommand((cmd) => {
        if (cmd === "import") importRef.current();
        else if (cmd === "newDoc") newRef.current();
      }),
    [],
  );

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
          <Tooltip>
            <TooltipTrigger asChild>
              <Button variant="ghost" size="icon-sm" onClick={onNew} aria-label="让 AI 新写一个文件">
                <Plus />
              </Button>
            </TooltipTrigger>
            <TooltipContent>让 AI 新写一个文件（不关联已有文档）</TooltipContent>
          </Tooltip>
        </div>
      </div>

      <div className="px-4 pt-1 pb-4 text-base font-semibold">Doc Studio</div>
      <div className="px-4 pb-1.5 text-xs font-medium tracking-wide text-muted-foreground">文档</div>

      <div data-tour="doc-list" className="min-h-0 flex-1 overflow-y-auto px-2 pb-2">
        {groups.length === 0 && (
          <div className="mt-2 grid gap-1.5">
            <button
              type="button"
              onClick={onImport}
              disabled={!bridge}
              className="flex w-full items-center gap-2 rounded-lg border border-dashed px-3 py-2.5 text-xs text-muted-foreground hover:bg-accent/50 hover:text-foreground"
            >
              <FileInput className="size-4" />
              导入 Excel / CSV / Word
            </button>
            <p className="px-1 text-[11px] leading-relaxed text-muted-foreground">也可以直接在右侧让 AI 新写一个表格或文档。</p>
          </div>
        )}
        {groups.map(({ root, children }) => (
          <div key={root.id} className="mb-1">
            <DocRow
              doc={root}
              draft={drafts[root.id]}
              active={root.id === activeId}
              activity={activity?.[root.rootId]}
              onSelect={onSelect}
              onOpenInClient={onOpenInClient}
              onRemove={onRemove}
              actions={actions}
            />
            {children.length > 0 && (
              <div className="ml-4 border-l pl-1.5">
                {children.map((d) => (
                  <DocRow
                    key={d.id}
                    doc={d}
                    draft={drafts[d.id]}
                    active={d.id === activeId}
                    onSelect={onSelect}
                    onOpenInClient={onOpenInClient}
                    onRemove={onRemove}
                    actions={actions}
                    child
                    parentName={root.name}
                  />
                ))}
              </div>
            )}
          </div>
        ))}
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
  const madeByAI = doc.source.kind === "derived" && AI_TOOLS.has(doc.source.tool);
  return (
    <ContextMenu.Root>
      <ContextMenu.Trigger asChild>
        <div>
          <DocRowBody {...props} />
        </div>
      </ContextMenu.Trigger>
      <ContextMenu.Portal>
        <ContextMenu.Content className="z-50 min-w-44 rounded-md border bg-popover p-1 text-sm text-popover-foreground shadow-md">
          {child && madeByAI && <RowItem label="定位到对话" hint="生成它的那条消息" onSelect={() => actions.locate(doc)} />}
          {child && madeByAI && <ContextMenu.Separator className="my-1 h-px bg-border" />}
          <RowItem label={doc.link ? "另存为…" : "保存到电脑…"} onSelect={() => actions.saveAs(doc)} />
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
  onOpenInClient,
  onRemove,
  draft,
  activity,
}: {
  doc: DocMeta;
  draft?: { changes: number };
  /** Its group's conversation, when working or waiting off screen. */
  activity?: Activity;
  active: boolean;
  child?: boolean;
  /** A derived file's original: its row shows only what differs from that name. */
  parentName?: string;
  onSelect: (id: string) => void;
  onOpenInClient?: (id: string) => void;
  onRemove: (doc: DocMeta) => void;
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
      // Open it in Word/Excel/WPS (a history entry has no file of its own to open).
      onDoubleClick={() => !doc.backupOf && onOpenInClient?.(doc.id)}
      draggable
      onDragStart={(e) => {
        e.dataTransfer.setData(DOC_DRAG_TYPE, doc.id);
        e.dataTransfer.setData("text/plain", `@${doc.name} `);
        e.dataTransfer.effectAllowed = "copy";
      }}
      className={cn("group flex cursor-default select-none items-start gap-2 rounded-md px-2 py-1.5 text-sm hover:bg-foreground/5", active && "bg-foreground/[0.07]")}
      title={child ? [doc.name, fullSummary, made].filter(Boolean).join("\n") : fullSummary ? `${doc.name}\n${fullSummary}` : (doc.link ? (missing ? `找不到原文件：${doc.link.path}` : doc.link.path) : doc.name)}
    >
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
          {!missing && doc.link?.outsideChanged ? (
            <span className="shrink-0 rounded bg-amber-500/15 px-1 text-[10px] leading-4 text-amber-700 dark:text-amber-400" title="电脑上的原文件在别处被修改过，和副本不一致">
              原文件已变
            </span>
          ) : (
            !missing &&
            doc.link?.unsaved &&
            !draft && <span className="size-1.5 shrink-0 rounded-full bg-foreground/40" title="有修改还没保存到电脑上的原文件" />
          )}
          {draft && <span className="size-1.5 shrink-0 rounded-full bg-sky-500" title="正在保存修改…" />}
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

/** Memoized: App re-renders on every streamed token; this only needs to when its props change. */
export const DocumentPanel = memo(DocumentPanelImpl);
