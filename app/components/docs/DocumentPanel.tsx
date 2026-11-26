import { FileSpreadsheet, FolderOpen, Plus, Settings, Trash2 } from "lucide-react";
import { useMemo } from "react";
import { Button } from "@/components/ui/button";
import { Tooltip, TooltipContent, TooltipTrigger } from "@/components/ui/tooltip";
import type { DraftSummary } from "@/hooks/useDocs";
import { bridge, type DocMeta } from "@/lib/bridge";
import { cn } from "@/lib/utils";
import { ClientAppIcon, clientAppLabel, useClientApp } from "@/hooks/useClientApp";
import { docIcon } from "./docIcon";

type Props = {
  docs: DocMeta[];
  drafts: DraftSummary;
  activeId: string | null;
  onSelect: (id: string) => void;
  onImport: () => void;
  onRemove: (doc: DocMeta) => void;
  onOpenExternal: (docId: string) => void;
  onSettings: () => void;
};

/** Imported originals with their derived versions nested underneath (lineage via rootId). */
export function DocumentPanel({ docs, drafts, activeId, onSelect, onImport, onRemove, onOpenExternal, onSettings }: Props) {
  const groups = useMemo(() => {
    const ids = new Set(docs.map((d) => d.id));
    const roots = docs.filter((d) => d.rootId === d.id || !ids.has(d.rootId));
    return roots
      .map((root) => ({ root, children: docs.filter((d) => d.rootId === root.id && d.id !== root.id) }))
      .reverse(); // newest imports first
  }, [docs]);

  return (
    <aside className="flex w-60 shrink-0 flex-col border-r bg-muted/20">
      <div className="flex h-11 items-center justify-between px-3">
        <span className="text-xs font-medium tracking-wide text-muted-foreground">文档</span>
        <Tooltip>
          <TooltipTrigger asChild>
            <Button variant="ghost" size="icon-sm" onClick={onImport} disabled={!bridge}>
              <Plus />
            </Button>
          </TooltipTrigger>
          <TooltipContent>导入文件（也可拖入窗口）</TooltipContent>
        </Tooltip>
      </div>

      <div className="min-h-0 flex-1 overflow-y-auto px-2 pb-2">
        {groups.length === 0 && (
          <button
            type="button"
            onClick={onImport}
            disabled={!bridge}
            className="mt-2 flex w-full flex-col items-center gap-2 rounded-lg border border-dashed px-3 py-6 text-xs text-muted-foreground hover:bg-accent/50"
          >
            <FileSpreadsheet className="size-6 opacity-50" />
            导入 Excel / CSV / Word
          </button>
        )}
        {groups.map(({ root, children }) => (
          <div key={root.id} className="mb-1">
            <DocRow doc={root} draft={drafts[root.id]} active={root.id === activeId} onSelect={onSelect} onRemove={onRemove} onOpenExternal={onOpenExternal} />
            {children.length > 0 && (
              <div className="ml-3 border-l pl-1.5">
                {children.map((d) => (
                  <DocRow key={d.id} doc={d} draft={drafts[d.id]} active={d.id === activeId} onSelect={onSelect} onRemove={onRemove} onOpenExternal={onOpenExternal} child />
                ))}
              </div>
            )}
          </div>
        ))}
      </div>

      <div className="flex items-center gap-1 border-t p-2">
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

function DocRow({
  doc,
  active,
  child,
  onSelect,
  onRemove,
  onOpenExternal,
  draft,
}: {
  doc: DocMeta;
  draft?: { changes: number; pending: number };
  active: boolean;
  child?: boolean;
  onSelect: (id: string) => void;
  onRemove: (doc: DocMeta) => void;
  onOpenExternal: (docId: string) => void;
}) {
  const { Icon, color } = docIcon(doc.format);
  const clientApp = useClientApp(doc);
  const summary = doc.source.kind === "derived" ? doc.source.summary : undefined;
  return (
    <div
      role="button"
      tabIndex={0}
      onClick={() => onSelect(doc.id)}
      onKeyDown={(e) => e.key === "Enter" && onSelect(doc.id)}
      onDoubleClick={() => onOpenExternal(doc.id)}
      className={cn(
        "group flex cursor-default items-start gap-2 rounded-md px-2 py-1.5 text-sm hover:bg-accent",
        active && "bg-accent",
      )}
      title={summary ?? doc.name}
    >
      <Icon
        className={cn("mt-0.5 size-4 shrink-0", color, child && "size-3.5")}
      />
      <div className="min-w-0 flex-1">
        <div className="flex min-w-0 items-center gap-1.5">
          <span className={cn("truncate", child && "text-xs")}>{doc.name}</span>
          {draft && (
            <span
              className={cn("size-1.5 shrink-0 rounded-full", draft.pending ? "bg-amber-500" : "bg-sky-500")}
              title={draft.pending ? `${draft.pending} 处 AI 修改待确认` : `${draft.changes} 处未保存的修改`}
            />
          )}
        </div>
        {summary && <div className="line-clamp-1 text-[11px] text-muted-foreground">{summary}</div>}
      </div>
      <button
        type="button"
        aria-label="在客户端中打开"
        title={`${clientAppLabel(clientApp)} · 也可双击文档`}
        onClick={(e) => {
          e.stopPropagation();
          onOpenExternal(doc.id);
        }}
        className="invisible shrink-0 rounded p-0.5 text-muted-foreground group-hover:visible hover:text-foreground"
      >
        <ClientAppIcon app={clientApp} className="size-3.5" />
      </button>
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
