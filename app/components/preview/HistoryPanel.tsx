import { Bookmark, BookmarkPlus, GitCompare, History, X } from "lucide-react";
import { Button } from "@/components/ui/button";
import type { DocMeta } from "@/lib/bridge";
import { cn } from "@/lib/utils";

/** A history entry being looked at: what that change did, or that change's "before" against now. */
export type HistorySelection = { id: string; mode: "change" | "current" };

type Change = NonNullable<DocMeta["change"]>;

/** Who or what made a change, as a short tag. */
function source(change: Change | undefined): { label: string; className: string } {
  switch (change?.kind) {
    case "edit":
      return change.author === "user" ? { label: "手动", className: "bg-foreground/[0.06] text-muted-foreground" } : { label: "AI", className: "bg-violet-500/15 text-violet-700 dark:text-violet-300" };
    case "client":
      return { label: "客户端", className: "bg-sky-500/15 text-sky-700 dark:text-sky-300" };
    case "original":
      return { label: "原文件", className: "bg-sky-500/15 text-sky-700 dark:text-sky-300" };
    case "restore":
      return { label: "恢复", className: "bg-amber-500/15 text-amber-700 dark:text-amber-400" };
    case "undo":
      return { label: "撤销", className: "bg-amber-500/15 text-amber-700 dark:text-amber-400" };
    case "redo":
      return { label: "重做", className: "bg-amber-500/15 text-amber-700 dark:text-amber-400" };
    case "mark":
      return { label: "标记", className: "bg-emerald-500/15 text-emerald-700 dark:text-emerald-400" };
    default:
      return { label: "保存", className: "bg-foreground/[0.06] text-muted-foreground" };
  }
}

/** When the change was made ("12/3 14:20"). */
export function changeTime(entry: DocMeta): string {
  return new Date(entry.change?.at ?? entry.createdAt).toLocaleString(undefined, { month: "numeric", day: "numeric", hour: "2-digit", minute: "2-digit" });
}

/** A named snapshot (标记此刻), not a change. */
export const isMark = (entry: DocMeta) => entry.change?.kind === "mark";

/** What the change did, in a few words. */
export function changeSummary(entry: DocMeta): string {
  return entry.change?.summary || (entry.change?.kind === "client" ? "在客户端中修改" : "保存");
}

/**
 * The document's history, newest first: every change is saved as it is made, and each entry is the
 * content just before one change (see DocumentStore.overwrite). Picking an entry compares that change's
 * before and after. A mark (标记此刻) is the content at that moment, compared with the current content.
 */
export function HistoryPanel({
  entries,
  selected,
  onSelect,
  onMark,
  onClose,
}: {
  /** The document's backups, newest first. */
  entries: DocMeta[];
  selected: HistorySelection | null;
  onSelect: (sel: HistorySelection | null) => void;
  /** 标记此刻 (absent while it can't be done). */
  onMark?: () => void;
  onClose: () => void;
}) {
  return (
    <aside className="flex w-64 shrink-0 flex-col border-l bg-muted/30">
      <div className="flex h-9 shrink-0 items-center gap-1.5 border-b pr-1 pl-3 text-xs font-medium">
        <History className="size-3.5 text-muted-foreground" />
        <span className="flex-1">历史记录</span>
        <Button variant="ghost" size="icon-xs" aria-label="标记此刻" title="标记此刻：给当前内容起个名字，一直保留" disabled={!onMark} onClick={onMark}>
          <BookmarkPlus />
        </Button>
        <Button variant="ghost" size="icon-xs" aria-label="关闭历史记录" onClick={onClose}>
          <X />
        </Button>
      </div>
      <div className="min-h-0 flex-1 overflow-y-auto p-1.5">
        <button
          type="button"
          onClick={() => onSelect(null)}
          className={cn("flex w-full items-center gap-2 rounded-md px-2 py-1.5 text-left text-xs hover:bg-accent", !selected && "bg-accent font-medium")}
        >
          <span className="size-1.5 shrink-0 rounded-full bg-primary" />
          当前内容
        </button>
        {entries.length === 0 && (
          <p className="px-2 py-3 text-xs leading-relaxed text-muted-foreground">
            还没有修改记录。每次修改都会自动保存，并在这里记一条，点开可以看到改了什么。想留住某个时刻的内容，点上方的「标记此刻」。
          </p>
        )}
        {entries.map((e) => {
          const tag = source(e.change);
          const active = selected?.id === e.id;
          const mark = isMark(e);
          // A mark has no "before / after": it is compared with the current content.
          const pick = () => onSelect({ id: e.id, mode: mark ? "current" : "change" });
          return (
            <div
              key={e.id}
              role="button"
              tabIndex={0}
              onClick={pick}
              onKeyDown={(ev) => {
                if (ev.key === "Enter" || ev.key === " ") {
                  ev.preventDefault();
                  pick();
                }
              }}
              className={cn("group relative mt-0.5 cursor-default rounded-md px-2 py-1.5 outline-none hover:bg-accent focus-visible:ring-1 focus-visible:ring-ring", active && "bg-accent")}
            >
              <div className="flex items-center gap-1.5 text-[11px] text-muted-foreground">
                <span className={cn("rounded px-1 leading-4", tag.className)}>{tag.label}</span>
                <span>{changeTime(e)}</span>
                {active && selected.mode === "current" && <span className="ml-auto">与当前对比</span>}
              </div>
              <div className={cn("mt-0.5 line-clamp-2 text-xs", (active || mark) && "font-medium")} title={changeSummary(e)}>
                {mark && <Bookmark className="mr-1 inline size-3 -translate-y-px text-emerald-600" />}
                {changeSummary(e)}
              </div>
              {!mark && (
              <button
                type="button"
                title="这次修改之前的内容与当前对比"
                aria-label="与当前对比"
                onClick={(ev) => {
                  ev.stopPropagation();
                  onSelect({ id: e.id, mode: "current" });
                }}
                className="absolute top-1 right-1 hidden rounded p-0.5 text-muted-foreground group-hover:block hover:bg-foreground/10 hover:text-foreground"
              >
                <GitCompare className="size-3.5" />
              </button>
              )}
            </div>
          );
        })}
      </div>
    </aside>
  );
}
