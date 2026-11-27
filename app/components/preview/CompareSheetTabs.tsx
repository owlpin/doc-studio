import type { ExcelCompare } from "@/lib/bridge";
import { cn } from "@/lib/utils";

/**
 * Sheet tabs of an Excel comparison, marking sheets added, removed or renamed. `active` and
 * `onSelect` use tab ids: names can repeat (a removed sheet and a new one with its name).
 */
export function CompareSheetTabs({ sheets, active, onSelect }: { sheets: ExcelCompare["sheets"]; active: string; onSelect: (id: string) => void }) {
  return (
    <div className="flex shrink-0 items-center gap-0.5 overflow-x-auto border-t bg-muted/30 px-2 py-1">
      {sheets.map((t) => (
        <button
          key={t.id}
          type="button"
          onClick={() => onSelect(t.id)}
          className={cn(
            "flex shrink-0 items-center gap-1 rounded px-2.5 py-1 text-xs text-muted-foreground hover:bg-accent",
            t.id === active && "bg-background font-medium text-foreground shadow-xs",
          )}
          title={t.left && t.right && t.left !== t.right ? `原名「${t.left}」` : undefined}
        >
          {t.name}
          {t.left === null && <span className="rounded bg-green-500/15 px-1 text-[10px] text-green-700 dark:text-green-400">新增</span>}
          {t.right === null && <span className="rounded bg-red-500/15 px-1 text-[10px] text-red-700 dark:text-red-400">删除</span>}
          {t.hidden && <span className="rounded bg-muted px-1 text-[10px]">已隐藏</span>}
          {t.left && t.right && t.left !== t.right && <span className="rounded bg-sky-500/15 px-1 text-[10px] text-sky-700 dark:text-sky-400">改名</span>}
        </button>
      ))}
    </div>
  );
}
