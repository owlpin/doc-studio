import { ChevronDown, ChevronUp, Maximize2, Minimize2, Rows3, X } from "lucide-react";
import { Button } from "@/components/ui/button";
import { Tooltip, TooltipContent, TooltipTrigger } from "@/components/ui/tooltip";
import { bridge } from "@/lib/bridge";

const isMac = bridge ? bridge.platform === "darwin" : /mac/i.test(navigator.platform);
const ALT = isMac ? "⌥" : "Alt+";

/** Bar above a side-by-side comparison: what changed, change navigation, back to inline / close. */
export function DiffToolbar({
  stats,
  index,
  total,
  note,
  onPrev,
  onNext,
  onInline,
  onClose,
  extra,
  maximized,
  onToggleMax,
}: {
  stats: string[];
  /** Current change (0-based), -1 before the first jump. */
  index: number;
  total: number;
  /** Extra remark (e.g. approximate alignment). */
  note?: string;
  onPrev: () => void;
  onNext: () => void;
  /** Back to the inline view (drafts only). */
  onInline?: () => void;
  /** Leave the comparison (versions). */
  onClose?: () => void;
  /** Controls shown before the navigation (e.g. a view switch). */
  extra?: React.ReactNode;
  maximized?: boolean;
  onToggleMax?: () => void;
}) {
  return (
    <div className="flex h-9 shrink-0 items-center gap-2 border-b bg-muted/30 px-3 text-xs">
      <span className="min-w-0 flex-1 truncate text-muted-foreground" title={[...stats, note].filter(Boolean).join("，")}>
        {stats.length ? stats.join("，") : "两边内容相同"}
        {note && <span className="ml-2 text-amber-700 dark:text-amber-400">{note}</span>}
      </span>
      {extra}
      <span className="shrink-0 tabular-nums text-muted-foreground">{total ? `${index < 0 ? "–" : index + 1} / ${total}` : "0 处"}</span>
      <Tip label={`上一处改动（${ALT}↑）`}>
        <Button variant="ghost" size="icon-xs" disabled={!total} onClick={onPrev} aria-label="上一处改动">
          <ChevronUp />
        </Button>
      </Tip>
      <Tip label={`下一处改动（${ALT}↓）`}>
        <Button variant="ghost" size="icon-xs" disabled={!total} onClick={onNext} aria-label="下一处改动">
          <ChevronDown />
        </Button>
      </Tip>
      {onToggleMax && (
        <Tip label={maximized ? "还原（Esc）" : "放大对比，占满窗口"}>
          <Button variant="ghost" size="icon-xs" onClick={onToggleMax} aria-label={maximized ? "还原" : "放大对比"}>
            {maximized ? <Minimize2 /> : <Maximize2 />}
          </Button>
        </Tip>
      )}
      {onInline && (
        <Tip label="切换为内联视图">
          <Button variant="ghost" size="xs" onClick={onInline}>
            <Rows3 /> 内联
          </Button>
        </Tip>
      )}
      {onClose && (
        <Tip label="退出对比">
          <Button variant="ghost" size="icon-xs" onClick={onClose} aria-label="退出对比">
            <X />
          </Button>
        </Tip>
      )}
    </div>
  );
}

function Tip({ label, children }: { label: string; children: React.ReactNode }) {
  return (
    <Tooltip>
      <TooltipTrigger asChild>
        <span>{children}</span>
      </TooltipTrigger>
      <TooltipContent>{label}</TooltipContent>
    </Tooltip>
  );
}

/** Diagonal stripes for "nothing on this side" (as in VSCode's diff editor). */
export const FILLER_STYLE: React.CSSProperties = {
  backgroundImage: "repeating-linear-gradient(-45deg, transparent 0 6px, color-mix(in oklab, var(--border) 80%, transparent) 6px 7px)",
};
