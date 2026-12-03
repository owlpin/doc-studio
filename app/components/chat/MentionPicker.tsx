import { FolderOpen } from "lucide-react";
import { useEffect, useRef } from "react";
import type { DocMeta } from "@/lib/bridge";
import type { MentionRow } from "@/lib/mentions";
import { cn } from "@/lib/utils";
import { shortDerivedName } from "@/lib/derived-label";
import { docIcon } from "../docs/docIcon";
import { FileName } from "../docs/FileName";

/**
 * The list shown while typing `@…` in the chat input: workspace documents grouped like the
 * document panel (versions indented under their original), plus a file from the computer.
 * Keyboard handling stays in the input; `index` is the highlighted row (`rows.length` is the
 * computer row).
 */
export function MentionPicker({
  rows,
  index,
  onHover,
  onPick,
  onImport,
}: {
  rows: MentionRow<DocMeta>[];
  index: number;
  onHover: (index: number) => void;
  onPick: (doc: DocMeta) => void;
  onImport: () => void;
}) {
  const list = useRef<HTMLDivElement>(null);
  useEffect(() => {
    list.current?.querySelector(`[data-index="${index}"]`)?.scrollIntoView({ block: "nearest" });
  }, [index]);
  const row = (i: number) =>
    cn("flex w-full min-w-0 items-center gap-2 rounded-md px-2 py-1.5 text-left text-sm", i === index && "bg-accent");
  return (
    <div
      className="absolute right-0 bottom-full left-0 z-30 mb-1.5 rounded-lg border bg-popover p-1 text-popover-foreground shadow-md"
      // Keep focus (and the caret) in the input.
      onMouseDown={(e) => e.preventDefault()}
    >
      <div className="px-2 pt-1 pb-1.5 text-[11px] text-muted-foreground">引用文件 · ↑↓ 选择，回车确认，Esc 取消</div>
      <div ref={list} className="max-h-72 overflow-y-auto">
        {rows.length === 0 && <div className="px-2 py-1.5 text-sm text-muted-foreground">没有匹配的文件</div>}
        {rows.map(({ doc: d, child, folded }, i) => {
          const { Icon, color } = docIcon(d.format);
          const fullSummary = d.source.kind === "derived" ? d.source.summary : undefined;
          // As in the document panel: only derived files under their original say what made them.
          const summary = child ? fullSummary : undefined;
          // Children follow their original's row: show only what tells them apart from it.
          const parent = child ? rows.slice(0, i).reverse().find((r) => !r.child)?.doc : undefined;
          const name = parent ? shortDerivedName(d.name, parent.name) : d.name;
          const button = (
            <button key={d.id} type="button" data-index={i} className={row(i)} onMouseEnter={() => onHover(i)} onClick={() => onPick(d)} title={[d.name, fullSummary].filter(Boolean).join("\n")}>
              <Icon className={cn("shrink-0", color, child ? "size-3.5" : "size-4")} />
              <FileName name={name} className={cn(child && "text-xs")} />
              {summary && <span className="ml-auto max-w-[45%] shrink-0 truncate pl-2 text-xs text-muted-foreground">{summary}</span>}
              {folded ? (
                <span className="ml-auto shrink-0 rounded bg-foreground/[0.06] px-1 text-[10px] leading-4 text-muted-foreground" title="输入名字可搜到衍生文件">
                  {folded} 个衍生
                </span>
              ) : null}
            </button>
          );
          // Versions sit under their original, as in the document panel.
          return child ? (
            <div key={d.id} className="ml-4 border-l pl-1.5">
              {button}
            </div>
          ) : (
            button
          );
        })}
        <div className="my-1 h-px bg-border" />
        <button type="button" data-index={rows.length} className={row(rows.length)} onMouseEnter={() => onHover(rows.length)} onClick={onImport}>
          <FolderOpen className="size-4 shrink-0 text-muted-foreground" />
          从电脑选择文件…
        </button>
      </div>
    </div>
  );
}
