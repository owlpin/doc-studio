import { FolderOpen } from "lucide-react";
import { useEffect, useRef } from "react";
import type { DocMeta } from "@/lib/bridge";
import { cn } from "@/lib/utils";
import { docIcon } from "../docs/docIcon";

/**
 * The list shown while typing `@…` in the chat input: workspace documents, plus importing one
 * from the computer. Keyboard handling stays in the input; `index` is the highlighted row
 * (`docs.length` is the import row).
 */
export function MentionPicker({
  docs,
  index,
  onHover,
  onPick,
  onImport,
}: {
  docs: DocMeta[];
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
        {docs.length === 0 && <div className="px-2 py-1.5 text-sm text-muted-foreground">没有匹配的文件</div>}
        {docs.map((d, i) => {
          const { Icon, color } = docIcon(d.format);
          const summary = d.source.kind === "derived" ? d.source.summary : undefined;
          return (
            <button key={d.id} type="button" data-index={i} className={row(i)} onMouseEnter={() => onHover(i)} onClick={() => onPick(d)}>
              <Icon className={cn("size-4 shrink-0", color)} />
              <span className="truncate">{d.name}</span>
              {summary && <span className="ml-auto max-w-[45%] shrink-0 truncate pl-2 text-xs text-muted-foreground">{summary}</span>}
            </button>
          );
        })}
        <div className="my-1 h-px bg-border" />
        <button type="button" data-index={docs.length} className={row(docs.length)} onMouseEnter={() => onHover(docs.length)} onClick={onImport}>
          <FolderOpen className="size-4 shrink-0 text-muted-foreground" />
          从电脑选择文件…
        </button>
      </div>
    </div>
  );
}
