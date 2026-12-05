import { memo, useEffect, useMemo, useRef } from "react";
import type { Cell, ExcelCompare } from "@/lib/bridge";
import { cn } from "@/lib/utils";
import { diffText } from "../../../agent/lib/formats/word/diff";
import { colLetter } from "./rangeLabel";
import { formatValue } from "./sheetShared";
import { displayFormula } from "../../../agent/lib/formats/excel/array-formula";

type Changes = ExcelCompare["changes"];
type Entry = Changes["entries"][number];
/** A whole row added or removed (TS doesn't narrow these through the nested JSX conditions below). */
type RowEntry = Extract<Entry, { kind: "added" | "removed" }>;

const show = (v: Cell, f?: string) => (f ? `${displayFormula(f)}${v !== null && v !== "" ? `  → ${formatValue(v)}` : ""}` : formatValue(v));

/**
 * Excel changes as a list (fits a narrow panel): each changed row with its cells' old and new
 * values, long text diffed word by word; added and removed rows listed whole. Click to locate.
 */
function SheetChangeList({
  changes,
  focus,
  onPick,
}: {
  changes: Changes;
  /** The change to bring into view: [first display row, last display row, request sequence]. */
  focus: [number, number, number] | null;
  /** Show this cell (display row / column) in the side-by-side grids. */
  onPick: (y: number, x?: number) => void;
}) {
  const box = useRef<HTMLDivElement>(null);
  useEffect(() => {
    if (!focus) return;
    const all = [...(box.current?.querySelectorAll<HTMLElement>("[data-y]") ?? [])];
    // The entry inside the change's rows, else the first one after them.
    const el = all.find((e) => Number(e.dataset.y) >= focus[0] && Number(e.dataset.y) <= focus[1]) ?? all.find((e) => Number(e.dataset.y) >= focus[0]);
    el?.scrollIntoView({ block: "start", behavior: "smooth" });
  }, [focus]);

  const name = (x: number) => changes.colNames[x];
  const inFocus = (e: Entry) => Boolean(focus && e.y >= focus[0] && e.y <= focus[1]);

  if (!changes.entries.length)
    return <div className="flex flex-1 items-center justify-center text-sm text-muted-foreground">当前工作表没有改动</div>;

  return (
    <div ref={box} className="min-h-0 flex-1 overflow-y-auto text-sm">
      {changes.entries.map((e) => (
        <section key={`${e.kind}:${e.y}:${"x" in e ? e.x : ""}`} data-y={e.y} className={cn("border-b px-4 py-2.5", inFocus(e) && "bg-primary/5")}>
          <button
            type="button"
            className="mb-1.5 flex items-center gap-2 text-xs text-muted-foreground hover:text-foreground"
            onClick={() => onPick(e.y, "x" in e ? e.x : undefined)}
          >
            {e.kind === "addedCol" || e.kind === "removedCol" ? (
              <>
                <span className={cn("rounded px-1.5", e.kind === "addedCol" ? "bg-green-500/15 text-green-700 dark:text-green-400" : "bg-red-500/15 text-red-700 dark:text-red-400")}>
                  {e.kind === "addedCol" ? "新增列" : "删除列"}
                </span>
                <span className="font-medium text-foreground">
                  {e.kind === "removedCol" && "原 "}
                  {colLetter(e.col)} 列{name(e.x) && ` · ${name(e.x)}`}
                </span>
                <span>{e.cells.length + e.more} 个值</span>
              </>
            ) : e.kind === "cells" ? (
              <>
                <span className="font-medium text-foreground">第 {e.rightRow + 1} 行</span>
                {e.leftRow !== e.rightRow && <span>（原第 {e.leftRow + 1} 行）</span>}
                <span>修改 {e.cells.length} 处</span>
              </>
            ) : e.kind === "added" ? (
              <>
                <span className="rounded bg-green-500/15 px-1.5 text-green-700 dark:text-green-400">新增</span>
                <span className="font-medium text-foreground">第 {(e as RowEntry).row + 1} 行</span>
              </>
            ) : (
              <>
                <span className="rounded bg-red-500/15 px-1.5 text-red-700 dark:text-red-400">删除</span>
                <span className="font-medium text-foreground">原第 {(e as RowEntry).row + 1} 行</span>
              </>
            )}
          </button>
          {e.kind === "addedCol" || e.kind === "removedCol" ? (
            <div
              className={cn(
                "grid grid-cols-[minmax(3.5rem,auto)_1fr] gap-x-3 gap-y-1 rounded px-2 py-1.5",
                e.kind === "addedCol" ? "bg-green-500/10" : "bg-red-500/10 text-muted-foreground line-through decoration-red-500/50",
              )}
            >
              {e.cells.map((c) => (
                <Row key={c.y} label={`第 ${c.row + 1} 行`} title={null} onClick={() => onPick(c.y, e.x)}>
                  <span className="whitespace-pre-wrap break-words">{show(c.v, c.f)}</span>
                </Row>
              ))}
              {e.more > 0 && <div className="col-span-2 text-xs text-muted-foreground no-underline">…还有 {e.more} 个值，请在并排视图中查看</div>}
            </div>
          ) : e.kind === "cells" ? (
            <div className="grid grid-cols-[minmax(3.5rem,auto)_1fr] gap-x-3 gap-y-2">
              {e.cells.map((c) => (
                <CellChange key={c.x} label={colLetter(c.rightCol)} title={name(c.x)} cell={c} onClick={() => onPick(e.y, c.x)} />
              ))}
            </div>
          ) : (
            <div
              className={cn(
                "grid grid-cols-[minmax(3.5rem,auto)_1fr] gap-x-3 gap-y-1 rounded px-2 py-1.5",
                e.kind === "added" ? "bg-green-500/10" : "bg-red-500/10 text-muted-foreground line-through decoration-red-500/50",
              )}
            >
              {(e as RowEntry).cells.map((c) => (
                <Row key={c.x} label={colLetter(c.col)} title={name(c.x)} onClick={() => onPick(e.y, c.x)}>
                  <span className="whitespace-pre-wrap break-words">{show(c.v, c.f)}</span>
                </Row>
              ))}
            </div>
          )}
        </section>
      ))}
      {changes.truncated && <div className="px-4 py-3 text-xs text-muted-foreground">改动较多，只列出前面一部分；其余请在并排视图中查看。</div>}
    </div>
  );
}

function Row({ label, title, onClick, children }: { label: string; title: string | null; onClick: () => void; children: React.ReactNode }) {
  return (
    <>
      <button type="button" onClick={onClick} className="self-start truncate pt-0.5 text-left text-xs text-muted-foreground hover:text-foreground" title={title ?? undefined}>
        <span className={label.length <= 3 ? "font-mono" : undefined}>{label}</span>
        {title && <span className="ml-1">· {title}</span>}
      </button>
      <div className="min-w-0">{children}</div>
    </>
  );
}

function CellChange({
  label,
  title,
  cell,
  onClick,
}: {
  label: string;
  title: string | null;
  cell: Extract<Entry, { kind: "cells" }>["cells"][number];
  onClick: () => void;
}) {
  const before = show(cell.old, cell.oldF);
  const after = show(cell.new, cell.newF);
  // Text edits read best word by word; anything else as old value / new value. Memoized: the list
  // can hold thousands of cells and re-renders whenever the focus moves.
  const parts = useMemo(
    () => (typeof cell.old === "string" && typeof cell.new === "string" && !cell.oldF && !cell.newF ? diffText(before, after) : null),
    [cell, before, after],
  );
  const empty = <span className="text-muted-foreground italic">（空）</span>;
  return (
    <Row label={label} title={title} onClick={onClick}>
      <div className="flex flex-col gap-0.5 whitespace-pre-wrap break-words">
        <div className="rounded bg-red-500/10 px-1.5 py-0.5">
          <span className="mr-1.5 text-[11px] text-red-700/70 select-none dark:text-red-400/70">原</span>
          {parts
            ? parts.map((p, i) =>
                p.op === "ins" ? null : (
                  <span key={i} className={p.op === "del" ? "rounded-sm bg-red-500/25 text-red-800 dark:text-red-300" : undefined}>
                    {p.text}
                  </span>
                ),
              )
            : before || empty}
        </div>
        <div className="rounded bg-green-500/10 px-1.5 py-0.5">
          <span className="mr-1.5 text-[11px] text-green-700/70 select-none dark:text-green-400/70">新</span>
          {parts
            ? parts.map((p, i) =>
                p.op === "del" ? null : (
                  <span key={i} className={p.op === "ins" ? "rounded-sm bg-green-500/30 text-green-900 dark:text-green-300" : undefined}>
                    {p.text}
                  </span>
                ),
              )
            : after || empty}
        </div>
      </div>
    </Row>
  );
}

export default memo(SheetChangeList);
