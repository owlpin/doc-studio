import { memo, useEffect, useMemo, useRef } from "react";
import type { WordBlock, WordCompare, WordRow } from "@/lib/bridge";
import { cn } from "@/lib/utils";
import { diffText } from "../../../agent/lib/formats/word/diff";
import { paraText } from "../../../agent/lib/formats/word/model";
import { listNumbers } from "../../../agent/lib/formats/word/text";
import { BlockView, ParaView } from "./DocxPreview";
import { FILLER_STYLE } from "./DiffToolbar";

type Side = "left" | "right";

const TONE: Record<Exclude<WordRow["kind"], "eq">, Record<Side, string>> = {
  changed: { left: "bg-amber-500/10 shadow-[inset_3px_0_0] shadow-amber-500/70", right: "bg-amber-500/10 shadow-[inset_3px_0_0] shadow-amber-500/70" },
  deleted: { left: "bg-red-500/10 shadow-[inset_3px_0_0] shadow-red-500/60", right: "" },
  inserted: { left: "", right: "bg-green-500/10 shadow-[inset_3px_0_0] shadow-green-500/70" },
  "moved-from": { left: "bg-sky-500/10 shadow-[inset_3px_0_0] shadow-sky-500/70", right: "" },
  "moved-to": { left: "", right: "bg-sky-500/10 shadow-[inset_3px_0_0] shadow-sky-500/70" },
};

const RULER: Record<Exclude<WordRow["kind"], "eq">, string> = {
  changed: "bg-amber-500",
  deleted: "bg-red-500",
  inserted: "bg-green-500",
  "moved-from": "bg-sky-500",
  "moved-to": "bg-sky-500",
};

/**
 * Word comparison, original on the left and changed on the right. One grid row per aligned pair,
 * so both sides line up and scroll together without any syncing; missing sides are striped.
 */
export default function WordSideBySide({
  data,
  labels,
  focus,
  onFocusHunk,
}: {
  data: WordCompare;
  labels: [string, string];
  /** The change to bring into view: [hunk index, request sequence]. */
  focus: [number, number] | null;
  onFocusHunk: (i: number) => void;
}) {
  const { rows, hunks, images } = data;
  const scroller = useRef<HTMLDivElement>(null);
  const numbers = useMemo(() => {
    const left: WordBlock[] = [];
    const right: WordBlock[] = [];
    for (const r of rows) {
      if ("left" in r && r.left) left.push(r.left);
      if ("right" in r && r.right) right.push(r.right);
    }
    return { left: listNumbers(left), right: listNumbers(right) };
  }, [rows]);

  const focused = focus ? hunks[focus[0]] : undefined;
  useEffect(() => {
    if (!focused) return;
    scroller.current?.querySelector(`[data-row="${focused[0]}"]`)?.scrollIntoView({ block: "center", behavior: "smooth" });
    // focus[1] re-runs this for a repeated jump to the same change
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [focused, focus?.[1]]);

  return (
    <div className="relative flex min-h-0 flex-1">
      <div ref={scroller} className="min-h-0 flex-1 overflow-y-auto bg-muted/40 px-3 pb-6">
        <div className="sticky top-0 z-10 mx-auto grid max-w-[1400px] grid-cols-2 border-b bg-muted text-xs text-muted-foreground">
          {labels.map((l, k) => (
            <div key={k} className={cn("truncate px-3 py-1.5", k === 0 && "border-r border-border/60")} title={l}>
              <span className={cn("mr-1.5 inline-block size-2 rounded-full", k === 0 ? "bg-red-500/60" : "bg-green-500/60")} />
              {l}
            </div>
          ))}
        </div>
        <article
          className="mx-auto mt-4 grid max-w-[1400px] grid-cols-2 rounded-sm bg-background py-10 text-[15px] leading-7 text-foreground shadow-sm ring-1 ring-border/60 select-text"
          data-word-doc
        >
          {rows.length === 0 && <p className="col-span-2 px-10 text-muted-foreground">（空文档）</p>}
          {rows.map((row, i) => (
            <RowView key={i} row={row} index={i} inFocus={Boolean(focused && i >= focused[0] && i <= focused[1])} images={images} numbers={numbers} />
          ))}
        </article>
      </div>
      {hunks.length > 0 && (
        <div className="absolute top-0 right-0 bottom-0 w-2 bg-muted/60" aria-hidden>
          {hunks.map(([a, b], k) => (
            <button
              key={k}
              type="button"
              tabIndex={-1}
              className={cn("absolute right-0 left-0 min-h-[3px] opacity-80 hover:opacity-100", RULER[rows[a]!.kind as Exclude<WordRow["kind"], "eq">])}
              style={{ top: `${(a / rows.length) * 100}%`, height: `${((b - a + 1) / rows.length) * 100}%` }}
              onClick={() => onFocusHunk(k)}
            />
          ))}
        </div>
      )}
    </div>
  );
}

type Numbers = { left: Map<string, string>; right: Map<string, string> };
type Images = WordCompare["images"];

/** One aligned pair. Memoized: jumping between changes only re-renders the rows whose focus changed. */
const RowView = memo(function RowView({
  row,
  index,
  inFocus,
  images,
  numbers,
}: {
  row: WordRow;
  index: number;
  inFocus: boolean;
  images: Images;
  numbers: Numbers;
}) {
  // Computed once per row, shared by both sides.
  const parts = useMemo(
    () =>
      row.kind === "changed" && row.textChanged && row.left.type === "p" && row.right.type === "p"
        ? diffText(paraText(row.left, "text"), paraText(row.right, "text"))
        : null,
    [row],
  );
  return (
    <>
      <SideCell row={row} index={index} side="left" inFocus={inFocus} images={images} numbers={numbers} parts={parts} />
      <SideCell row={row} index={index} side="right" inFocus={inFocus} images={images} numbers={numbers} parts={parts} />
    </>
  );
});

function SideCell({
  row,
  index,
  side,
  inFocus,
  images,
  numbers,
  parts,
}: {
  row: WordRow;
  index: number;
  side: Side;
  inFocus: boolean;
  images: Images;
  numbers: Numbers;
  parts: ReturnType<typeof diffText> | null;
}) {
  const block = side === "left" ? ("left" in row ? row.left : undefined) : "right" in row ? row.right : undefined;
  const cls = cn(
    "relative min-w-0 px-10 py-0.5",
    side === "left" ? "border-r border-border/60" : "",
    row.kind !== "eq" && TONE[row.kind][side],
    inFocus && "ring-1 ring-primary/40 ring-inset",
  );
  const anchor = side === "left" ? { "data-row": index } : {};
  if (!block) return <div {...anchor} className={cls} style={FILLER_STYLE} />;
  let body = <BlockView block={block} images={images[side]} numbers={numbers[side]} />;
  if (parts && block.type === "p") {
    body = (
      <ParaView para={block} images={images[side]} marker={block.list ? (numbers[side].get(block.id) ?? "•") : undefined}>
        {parts.map((part, k) =>
          part.op === "eq" ? (
            <span key={k}>{part.text}</span>
          ) : part.op === "del" ? (
            side === "left" && (
              <del key={k} className="bg-red-500/20 text-red-700 decoration-red-500/70 dark:text-red-400">
                {part.text}
              </del>
            )
          ) : (
            side === "right" && (
              <ins key={k} className="bg-green-500/25 text-green-800 no-underline dark:text-green-300">
                {part.text}
              </ins>
            )
          ),
        )}
      </ParaView>
    );
  }
  return (
    <div {...anchor} className={cls}>
      {body}
    </div>
  );
}
