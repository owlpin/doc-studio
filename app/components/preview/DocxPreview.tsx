import { ImageOff, Plus } from "lucide-react";
import { type CSSProperties, Fragment, type ReactNode, useEffect, useMemo, useRef, useState } from "react";
import { MOD } from "@/lib/keys";
import type { WordBlock } from "@/lib/bridge";
import { cn } from "@/lib/utils";
import type { InlineRun, Marks, Para, Run, TableBlock } from "../../../agent/lib/formats/word/model";
import { listNumbers } from "../../../agent/lib/formats/word/text";

const HIGHLIGHT: Record<string, string> = {
  yellow: "#fff59d", green: "#a5d6a7", cyan: "#80deea", magenta: "#f48fb1", blue: "#90caf9", red: "#ef9a9a",
  darkBlue: "#5c6bc0", darkCyan: "#4db6ac", darkGreen: "#66bb6a", darkMagenta: "#ab47bc", darkRed: "#e57373",
  darkYellow: "#d4c15a", darkGray: "#9e9e9e", lightGray: "#e0e0e0", black: "#000", white: "#fff",
};

const ROLE_CLASS: Record<Para["role"], string> = {
  title: "text-center text-2xl font-bold mt-2 mb-4",
  h1: "text-xl font-bold mt-6 mb-2",
  h2: "text-lg font-bold mt-5 mb-2",
  h3: "text-base font-bold mt-4 mb-1.5",
  h4: "text-[15px] font-semibold mt-3 mb-1",
  h5: "text-[15px] font-semibold mt-3 mb-1",
  h6: "text-[15px] font-semibold mt-3 mb-1",
  quote: "border-l-4 border-muted-foreground/30 pl-4 italic text-muted-foreground my-2",
  p: "my-1.5",
};

const ALIGN = { left: "text-left", center: "text-center", right: "text-right", justify: "text-justify" } as const;

export type DocxPreviewProps = {
  blocks: WordBlock[];
  images: Record<string, string>;
  /** Review highlights: classes for a block, content replacing its rendering (`body` is the default), nodes around it. */
  decorate?: (b: WordBlock, body: ReactNode) => { className?: string; before?: ReactNode; content?: ReactNode; after?: ReactNode } | undefined;
  /** Rendered before the first block (e.g. blocks deleted from the top). */
  header?: ReactNode;
  /** Text the user selected: the blocks it spans and the text itself. */
  onSelect?: (sel: { from: string; to: string; text: string } | null) => void;
  /** Add the selected text to the conversation: shows a button by the selection (set while the app holds it). */
  onPin?: () => void;
  /** Scroll to this selection and select its text again (a reference in the chat was clicked); `n` makes repeats distinct. */
  reveal?: { from: string; to: string; text: string; n: number } | null;
  /** The selection in `reveal` was gone to. */
  onRevealed?: () => void;
  /** Print layout (PDF export): just the page content, margins come from @page. */
  print?: boolean;
};

/**
 * Select `text` again within the blocks from `from` to `to`: from its first line's start to its last line's
 * end (the selected text joins blocks with line breaks the page doesn't have); the whole blocks if not found.
 */
function selectText(from: HTMLElement, to: HTMLElement, text: string) {
  const sel = window.getSelection();
  if (!sel) return;
  const range = document.createRange();
  range.setStartBefore(from);
  range.setEndAfter(to);
  const nodes: Text[] = [];
  const walker = document.createTreeWalker(range.commonAncestorContainer, NodeFilter.SHOW_TEXT);
  for (let n = walker.nextNode(); n; n = walker.nextNode()) if (range.intersectsNode(n)) nodes.push(n as Text);
  const all = nodes.map((n) => n.data).join("");
  const lines = text.split(/\n+/).map((l) => l.trim()).filter(Boolean);
  const start = lines.length ? all.indexOf(lines[0]!) : -1;
  const endAt = start >= 0 ? all.indexOf(lines.at(-1)!, start) : -1;
  if (start < 0 || endAt < 0) {
    sel.removeAllRanges();
    sel.addRange(range);
    return;
  }
  const end = endAt + lines.at(-1)!.length;
  const locate = (offset: number, atEnd: boolean): [Text, number] => {
    let acc = 0;
    for (const n of nodes) {
      if (offset < acc + n.data.length || (atEnd && offset === acc + n.data.length)) return [n, offset - acc];
      acc += n.data.length;
    }
    const last = nodes.at(-1)!;
    return [last, last.data.length];
  };
  const [a, ao] = locate(start, false);
  const [b, bo] = locate(end, true);
  sel.setBaseAndExtent(a, ao, b, bo);
}

function blockIdOf(node: Node | null): string | undefined {
  const el = node instanceof Element ? node : node?.parentElement;
  return el?.closest("[data-block-id]")?.getAttribute("data-block-id") ?? undefined;
}

/** A read-only, Word-like rendering of the block model. */
export default function DocxPreview({ blocks, images, decorate, header, onSelect, onPin, reveal, onRevealed, print }: DocxPreviewProps) {
  const numbers = useMemo(() => listNumbers(blocks), [blocks]);
  const articleRef = useRef<HTMLElement>(null);
  const revealed = useRef<number | null>(null);
  useEffect(() => {
    const root = articleRef.current;
    if (!reveal || !root || revealed.current === reveal.n) return;
    const from = root.querySelector<HTMLElement>(`[data-block-id="${CSS.escape(reveal.from)}"]`);
    const to = root.querySelector<HTMLElement>(`[data-block-id="${CSS.escape(reveal.to)}"]`) ?? from;
    if (!from || !to) return; // not rendered yet: try again with the next blocks
    revealed.current = reveal.n;
    from.scrollIntoView({ block: "center", behavior: "smooth" });
    selectText(from, to, reveal.text);
    onRevealed?.();
  }, [reveal, blocks, onRevealed]);
  /** Where the "加入会话" button goes: just below the end of the selection, in viewport coordinates. */
  const [pinAt, setPinAt] = useState<{ x: number; y: number } | null>(null);
  const report = () => {
    if (!onSelect) return;
    const sel = window.getSelection();
    const text = sel?.toString().trim() ?? "";
    const a = blockIdOf(sel?.anchorNode ?? null);
    const b = blockIdOf(sel?.focusNode ?? null);
    if (!sel || sel.isCollapsed || !text || !a || !b) {
      setPinAt(null);
      return onSelect(null);
    }
    const rects = sel.getRangeAt(0).getClientRects();
    const last = rects[rects.length - 1];
    setPinAt(last ? { x: last.right, y: last.bottom } : null);
    const ia = blocks.findIndex((x) => x.id === a);
    const ib = blocks.findIndex((x) => x.id === b);
    onSelect(ia <= ib ? { from: a, to: b, text } : { from: b, to: a, text });
  };
  return (
    <div className={print ? undefined : "min-h-0 flex-1 overflow-y-auto bg-muted/40 px-4 py-6"} onScroll={pinAt ? () => setPinAt(null) : undefined}>
      {onPin && pinAt && (
        <button
          type="button"
          className="fixed z-40 flex items-center gap-1 rounded-md border bg-popover px-2 py-1 text-xs text-popover-foreground shadow-md hover:bg-accent"
          style={{ left: Math.max(8, Math.min(pinAt.x - 60, window.innerWidth - 140)), top: Math.min(pinAt.y + 6, window.innerHeight - 40) }}
          onMouseDown={(e) => e.preventDefault()}
          onClick={() => {
            onPin();
            setPinAt(null);
          }}
        >
          <Plus className="size-3" /> 加入会话 <span className="text-muted-foreground">{MOD}L</span>
        </button>
      )}
      <article
        className={cn(
          "text-[15px] leading-7 text-foreground select-text",
          !print && "mx-auto max-w-[760px] rounded-sm bg-background px-14 py-12 shadow-sm ring-1 ring-border/60",
        )}
        data-word-doc
        ref={articleRef}
        onMouseUp={report}
        onKeyUp={report}
      >
        {header}
        {blocks.length === 0 && <p className="text-muted-foreground">（空文档）</p>}
        {blocks.map((b) => {
          if (b.type === "opaque" && b.hidden) return null;
          const body = <BlockView block={b} images={images} numbers={numbers} />;
          const d = decorate?.(b, body);
          return (
            <Fragment key={b.id}>
              {d?.before}
              <div data-block-id={b.id} className={cn("relative rounded-sm", d?.className)}>
                {d?.content ?? body}
              </div>
              {d?.after}
            </Fragment>
          );
        })}
      </article>
    </div>
  );
}

export function BlockView({ block: b, images, numbers }: { block: WordBlock; images: Record<string, string>; numbers?: Map<string, string> }) {
  if (b.type === "table") return <TableView table={b} images={images} />;
  if (b.type === "opaque")
    return (
      <div className="my-2 rounded border border-dashed px-3 py-2 text-sm text-muted-foreground">
        <div className="mb-0.5 text-xs font-medium">{b.label}</div>
        <div className="line-clamp-6 whitespace-pre-wrap">{b.text}</div>
      </div>
    );
  return <ParaView para={b} images={images} marker={b.list ? (numbers?.get(b.id) ?? "•") : undefined} />;
}

export function ParaView({
  para: p,
  images,
  marker,
  children,
}: {
  para: Para;
  images: Record<string, string>;
  marker?: string;
  /** Replaces the paragraph's runs (e.g. an inline diff). */
  children?: ReactNode;
}) {
  const empty = p.runs.length === 0;
  const body = children ?? (empty ? <br /> : p.runs.map((r, i) => <RunView key={i} run={r} images={images} />));
  const cls = cn(ROLE_CLASS[p.role], p.align && ALIGN[p.align], "whitespace-pre-wrap break-words");
  if (p.list)
    return (
      <div className={cn(cls, "flex gap-2")} style={{ paddingLeft: `${p.list.level * 1.5 + 0.25}rem` }}>
        <span className="shrink-0 text-muted-foreground tabular-nums select-none">{marker}</span>
        <span className="min-w-0 flex-1">{body}</span>
      </div>
    );
  return <div className={cls}>{body}</div>;
}

export function markStyle(m: Marks): CSSProperties {
  const deco = [m.underline && "underline", m.strike && "line-through"].filter(Boolean).join(" ");
  return {
    fontWeight: m.bold ? 700 : m.bold === false ? 400 : undefined,
    fontStyle: m.italic ? "italic" : m.italic === false ? "normal" : undefined,
    textDecoration: deco || undefined,
    color: m.color ? `#${m.color}` : undefined,
    backgroundColor: m.highlight ? (HIGHLIGHT[m.highlight] ?? (/^[0-9A-F]{6}$/i.test(m.highlight) ? `#${m.highlight}` : undefined)) : undefined,
    fontSize: m.size && m.size !== 10.5 && m.size !== 11 && m.size !== 12 ? `${Math.min(48, Math.max(8, m.size)) * 1.33}px` : undefined,
  };
}

export function RunView({ run, images }: { run: Run; images: Record<string, string> }) {
  if ("marker" in run) return null;
  if ("inline" in run) return <InlineView run={run} images={images} />;
  return <span style={markStyle(run.m)}>{run.t}</span>;
}

function InlineView({ run, images }: { run: InlineRun; images: Record<string, string> }) {
  switch (run.kind) {
    case "image": {
      const src = run.img ? images[run.img] : undefined;
      return src ? (
        <img src={src} alt={run.inline} className="my-1 inline-block max-h-[480px] max-w-full align-bottom" />
      ) : (
        <span className="inline-flex items-center gap-1 rounded bg-muted px-1.5 text-xs text-muted-foreground" title={run.inline}>
          <ImageOff className="size-3" /> 图片
        </span>
      );
    }
    case "note":
      return <sup className="text-[0.7em] text-blue-600" title={run.inline}>{run.inline.replace(/[⟦⟧]/g, "")}</sup>;
    case "break":
      return (
        <span className="my-2 block border-t border-dashed text-center text-[10px] leading-4 text-muted-foreground select-none">
          {run.inline === "⟦分页⟧" ? "分页符" : "分栏符"}
        </span>
      );
    case "field":
      return (
        <span className="decoration-muted-foreground/40 underline decoration-dotted" title={run.inline}>
          {run.text || run.inline}
        </span>
      );
    default:
      return run.text ? (
        <span title={run.inline}>{run.text}</span>
      ) : (
        <span className="rounded bg-muted px-1 text-xs text-muted-foreground">{run.inline}</span>
      );
  }
}

function TableView({ table, images }: { table: TableBlock; images: Record<string, string> }) {
  return (
    <div className="my-3 overflow-x-auto">
      <table className="w-full border-collapse text-sm leading-6">
        <tbody>
          {table.rows.map((r, ri) => (
            <tr key={ri}>
              {r.cells.map((c, ci) => (
                <td key={ci} className="border border-border px-2 py-1 align-top">
                  {c.paras.map((p) => (
                    <ParaView key={p.id} para={p} images={images} />
                  ))}
                </td>
              ))}
            </tr>
          ))}
        </tbody>
      </table>
    </div>
  );
}
