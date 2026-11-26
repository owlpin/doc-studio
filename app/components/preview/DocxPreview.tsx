import { ImageOff } from "lucide-react";
import { type CSSProperties, Fragment, type ReactNode, useMemo } from "react";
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
  /** Double-click on a block (and the table cell, if any), with the pointer position. */
  onEditBlock?: (id: string, cell: { r: number; c: number } | undefined, at: { x: number; y: number }) => void;
  /** Replaces the content of one table cell (e.g. an editor). */
  cellContent?: CellContent;
};

export type CellContent = (tableId: string, r: number, c: number) => ReactNode | undefined;

/** Marks the in-place editor, so its selections and clicks aren't treated as the preview's. */
export const EDITOR_ATTR = "data-word-editor";
const inEditor = (node: Node | null | undefined) => !!(node instanceof Element ? node : node?.parentElement)?.closest(`[${EDITOR_ATTR}]`);

function blockIdOf(node: Node | null): string | undefined {
  const el = node instanceof Element ? node : node?.parentElement;
  return el?.closest("[data-block-id]")?.getAttribute("data-block-id") ?? undefined;
}

/** A read-only, Word-like rendering of the block model. */
export default function DocxPreview({ blocks, images, decorate, header, onSelect, onEditBlock, cellContent }: DocxPreviewProps) {
  const numbers = useMemo(() => listNumbers(blocks), [blocks]);
  const report = () => {
    if (!onSelect) return;
    const sel = window.getSelection();
    if (inEditor(sel?.anchorNode)) return;
    const text = sel?.toString().trim() ?? "";
    const a = blockIdOf(sel?.anchorNode ?? null);
    const b = blockIdOf(sel?.focusNode ?? null);
    if (!sel || sel.isCollapsed || !text || !a || !b) return onSelect(null);
    const ia = blocks.findIndex((x) => x.id === a);
    const ib = blocks.findIndex((x) => x.id === b);
    onSelect(ia <= ib ? { from: a, to: b, text } : { from: b, to: a, text });
  };
  return (
    <div className="min-h-0 flex-1 overflow-y-auto bg-muted/40 px-4 py-6">
      <article
        className="mx-auto max-w-[760px] rounded-sm bg-background px-14 py-12 text-[15px] leading-7 text-foreground shadow-sm ring-1 ring-border/60 select-text"
        data-word-doc
        onMouseUp={report}
        onKeyUp={report}
        onDoubleClick={(e) => {
          const target = e.target as Element;
          if (!onEditBlock || inEditor(target)) return;
          const id = blockIdOf(target);
          if (!id) return;
          const td = target.closest("td[data-r]");
          const cell = td ? { r: Number(td.getAttribute("data-r")), c: Number(td.getAttribute("data-c")) } : undefined;
          onEditBlock(id, cell, { x: e.clientX, y: e.clientY });
        }}
      >
        {header}
        {blocks.length === 0 && <p className="text-muted-foreground">（空文档）</p>}
        {blocks.map((b) => {
          if (b.type === "opaque" && b.hidden) return null;
          const body = <BlockView block={b} images={images} numbers={numbers} cellContent={cellContent} />;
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

export function BlockView({
  block: b,
  images,
  numbers,
  cellContent,
}: {
  block: WordBlock;
  images: Record<string, string>;
  numbers?: Map<string, string>;
  cellContent?: CellContent;
}) {
  if (b.type === "table") return <TableView table={b} images={images} cellContent={cellContent} />;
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
  const cls = paraClass(p);
  if (p.list)
    return (
      <div className={cn(cls, "flex gap-2")} style={listIndent(p)}>
        <span className="shrink-0 text-muted-foreground tabular-nums select-none">{marker}</span>
        <span className="min-w-0 flex-1">{body}</span>
      </div>
    );
  return <div className={cls}>{body}</div>;
}

/** Classes of a paragraph's rendering: its role (heading, quote…), alignment and wrapping. */
export function paraClass(p: Pick<Para, "role" | "align">): string {
  return cn(ROLE_CLASS[p.role], p.align && ALIGN[p.align], "whitespace-pre-wrap break-words");
}

export const listIndent = (p: Para): CSSProperties => ({ paddingLeft: `${(p.list?.level ?? 0) * 1.5 + 0.25}rem` });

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

export function InlineView({ run, images }: { run: InlineRun; images: Record<string, string> }) {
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

function TableView({ table, images, cellContent }: { table: TableBlock; images: Record<string, string>; cellContent?: CellContent }) {
  return (
    <div className="my-3 overflow-x-auto">
      <table className="w-full border-collapse text-sm leading-6">
        <tbody>
          {table.rows.map((r, ri) => (
            <tr key={ri}>
              {r.cells.map((c, ci) => (
                <td key={ci} data-r={ri} data-c={ci} className="border border-border px-2 py-1 align-top">
                  {cellContent?.(table.id, ri, ci) ?? c.paras.map((p) => <ParaView key={p.id} para={p} images={images} />)}
                </td>
              ))}
            </tr>
          ))}
        </tbody>
      </table>
    </div>
  );
}
