import { Check, EllipsisVertical, Lock, Plus, Trash2, Undo2, X } from "lucide-react";
import { lazy, type ReactNode, Suspense, useEffect, useMemo, useRef, useState } from "react";
import type { DocPreview, EditUnit, WordBlock, WordOp } from "@/lib/bridge";
import { cn } from "@/lib/utils";
import { diffText } from "../../../agent/lib/formats/word/diff";
import { type Para, paraText, type Role } from "../../../agent/lib/formats/word/model";
import { listNumbers, paraUnits } from "../../../agent/lib/formats/word/text";
import DocxPreview, { BlockView, ParaView } from "./DocxPreview";

const WordBlockEditor = lazy(() => import("./WordBlockEditor"));

type Editing = {
  id: string;
  cell?: { r: number; c: number };
  at?: { x: number; y: number };
};

/** Ids for blocks a manual edit creates (fixed when the op is made, so the draft replays). */
const newPrefix = () => `n${Math.random().toString(16).slice(2, 6)}_`;

const STYLES: {
  label: string;
  role?: Role;
  list?: "bullet" | "number";
  active: (p: Para) => boolean;
}[] = [
  { label: "正文", role: "p", active: (p) => p.role === "p" && !p.list },
  { label: "标题 1", role: "h1", active: (p) => p.role === "h1" },
  { label: "标题 2", role: "h2", active: (p) => p.role === "h2" },
  { label: "标题 3", role: "h3", active: (p) => p.role === "h3" },
  { label: "引用", role: "quote", active: (p) => p.role === "quote" },
  {
    label: "项目符号列表",
    list: "bullet",
    active: (p) => !!p.list && !p.list.ordered,
  },
  { label: "编号列表", list: "number", active: (p) => !!p.list?.ordered },
];
import type { WordSelection } from "./PreviewPanel";

type WordPreview = Extract<DocPreview, { kind: "word" }>;

const TONE = {
  changed: "bg-amber-500/10 shadow-[inset_3px_0_0] shadow-amber-500/70",
  inserted: "bg-green-500/10 shadow-[inset_3px_0_0] shadow-green-500/70",
  moved: "bg-sky-500/10 shadow-[inset_3px_0_0] shadow-sky-500/70",
  deleted: "bg-red-500/10 shadow-[inset_3px_0_0] shadow-red-500/60",
};

/** The Word preview with the draft's changes marked; in review each change can be rejected on its own. */
export default function WordReview({
  preview,
  mode,
  busy,
  onRejectBlock,
  onSelect,
  editable = false,
  onApply,
}: {
  preview: WordPreview;
  mode: "clean" | "draft" | "review";
  busy: boolean;
  onRejectBlock: (blockId: string) => void;
  onSelect?: (sel: WordSelection | null) => void;
  /** Manual editing is allowed (not in review, nothing in flight). */
  editable?: boolean;
  /** Apply a manual edit; resolves true on success. */
  onApply?: (ops: WordOp[], label: string) => Promise<boolean>;
}) {
  const { blocks, images, diff } = preview;
  const review = mode === "review";
  const [editing, setEditing] = useState<Editing | null>(null);
  const [menu, setMenu] = useState<string | null>(null);
  const menuRef = useRef<HTMLDivElement>(null);

  // The edited block may disappear (undo, another document).
  useEffect(() => {
    if (editing && !blocks.some((b) => b.id === editing.id)) setEditing(null);
  }, [blocks, editing]);
  useEffect(() => setEditing(null), [preview.docId]);
  useEffect(() => {
    if (!menu) return;
    const close = (e: MouseEvent) => menuRef.current?.contains(e.target as globalThis.Node) || setMenu(null);
    window.addEventListener("mousedown", close);
    return () => window.removeEventListener("mousedown", close);
  }, [menu]);

  const apply = async (ops: WordOp[], label: string) => (onApply ? onApply(ops, label) : false);

  const startEdit = (id: string, cell: Editing["cell"], at: Editing["at"]) => {
    // Double-clicking another block while editing switches to it; the first click already saved the open editor.
    if (!editable || (editing?.id === id && editing.cell?.r === cell?.r && editing.cell?.c === cell?.c)) return;
    const b = blocks.find((x) => x.id === id);
    if (!b || (b.type === "p" && b.locked) || b.type === "opaque") return;
    if (b.type === "table" && (!cell || b.locked || b.rows[cell.r]?.cells[cell.c]?.locked)) return;
    window.getSelection()?.removeAllRanges();
    onSelect?.(null);
    setEditing({ id, ...(b.type === "table" ? { cell } : {}), at });
  };

  const save = async (target: Editing, units: EditUnit[][]) => {
    const op: WordOp = {
      kind: "edit",
      id: target.id,
      ...(target.cell ? { cell: target.cell } : {}),
      paras: units,
      prefix: newPrefix(),
    };
    const ok = await apply([op], units.length > 1 ? "手动编辑（分段）" : "手动编辑");
    if (ok) setEditing((e) => (e === target ? null : e));
    return ok;
  };

  const insertBelow = async (b: WordBlock) => {
    setMenu(null);
    const prefix = newPrefix();
    // After a paragraph: like Enter at its end (same style, a heading continues as body text).
    const asSplit = b.type === "p" && !b.locked;
    const ok = await apply(
      [asSplit ? { kind: "edit", id: b.id, paras: [paraUnits(b), []], prefix } : { kind: "insert", after: b.id, markdown: "", prefix }],
      "插入段落",
    );
    if (ok) setEditing({ id: `${prefix}${asSplit ? 1 : 0}` });
  };

  const setStyle = (p: Para, s: (typeof STYLES)[number]) => {
    setMenu(null);
    if (s.role) return void apply([{ kind: "style", ids: [p.id], role: s.role }], `设为${s.label.replace(" ", "")}`);
    const off = s.active(p);
    void apply([{ kind: "style", ids: [p.id], list: off ? "none" : s.list }], off ? "取消列表" : `设为${s.label}`);
  };

  const remove = (b: WordBlock) => {
    setMenu(null);
    void apply([{ kind: "delete", ids: [b.id] }], b.type === "table" ? "删除表格" : "删除段落");
  };

  const gutterButton = "flex size-5 items-center justify-center rounded text-muted-foreground hover:bg-muted hover:text-foreground";
  const tools = (b: WordBlock): ReactNode => {
    if (b.type === "p" && b.locked)
      return (
        <div className="absolute top-0.5 -left-11 hidden w-11 justify-end pr-1.5 group-hover:flex" title={`只读：${b.locked}`}>
          <Lock className="size-3.5 text-muted-foreground/70" />
        </div>
      );
    const open = menu === b.id;
    return (
      <div
        ref={open ? menuRef : undefined}
        className={cn(
          "absolute top-0.5 -left-11 z-20 w-11 items-start justify-end gap-0.5 pr-1 select-none",
          open ? "flex" : "hidden group-hover:flex",
        )}
      >
        <button type="button" title="在下方插入段落" className={gutterButton} onClick={() => void insertBelow(b)}>
          <Plus className="size-3.5" />
        </button>
        <button type="button" title="样式与更多" className={gutterButton} onClick={() => setMenu(open ? null : b.id)}>
          <EllipsisVertical className="size-3.5" />
        </button>
        {open && (
          <div className="absolute top-6 left-0 w-36 rounded-md border bg-popover py-1 text-[13px] text-popover-foreground shadow-md">
            {b.type === "p" &&
              STYLES.map((s) => (
                <button
                  key={s.label}
                  type="button"
                  className="flex w-full items-center gap-2 px-2.5 py-1 text-left hover:bg-muted"
                  onClick={() => setStyle(b, s)}
                >
                  <Check className={cn("size-3.5", !s.active(b) && "invisible")} />
                  {s.label}
                </button>
              ))}
            {b.type === "p" && <div className="my-1 border-t" />}
            <button
              type="button"
              className="flex w-full items-center gap-2 px-2.5 py-1 text-left text-destructive hover:bg-muted"
              onClick={() => remove(b)}
            >
              <Trash2 className="size-3.5" />
              {b.type === "table" ? "删除表格" : b.type === "opaque" ? `删除${b.label}` : "删除段落"}
            </button>
          </div>
        )}
      </div>
    );
  };

  const editorFor = (target: Editing, paras: Para[], fallback: ReactNode, marker?: string) => (
    <Suspense fallback={fallback}>
      <WordBlockEditor
        key={`${target.id}:${target.cell?.r}:${target.cell?.c}`}
        paras={paras}
        images={images}
        marker={marker}
        at={target.at}
        onSave={(units) => save(target, units)}
        onCancel={() => setEditing((e) => (e === target ? null : e))}
      />
    </Suspense>
  );
  const info = useMemo(() => {
    const changed = new Map((diff?.changed ?? []).map((c) => [c.id, c]));
    const inserted = new Set(diff?.inserted ?? []);
    const moved = new Set(diff?.moved ?? []);
    const deletedAfter = new Map<string | null, WordBlock[]>();
    for (const d of diff?.deleted ?? []) {
      if (d.block.type === "opaque" && d.block.hidden) continue;
      deletedAfter.set(d.after, [...(deletedAfter.get(d.after) ?? []), d.block]);
    }
    return { changed, inserted, moved, deletedAfter };
  }, [diff]);
  const numbers = useMemo(() => listNumbers(blocks), [blocks]);

  const reject = (id: string, label: string, Icon = X) =>
    review ? (
      <button
        type="button"
        disabled={busy}
        onClick={() => onRejectBlock(id)}
        className="absolute -top-2 right-1 z-10 hidden items-center gap-0.5 rounded border bg-background px-1.5 py-0.5 text-[11px] text-muted-foreground shadow-sm group-hover:flex hover:text-foreground"
      >
        <Icon className="size-3" /> {label}
      </button>
    ) : null;

  const ghosts = (after: string | null): ReactNode =>
    info.deletedAfter.get(after)?.map((b) => (
      <div key={`del-${b.id}`} className={cn("group relative my-0.5 rounded-sm pl-2", TONE.deleted)} title="将被删除">
        {reject(b.id, "保留", Undo2)}
        <div className="pointer-events-none line-through decoration-red-500/70 opacity-60">
          <BlockView block={b} images={images} />
        </div>
      </div>
    ));

  const decorateChange = (b: WordBlock, body: ReactNode) => {
    const after = ghosts(b.id);
    const c = info.changed.get(b.id);
    if (info.inserted.has(b.id))
      return {
        className: cn("group pl-2", TONE.inserted),
        content: (
          <>
            {reject(b.id, "拒绝")}
            {body}
          </>
        ),
        after,
      };
    if (c) {
      let content = body;
      if (c.textChanged && b.type === "p" && c.before.type === "p") {
        const parts = diffText(paraText(c.before, "text"), paraText(b, "text"));
        content = (
          <ParaView para={b} images={images} marker={b.list ? (numbers.get(b.id) ?? "•") : undefined}>
            {parts.map((part, i) =>
              part.op === "eq" ? (
                <span key={i}>{part.text}</span>
              ) : part.op === "del" ? (
                <del key={i} className="bg-red-500/15 text-red-700 decoration-red-500/70 dark:text-red-400">
                  {part.text}
                </del>
              ) : (
                <ins key={i} className="bg-green-500/20 text-green-800 no-underline dark:text-green-300">
                  {part.text}
                </ins>
              ),
            )}
          </ParaView>
        );
      }
      return {
        className: cn("group pl-2", TONE.changed),
        content: (
          <>
            {reject(b.id, "拒绝")}
            {content}
          </>
        ),
        after,
      };
    }
    if (info.moved.has(b.id))
      return {
        className: cn("group pl-2", TONE.moved),
        content: (
          <>
            {reject(b.id, "放回原处", Undo2)}
            {body}
          </>
        ),
        after,
      };
    return after ? { after } : undefined;
  };

  return (
    <DocxPreview
      blocks={blocks}
      images={images}
      header={
        <>
          {editable && mode === "clean" && (
            <p className="-mt-8 mb-4 text-right text-[11px] text-muted-foreground/70 select-none">
              双击段落即可编辑 · 鼠标移到段落左侧可插入、改样式、删除
            </p>
          )}
          {ghosts(null)}
        </>
      }
      onSelect={onSelect}
      onEditBlock={startEdit}
      cellContent={(tableId, r, c) => {
        if (editing?.id !== tableId || editing.cell?.r !== r || editing.cell?.c !== c) return undefined;
        const t = blocks.find((x) => x.id === tableId);
        const cell = t?.type === "table" ? t.rows[r]?.cells[c] : undefined;
        return cell ? editorFor(editing, cell.paras, null) : undefined;
      }}
      decorate={(b, body) => {
        const d = decorateChange(b, body);
        if (editing?.id === b.id && !editing.cell && b.type === "p")
          return {
            ...d,
            content: editorFor(editing, [b], body, b.list ? (numbers.get(b.id) ?? "•") : undefined),
          };
        if (!editable || editing) return d;
        return {
          ...d,
          className: cn("group", d?.className),
          content: (
            <>
              {tools(b)}
              {d?.content ?? body}
            </>
          ),
        };
      }}
    />
  );
}
