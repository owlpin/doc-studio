import { ImageOff, Plus, Trash2 } from "lucide-react";
import { type CSSProperties, lazy, type MouseEvent as ReactMouseEvent, type MutableRefObject, type ReactNode, Suspense, useCallback, useEffect, useMemo, useRef, useState } from "react";
import { MOD } from "@/lib/keys";
import type { WordBlock, WordOp } from "@/lib/bridge";
import { cn } from "@/lib/utils";
import type { InlineRun, Marks, Para, Run, TableBlock } from "../../../agent/lib/formats/word/model";
import { type EditMarks, type EditUnit, listNumbers, paraUnits } from "../../../agent/lib/formats/word/text";
import type { WordEditorHandle } from "./WordBlockEditor";
import type { CaretPara, WordDocHandle } from "./WordDocEditor";
import { renameBlockId, type WordRenames } from "../../../agent/lib/drafts/word-ops";
import { WordToolbar } from "./WordToolbar";
import { EDITOR_ATTR } from "./wordEditorDom";

const loadEditor = () => import("./WordBlockEditor");
const WordBlockEditor = lazy(loadEditor);
const loadDocEditor = () => import("./WordDocEditor");
const WordDocEditor = lazy(loadDocEditor);

/** The whole-document editor (experimental) instead of one paragraph at a time: remembered per machine. */
const INLINE_KEY = "docstudio.wordInlineEditing";
const inlineSaved = () => {
  try {
    return localStorage.getItem(INLINE_KEY) === "1";
  } catch {
    return false;
  }
};

const inEditor = (node: Node | null | undefined) => !!(node instanceof Element ? node : node?.parentElement)?.closest(`[${EDITOR_ATTR}]`);

/** Where the in-place editor is open: a paragraph, or a table cell. */
type Editing = { id: string; cell?: { r: number; c: number }; at?: { x: number; y: number }; offset?: number; n: number; gen: number };

/** A fresh id prefix for blocks a manual edit creates (stored in the op, so the edit replays the same). */
const newPrefix = () => `n${Date.now().toString(36)}${Math.random().toString(36).slice(2, 6)}_`;

/** Characters in edit units (objects and line breaks count one, as in the editor). */
const unitLength = (units: EditUnit[]) => units.reduce((n, u) => n + ("inline" in u ? 1 : Array.from(u.t).length), 0);

export const HIGHLIGHT: Record<string, string> = {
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
  /** Click to edit text, toolbar and paragraph / table tools. */
  editable?: boolean;
  /** Why it can't be edited now (shown in place of the toolbar). */
  readOnlyReason?: string;
  /** A manual edit (shown at once by the caller, then saved). */
  /**
   * `gen`: the generation the op's block ids come from (this render's: an editor closing hands over
   * its text with the ids it was showing). `fallback`: sent instead if the op is refused (a merge
   * the document doesn't allow), so the typed text isn't lost.
   */
  onEdit?: (op: WordOp | WordOp[], label: string, gen: number, fallback?: WordOp) => void;
  /** Undo / redo of the draft (the whole-document editor's own history is used up). */
  onHistory?: (cmd: "undo" | "redo") => void;
  /** Saves of manual edits the block ids reflect, and the renames of each (see the Word preview's `gen`). */
  gen?: number;
  renames?: WordRenames[];
  /** Set to a function that hands over the open editor's text now (before a save, undo…). */
  commitRef?: MutableRefObject<(() => void) | null>;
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

/** A Word-like rendering of the block model; when `editable`, clicking text edits it in place. */
export default function DocxPreview({
  blocks,
  images,
  onSelect,
  onPin,
  reveal,
  onRevealed,
  print,
  editable = false,
  readOnlyReason,
  onEdit,
  gen = 0,
  renames = [],
  commitRef,
  onHistory,
}: DocxPreviewProps) {
  const numbers = useMemo(() => listNumbers(blocks), [blocks]);
  const canEdit = editable && !!onEdit && !print;
  const [inlineOn, setInlineOn] = useState(inlineSaved);
  /** The whole document is one editor (instead of clicking a paragraph to edit it). */
  const inline = canEdit && inlineOn;
  const docHandle = useRef<WordDocHandle | null>(null);
  const onDocReady = useCallback((h: WordDocHandle | null) => {
    docHandle.current = h;
  }, []);
  const [caret, setCaret] = useState<CaretPara | null>(null);
  const caretKey = useRef("");
  const onCaret = useCallback((c: CaretPara | null) => {
    const key = JSON.stringify(c);
    if (key === caretKey.current) return;
    caretKey.current = key;
    setCaret(c);
  }, []);
  const [editingState, setEditing] = useState<Editing | null>(null);
  /** The block the paragraph tools act on: the one edited, or last clicked (tables, images…). */
  const [currentState, setCurrentState] = useState<{ id: string; gen: number } | null>(null);
  const setCurrent = useCallback((id: string | null) => setCurrentState(id ? { id, gen } : null), [gen]);
  // Saving the edits numbers the blocks again: follow the edited / current block to its new id.
  const follow = (id: string, from: number) => (from === gen ? id : renameBlockId(id, renames.slice(from)));
  const editing = useMemo(() => {
    if (!editingState || editingState.gen === gen) return editingState;
    const id = follow(editingState.id, editingState.gen);
    return id ? { ...editingState, id, gen } : null;
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [editingState, gen, renames]);
  const current = useMemo(() => (currentState ? (follow(currentState.id, currentState.gen) ?? null) : null),
    // eslint-disable-next-line react-hooks/exhaustive-deps
    [currentState, gen, renames]);
  useEffect(() => {
    if (editing !== editingState) setEditing(editing);
  }, [editing, editingState]);
  /**
   * A block's React key: its id before the saves renamed it, so a renamed block (and an editor open
   * in it) stays mounted.
   */
  const keys = useMemo(() => {
    const back = renames.map((m) => new Map(Object.entries(m ?? {}).map(([a, b]) => [b, a] as const)));
    const used = new Set<string>();
    // Undo, restore or the AI number blocks again too, without renames: a key already taken falls back to the id.
    return blocks.map((b) => {
      const first = back.reduceRight((cur, m) => m.get(cur) ?? cur, b.id);
      const key = used.has(first) ? (used.has(b.id) ? `${b.id}#${used.size}` : b.id) : first;
      used.add(key);
      return key;
    });
  }, [renames, blocks]);
  const handle = useRef<WordEditorHandle | null>(null);
  const [marks, setMarks] = useState<EditMarks>({});
  const marksKey = useRef("{}");
  const onMarks = useCallback((m: EditMarks) => {
    const key = JSON.stringify(m);
    if (key === marksKey.current) return;
    marksKey.current = key;
    setMarks(m);
  }, []);
  const onReady = useCallback((h: WordEditorHandle | null) => {
    handle.current = h;
  }, []);
  useEffect(() => {
    if (!commitRef) return;
    commitRef.current = () => {
      handle.current?.commit();
      docHandle.current?.commit();
    };
    return () => {
      commitRef.current = null;
    };
  }, [commitRef]);
  const [menu, setMenu] = useState<{ x: number; y: number; id: string; r: number } | null>(null);
  const seq = useRef(0);
  const open = useCallback(
    (e: Omit<Editing, "n" | "gen">) => {
      setEditing({ ...e, n: ++seq.current, gen });
      setCurrent(e.id);
    },
    [gen, setCurrent],
  );
  // Load the editor before the first click, so the first keys typed aren't lost while it loads.
  useEffect(() => {
    if (canEdit) void (inlineOn ? loadDocEditor() : loadEditor()).catch(() => {});
  }, [canEdit, inlineOn]);
  // The whole-document editor replaces the paragraph editor.
  useEffect(() => {
    if (inline) setEditing(null);
  }, [inline]);
  // The editor takes a moment to start the first time: keep what's typed meanwhile and hand it over.
  const typed = useRef("");
  const takeTyped = useCallback(() => {
    const t = typed.current;
    typed.current = "";
    return t;
  }, []);
  useEffect(() => {
    typed.current = "";
    if (!editingState) return;
    const onKey = (e: KeyboardEvent) => {
      // Only while the editor is starting: once it's there, keys elsewhere are the page's.
      if (handle.current || inEditor(document.activeElement)) return;
      if (e.key.length !== 1 || e.metaKey || e.ctrlKey || e.altKey || e.isComposing) return;
      const el = document.activeElement as HTMLElement | null;
      if (el && (el.tagName === "INPUT" || el.tagName === "TEXTAREA" || el.isContentEditable)) return;
      typed.current += e.key;
      e.preventDefault();
    };
    window.addEventListener("keydown", onKey, true);
    return () => window.removeEventListener("keydown", onKey, true);
  }, [editingState]);
  // Not editable any more (the AI started, another document…): close the editor, handing over its text.
  useEffect(() => {
    if (!canEdit) setEditing(null);
  }, [canEdit]);
  // The edited block is gone (deleted, undone): nothing to edit.
  const editedBlock = editing ? blocks.find((b) => b.id === editing.id) : undefined;
  useEffect(() => {
    if (editing && !editedBlock) setEditing(null);
  }, [editing, editedBlock]);
  useEffect(() => {
    if (!menu) return;
    const close = () => setMenu(null);
    const onKey = (e: KeyboardEvent) => e.key === "Escape" && close();
    window.addEventListener("pointerdown", close);
    window.addEventListener("keydown", onKey);
    window.addEventListener("blur", close);
    return () => {
      window.removeEventListener("pointerdown", close);
      window.removeEventListener("keydown", onKey);
      window.removeEventListener("blur", close);
    };
  }, [menu]);

  const edit = (op: WordOp, label: string, fallback?: WordOp) => {
    // What was typed in the whole-document editor goes first: the op is made on the blocks shown.
    docHandle.current?.commit();
    onEdit?.(op, label, gen, fallback);
  };
  const indexOf = (id: string) => blocks.findIndex((b) => b.id === id);
  const editablePara = (b: WordBlock | undefined): b is Para => b?.type === "p" && !b.locked;

  /** Open the editor where the user clicked (a click, not a drag: a selection goes to the chat). */
  const onClickEdit = (e: ReactMouseEvent) => {
    if (!canEdit || e.button !== 0) return;
    const target = e.target as Element;
    if (inEditor(target) || target.closest("[data-word-tools]")) return;
    const sel = window.getSelection();
    if (sel && !sel.isCollapsed && sel.toString().trim()) return;
    const id = blockIdOf(target);
    if (!id) return setEditing(null);
    const b = blocks.find((x) => x.id === id);
    const td = target.closest("td[data-r]");
    if (b?.type === "table" && td && !b.locked) {
      const r = Number(td.getAttribute("data-r"));
      const c = Number(td.getAttribute("data-c"));
      if (b.rows[r]?.cells[c]?.locked) return setCurrent(id);
      return open({ id, cell: { r, c }, at: { x: e.clientX, y: e.clientY } });
    }
    if (editablePara(b)) return open({ id, at: { x: e.clientX, y: e.clientY } });
    setEditing(null);
    setCurrent(id);
  };

  const editorFor = (b: WordBlock, cell?: { r: number; c: number }): ReactNode => {
    if (!editing || editing.id !== b.id) return undefined;
    if (cell ? editing.cell?.r !== cell.r || editing.cell?.c !== cell.c : editing.cell) return undefined;
    // Not the id: it changes when the edits are saved (the editor stays open).
    const key = String(editing.n);
    if (cell && b.type === "table") {
      const paras = b.rows[cell.r]?.cells[cell.c]?.paras;
      if (!paras?.length) return undefined;
      return (
        <Suspense fallback={paras.map((p) => <ParaView key={p.id} para={p} images={images} />)}>
          <WordBlockEditor
            key={key}
            paras={paras}
            images={images}
            at={editing.at}
            offset={editing.offset}
            onCommit={(units) => edit({ kind: "edit", id: b.id, cell, paras: units, prefix: newPrefix() }, "编辑表格文字")}
            onClose={() => setEditing(null)}
            onReady={onReady}
            onMarks={onMarks}
            typedAhead={takeTyped}
          />
        </Suspense>
      );
    }
    if (b.type !== "p") return undefined;
    const i = indexOf(b.id);
    const prev = blocks[i - 1];
    const next = blocks[i + 1];
    return (
      <Suspense fallback={<ParaView para={b} images={images} marker={b.list ? (numbers.get(b.id) ?? "•") : undefined} />}>
        <WordBlockEditor
          key={key}
          paras={[b]}
          images={images}
          marker={b.list ? (numbers.get(b.id) ?? "•") : undefined}
          at={editing.at}
          offset={editing.offset}
          onCommit={(units) => edit({ kind: "edit", id: b.id, paras: units, prefix: newPrefix() }, "编辑文字")}
          onSplit={(before, after) => {
            const prefix = newPrefix();
            edit({ kind: "edit", id: b.id, paras: [before, after], prefix }, "编辑文字");
            open({ id: `${prefix}1`, offset: 0 });
          }}
          onMergeBack={
            editablePara(prev)
              ? (units) => {
                  const head = paraUnits(prev);
                  edit({ kind: "edit", id: prev.id, paras: [[...head, ...units]], merge: [b.id], prefix: newPrefix() }, "合并段落", {
                    kind: "edit",
                    id: b.id,
                    paras: [units],
                    prefix: newPrefix(),
                  });
                  open({ id: prev.id, offset: unitLength(head) });
                }
              : undefined
          }
          onMergeForward={
            editablePara(next)
              ? (units) => {
                  edit({ kind: "edit", id: b.id, paras: [[...units, ...paraUnits(next)]], merge: [next.id], prefix: newPrefix() }, "合并段落", {
                    kind: "edit",
                    id: b.id,
                    paras: [units],
                    prefix: newPrefix(),
                  });
                  open({ id: b.id, offset: unitLength(units) });
                }
              : undefined
          }
          onClose={() => setEditing(null)}
          onReady={onReady}
          onMarks={onMarks}
          typedAhead={takeTyped}
        />
      </Suspense>
    );
  };

  const currentBlock = current ? blocks.find((b) => b.id === current) : undefined;
  const insertBelow = (id: string) => {
    const prefix = newPrefix();
    edit({ kind: "insert", after: id, markdown: "", prefix }, "插入段落");
    open({ id: `${prefix}0`, offset: 0 });
  };
  const remove = (id: string) => {
    const b = blocks.find((x) => x.id === id);
    if (editing?.id === id) {
      // Its text goes with it: the editor mustn't hand it over (to a block that's gone) when it closes.
      handle.current?.discard();
      setEditing(null);
    }
    edit({ kind: "delete", ids: [id] }, b?.type === "table" ? "删除表格" : "删除段落");
  };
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
  const page = (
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
        onMouseUp={(e) => {
          report();
          if (!inline) onClickEdit(e);
        }}
        onKeyUp={report}
        onContextMenu={(e) => {
          if (!canEdit) return;
          const target = e.target as Element;
          const td = target.closest("td[data-r]");
          const id = blockIdOf(target);
          if (!td || !id || blocks.find((b) => b.id === id)?.type !== "table") return;
          e.preventDefault();
          setMenu({ x: e.clientX, y: e.clientY, id, r: Number(td.getAttribute("data-r")) });
        }}
      >
        {inline && (
          <Suspense fallback={blocks.map((b) => <BlockView key={b.id} block={b} images={images} numbers={numbers} />)}>
            <WordDocEditor
              blocks={blocks}
              images={images}
              gen={gen}
              onEdit={(ops, label, g) => onEdit?.(ops, label, g)}
              onReady={onDocReady}
              onMarks={onMarks}
              onCaret={onCaret}
              onHistory={onHistory}
            />
          </Suspense>
        )}
        {!inline && blocks.length === 0 && <p className="text-muted-foreground">（空文档）</p>}
        {!inline && canEdit && blocks.length === 0 && (
          <button type="button" className="text-sm text-primary hover:underline" onClick={() => {
            const prefix = newPrefix();
            edit({ kind: "insert", markdown: "", prefix }, "插入段落");
            open({ id: `${prefix}0`, offset: 0 });
          }}>
            添加段落
          </button>
        )}
        {!inline && blocks.map((b, i) => {
          if (b.type === "opaque" && b.hidden) return null;
          const editor = b.type === "p" ? editorFor(b) : undefined;
          return (
            <div
              key={keys[i]}
              data-block-id={b.id}
              className={cn("group/block relative rounded-sm", canEdit && "cursor-text")}
            >
              {canEdit && <BlockTools onInsert={() => insertBelow(b.id)} onDelete={b.type === "p" && b.locked ? undefined : () => remove(b.id)} />}
              {editor ?? <BlockView block={b} images={images} numbers={numbers} cellContent={b.type === "table" ? (r, c) => editorFor(b, { r, c }) : undefined} />}
            </div>
          );
        })}
      </article>
      {menu && (
        <div
          className="fixed z-50 min-w-36 rounded-md border bg-popover p-1 text-sm text-popover-foreground shadow-md"
          style={{ left: Math.min(menu.x, window.innerWidth - 160), top: Math.min(menu.y, window.innerHeight - 150) }}
          onPointerDown={(e) => e.stopPropagation()}
        >
          {(
            [
              ["above", "在上方插入行"],
              ["below", "在下方插入行"],
              ["delete", "删除此行"],
              ["table", "删除表格"],
            ] as const
          ).map(([key, label]) => (
            <button
              key={key}
              type="button"
              className={cn("flex w-full rounded-sm px-2 py-1.5 text-left hover:bg-accent", (key === "delete" || key === "table") && "text-destructive")}
              onClick={() => {
                const t = blocks.find((b) => b.id === menu.id);
                setMenu(null);
                if (t?.type !== "table") return;
                if (key === "table") return remove(t.id);
                // A cell being edited hands its text over first: rows moving would put it in another cell.
                if (editing?.id === t.id) {
                  handle.current?.commit();
                  handle.current?.discard();
                  setEditing(null);
                }
                if (key === "delete") return edit({ kind: "deleteRows", id: t.id, rows: [menu.r] }, "删除表格行");
                const cols = t.rows[menu.r]?.cells.length ?? 1;
                edit({ kind: "addRows", id: t.id, at: key === "above" ? menu.r : menu.r + 1, rows: [Array<string>(cols).fill("")], prefix: newPrefix() }, "插入表格行");
              }}
            >
              {label}
            </button>
          ))}
        </div>
      )}
    </div>
  );
  if (print || (!canEdit && !readOnlyReason)) return page;
  return (
    <div className="flex min-h-0 flex-1 flex-col">
      {canEdit ? (
        <WordToolbar
          marks={editing || inline ? marks : {}}
          para={
            inline
              ? caret
                ? { type: "p", id: caret.id ?? "", role: caret.role, align: caret.align, list: caret.list, runs: [] }
                : undefined
              : currentBlock?.type === "p" && !currentBlock.locked
                ? currentBlock
                : undefined
          }
          textActive={!!editing || inline}
          onMark={(m) => (inline ? docHandle.current?.toggle(m) : handle.current?.toggle(m))}
          onStyle={(a) => (inline ? docHandle.current?.setStyle(a) : handle.current?.setStyle(a))}
          onParagraph={(op, label) => {
            if (!inline) return currentBlock && edit({ kind: "style", ids: [currentBlock.id], ...op }, label);
            const ids = docHandle.current?.selectedParagraphs() ?? [];
            if (ids.length) onEdit?.({ kind: "style", ids, ...op }, label, gen);
          }}
          extra={
            <label className="ml-auto flex cursor-pointer items-center gap-1 text-xs select-none" title="整篇文档作为一个编辑器（实验）：光标可在段落间移动，可跨段选择和删除">
              <input
                type="checkbox"
                className="size-3"
                checked={inlineOn}
                onChange={(e) => {
                  const on = e.target.checked;
                  // Hand over what's typed before the editors change places.
                  handle.current?.commit();
                  docHandle.current?.commit();
                  setInlineOn(on);
                  try {
                    localStorage.setItem(INLINE_KEY, on ? "1" : "0");
                  } catch {
                    // Not remembered: fine.
                  }
                }}
              />
              整页编辑（实验）
            </label>
          }
        />
      ) : (
        <div className="flex h-8 shrink-0 items-center border-b px-3 text-xs text-muted-foreground">{readOnlyReason}</div>
      )}
      {page}
    </div>
  );
}

/** Hover tools left of a block: insert a paragraph below, delete the block. */
function BlockTools({ onInsert, onDelete }: { onInsert: () => void; onDelete?: () => void }) {
  return (
    <div
      data-word-tools
      // Flush with the block's left edge (the gap is padding): the pointer never leaves the block on its way here.
      className="absolute top-0.5 right-full hidden items-center gap-0.5 pr-1.5 pl-2 group-hover/block:flex"
      onMouseDown={(e) => e.preventDefault()}
    >
      <button type="button" title="在下方插入段落" className="flex size-5 items-center justify-center rounded text-muted-foreground hover:bg-accent hover:text-foreground" onClick={onInsert}>
        <Plus className="size-3.5" />
      </button>
      {onDelete && (
        <button type="button" title="删除" className="flex size-5 items-center justify-center rounded text-muted-foreground hover:bg-accent hover:text-destructive" onClick={onDelete}>
          <Trash2 className="size-3.5" />
        </button>
      )}
    </div>
  );
}

export type CellContent = (r: number, c: number) => ReactNode | undefined;

export function BlockView({
  block: b,
  images,
  numbers,
  cellContent,
}: {
  block: WordBlock;
  images: Record<string, string>;
  numbers?: Map<string, string>;
  /** Replaces the content of a table cell (the editor). */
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
                  {cellContent?.(ri, ci) ?? c.paras.map((p) => <ParaView key={p.id} para={p} images={images} />)}
                </td>
              ))}
            </tr>
          ))}
        </tbody>
      </table>
    </div>
  );
}
