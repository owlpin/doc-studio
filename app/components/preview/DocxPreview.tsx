import { ImageOff, Plus } from "lucide-react";
import { type CSSProperties, lazy, type MouseEvent as ReactMouseEvent, type MutableRefObject, type ReactNode, Suspense, useCallback, useEffect, useMemo, useRef, useState } from "react";
import { MOD } from "@/lib/keys";
import type { WordBlock, WordOp } from "@/lib/bridge";
import { cn } from "@/lib/utils";
import { gridStarts, type InlineRun, type Marks, type Para, type Run, type TableBlock } from "../../../agent/lib/formats/word/model";
import { listNumbers } from "../../../agent/lib/formats/word/text";
import type { CaretMarks } from "./wordSchema";
import type { CellMove, WordCellHandle } from "./WordCellEditor";
import type { CaretPara, RenderCell, WordDocHandle } from "./WordDocEditor";
import { renameBlockId, type WordRenames } from "../../../agent/lib/drafts/word-ops";
import { WordToolbar } from "./WordToolbar";
import { CELL_EDITOR_ATTR } from "./wordEditorDom";

const loadDocEditor = () => import("./WordDocEditor");
const WordDocEditor = lazy(loadDocEditor);
const loadCellEditor = () => import("./WordCellEditor");
const WordCellEditor = lazy(loadCellEditor);

const inCellEditor = (node: Node | null | undefined) => !!(node instanceof Element ? node : node?.parentElement)?.closest(`[${CELL_EDITOR_ATTR}]`);

/** The table cell being edited (its own editor, inside the document editor's table). */
type EditingCell = { id: string; r: number; c: number; at?: { x: number; y: number }; n: number; gen: number };

export type TableAction = "rowAbove" | "rowBelow" | "colLeft" | "colRight" | "deleteRow" | "deleteCol" | "deleteTable";
/** The table menu (right click in a cell, the toolbar's table button). */
export const TABLE_MENU: ([TableAction, string] | "-")[] = [
  ["rowAbove", "在上方插入行"],
  ["rowBelow", "在下方插入行"],
  ["colLeft", "在左侧插入列"],
  ["colRight", "在右侧插入列"],
  "-",
  ["deleteRow", "删除此行"],
  ["deleteCol", "删除此列"],
  ["deleteTable", "删除表格"],
];

/** A fresh id prefix for blocks a manual edit creates (stored in the op, so the edit replays the same). */
const newPrefix = () => `n${Date.now().toString(36)}${Math.random().toString(36).slice(2, 6)}_`;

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
  /** The document is an editor, with a toolbar and table tools. */
  editable?: boolean;
  /** Why it can't be edited now (shown in place of the toolbar). */
  readOnlyReason?: string;
  /** A manual edit (shown at once by the caller, then saved). */
  /**
   * `gen`: the generation the op's block ids come from (this render's: an editor closing hands over
   * its text with the ids it was showing). Several ops are one change.
   */
  onEdit?: (op: WordOp | WordOp[], label: string, gen: number) => void;
  /** Undo / redo of the draft (the document editor's own history is used up). */
  onHistory?: (cmd: "undo" | "redo") => void;
  /** Something the user tried that can't be done (e.g. joining paragraphs at a section break). */
  onNotice?: (message: string) => void;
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

/**
 * A Word-like rendering of the block model; when `editable`, the whole document is one editor
 * (WordDocEditor), with a toolbar, and a table cell clicked gets an editor of its own.
 */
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
  onNotice,
}: DocxPreviewProps) {
  const numbers = useMemo(() => listNumbers(blocks), [blocks]);
  /** The document is shown in the editor (read-only while it can't be changed, so it isn't started again). */
  const live = !!onEdit && !print;
  const canEdit = editable && live;
  const docHandle = useRef<WordDocHandle | null>(null);
  const onDocReady = useCallback((h: WordDocHandle | null) => {
    docHandle.current = h;
  }, []);
  const cellHandle = useRef<WordCellHandle | null>(null);
  const onCellReady = useCallback((h: WordCellHandle | null) => {
    cellHandle.current = h;
  }, []);
  /** The paragraph the caret is in (the paragraph tools act on the selected paragraphs). */
  const [caret, setCaret] = useState<CaretPara | null>(null);
  const caretKey = useRef("");
  const onCaret = useCallback((c: CaretPara | null) => {
    const key = JSON.stringify(c);
    if (key === caretKey.current) return;
    caretKey.current = key;
    setCaret(c);
  }, []);
  const [marks, setMarks] = useState<CaretMarks>({});
  const marksKey = useRef("{}");
  const onMarks = useCallback((m: CaretMarks) => {
    const key = JSON.stringify(m);
    if (key === marksKey.current) return;
    marksKey.current = key;
    setMarks(m);
  }, []);

  const [cellState, setCell] = useState<EditingCell | null>(null);
  // Saving the edits numbers the blocks again: follow the edited table to its new id.
  const cell = useMemo(() => {
    if (!cellState || cellState.gen === gen) return cellState;
    const id = renameBlockId(cellState.id, renames.slice(cellState.gen));
    return id ? { ...cellState, id, gen } : null;
  }, [cellState, gen, renames]);
  useEffect(() => {
    if (cell !== cellState) setCell(cell);
  }, [cell, cellState]);
  const seq = useRef(0);
  const openCell = useCallback((c: Omit<EditingCell, "n" | "gen">) => setCell({ ...c, n: ++seq.current, gen }), [gen]);

  useEffect(() => {
    if (!commitRef) return;
    commitRef.current = () => {
      cellHandle.current?.commit();
      docHandle.current?.commit();
    };
    return () => {
      commitRef.current = null;
    };
  }, [commitRef]);
  const [menu, setMenu] = useState<{ x: number; y: number; id: string; r: number; c: number } | null>(null);
  useEffect(() => {
    if (live) void loadDocEditor().catch(() => {});
  }, [live]);
  // The cell editor takes a moment to start the first time: keep what's typed meanwhile and hand it over.
  const typed = useRef("");
  const takeTyped = useCallback(() => {
    const t = typed.current;
    typed.current = "";
    return t;
  }, []);
  useEffect(() => {
    typed.current = "";
    if (!cellState) return;
    const onKey = (e: KeyboardEvent) => {
      // Only while the editor is starting: once it's there, keys elsewhere are the page's.
      if (cellHandle.current || inCellEditor(document.activeElement)) return;
      if (e.key.length !== 1 || e.metaKey || e.ctrlKey || e.altKey || e.isComposing) return;
      typed.current += e.key;
      e.preventDefault();
    };
    window.addEventListener("keydown", onKey, true);
    return () => window.removeEventListener("keydown", onKey, true);
  }, [cellState]);
  // Not editable any more (the AI started, another document…): close the cell editor, handing over its text.
  useEffect(() => {
    if (!canEdit) setCell(null);
  }, [canEdit]);
  // The edited table is gone (deleted, undone): nothing to edit.
  const editedTable = cell ? blocks.find((b) => b.id === cell.id) : undefined;
  useEffect(() => {
    if (cell && editedTable?.type !== "table") setCell(null);
  }, [cell, editedTable]);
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

  const edit = (op: WordOp, label: string) => {
    // What was typed in the document goes first: the op is made on the blocks shown.
    docHandle.current?.commit();
    onEdit?.(op, label, gen);
  };
  /** Close the cell editor of table `id` first: rows moving would put its text in another cell. */
  const closeCell = (id: string, keep: boolean) => {
    if (cell?.id !== id) return;
    if (keep) cellHandle.current?.commit();
    cellHandle.current?.discard();
    setCell(null);
  };

  /** A row / column change of table `id` at cell (r, c), from the table menu or the toolbar. */
  const tableAction = (action: TableAction, id: string, r: number, c: number) => {
    const t = blocks.find((b) => b.id === id);
    if (t?.type !== "table") return;
    // Its text goes with a deleted table; otherwise it's handed over before the rows / columns move.
    closeCell(t.id, action !== "deleteTable");
    const row = t.rows[r];
    const start = row ? (gridStarts(row)[c] ?? 0) : 0;
    const span = row?.cells[c]?.span ?? 1;
    switch (action) {
      case "deleteTable":
        return edit({ kind: "delete", ids: [t.id] }, "删除表格");
      case "deleteRow":
        return edit({ kind: "deleteRows", id: t.id, rows: [r] }, "删除表格行");
      case "rowAbove":
      case "rowBelow":
        return edit(
          { kind: "addRows", id: t.id, at: action === "rowAbove" ? r : r + 1, rows: [Array<string>(row?.cells.length ?? 1).fill("")], prefix: newPrefix() },
          "插入表格行",
        );
      case "colLeft":
      case "colRight":
        return edit({ kind: "addCols", id: t.id, at: action === "colLeft" ? start : start + span, count: 1, prefix: newPrefix() }, "插入表格列");
      case "deleteCol":
        return edit({ kind: "deleteCols", id: t.id, cols: Array.from({ length: span }, (_, k) => start + k) }, "删除表格列");
    }
  };

  /** A table just inserted from the toolbar: its first cell is opened once it's shown. */
  const insertedTable = useRef<string | null>(null);
  const insertTable = (rows: number, cols: number) => {
    const prefix = newPrefix();
    // After the paragraph the caret is in (handing over what was typed first, so it has its id).
    const after = docHandle.current?.selectedParagraphs().at(-1) ?? caret?.id ?? blocks.at(-1)?.id;
    const markdown = Array.from({ length: rows }, () => `|${" |".repeat(cols)}`).join("\n");
    insertedTable.current = `${prefix}0`;
    onEdit?.({ kind: "insert", markdown, prefix, ...(after ? { after } : {}) }, "插入表格", gen);
  };
  useEffect(() => {
    const id = insertedTable.current;
    const t = id ? blocks.find((b) => b.id === id) : undefined;
    if (t?.type !== "table") return;
    insertedTable.current = null;
    openCell({ id: t.id, r: 0, c: 0 });
  }, [blocks, openCell]);

  /**
   * Tab / Shift+Tab: the next / previous cell (Tab in the last cell adds a row, as in Word);
   * ↑ / ↓ at the first / last line: the cell above / below. False: there's none.
   */
  const moveCell = (dir: CellMove): boolean => {
    if (!cell) return false;
    const t = blocks.find((b) => b.id === cell.id);
    if (t?.type !== "table") return false;
    const open = (r: number, c: number) => (openCell({ id: t.id, r, c }), true);
    const usable = (r: number, c: number) => {
      const x = t.rows[r]?.cells[c];
      return !!x && !x.locked && x.vMerge !== "continue";
    };
    if (dir === "next" || dir === "prev") {
      const order = t.rows.flatMap((row, r) => row.cells.map((_, c) => [r, c] as const)).filter(([r, c]) => usable(r, c));
      const k = order.findIndex(([r, c]) => r === cell.r && c === cell.c);
      const to = order[dir === "next" ? k + 1 : k - 1];
      if (to) return open(to[0], to[1]);
      if (dir === "prev") return false;
      cellHandle.current?.commit();
      const last = t.rows.at(-1);
      onEdit?.({ kind: "addRows", id: t.id, at: t.rows.length, rows: [Array<string>(last?.cells.length ?? 1).fill("")], prefix: newPrefix() }, "插入表格行", gen);
      return open(t.rows.length, 0);
    }
    const row = t.rows[cell.r];
    const g = row ? gridStarts(row)[cell.c] : undefined;
    if (g === undefined) return false;
    for (let r = cell.r + (dir === "down" ? 1 : -1); r >= 0 && r < t.rows.length; r += dir === "down" ? 1 : -1) {
      const other = t.rows[r]!;
      const starts = gridStarts(other);
      const c = starts.findIndex((s, k) => g >= s && g < s + (other.cells[k]!.span ?? 1));
      if (c < 0) return false;
      // Going up through a vertically merged cell: on to where it starts.
      if (other.cells[c]!.vMerge === "continue") continue;
      return usable(r, c) ? open(r, c) : false;
    }
    return false;
  };

  /** Where the mouse was pressed: a release far from it is a drag (a selection, for the chat), not a click. */
  const pressed = useRef<{ x: number; y: number } | null>(null);
  /** A click in a table cell opens its editor. */
  const onClickCell = (e: ReactMouseEvent) => {
    if (!canEdit || e.button !== 0) return;
    const target = e.target as Element;
    if (inCellEditor(target)) return;
    const td = target.closest("td[data-r]");
    const id = blockIdOf(target);
    const b = id ? blocks.find((x) => x.id === id) : undefined;
    if (!td || !id || b?.type !== "table" || b.locked) return void (cell && setCell(null));
    // Not the DOM selection: the document editor draws a selected table as one.
    const p = pressed.current;
    if (p && Math.hypot(e.clientX - p.x, e.clientY - p.y) > 4) return;
    const r = Number(td.getAttribute("data-r"));
    const c = Number(td.getAttribute("data-c"));
    if (b.rows[r]?.cells[c]?.locked) return;
    openCell({ id, r, c, at: { x: e.clientX, y: e.clientY } });
  };

  const renderCell: RenderCell = (id, r, c) => {
    if (!cell || cell.id !== id || cell.r !== r || cell.c !== c) return undefined;
    const t = blocks.find((b) => b.id === id);
    const paras = t?.type === "table" ? t.rows[r]?.cells[c]?.paras : undefined;
    if (!paras?.length) return undefined;
    return (
      <Suspense fallback={paras.map((p) => <ParaView key={p.id} para={p} images={images} />)}>
        <WordCellEditor
          // Not the id: it changes when the edits are saved (the editor stays open).
          key={cell.n}
          paras={paras}
          images={images}
          at={cell.at}
          onCommit={(units) => edit({ kind: "edit", id: cell.id, cell: { r, c }, paras: units, prefix: newPrefix(), links: true }, "编辑表格文字")}
          onClose={() => setCell(null)}
          onMove={moveCell}
          onReady={onCellReady}
          onMarks={onMarks}
          typedAhead={takeTyped}
        />
      </Suspense>
    );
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
  /** The selection last handed to onSelect (it stays the conversation's context until replaced). */
  const reported = useRef<{ from: string; to: string; text: string } | null>(null);
  const report = () => {
    if (!onSelect) return;
    const sel = window.getSelection();
    const text = sel?.toString().trim() ?? "";
    const a = blockIdOf(sel?.anchorNode ?? null);
    const b = blockIdOf(sel?.focusNode ?? null);
    if (!sel || sel.isCollapsed || !text || !a || !b) {
      setPinAt(null);
      reported.current = null;
      return onSelect(null);
    }
    const rects = sel.getRangeAt(0).getClientRects();
    const last = rects[rects.length - 1];
    setPinAt(last ? { x: last.right, y: last.bottom } : null);
    const ia = blocks.findIndex((x) => x.id === a);
    const ib = blocks.findIndex((x) => x.id === b);
    reported.current = ia <= ib ? { from: a, to: b, text } : { from: b, to: a, text };
    onSelect(reported.current);
  };
  // The content changed under the selection (an undo, the AI rewriting it): if the selected text is
  // gone, drop it, so the conversation isn't handed text the document no longer has.
  useEffect(() => {
    const s = reported.current;
    const root = articleRef.current;
    if (!s || !root || !onSelect) return;
    const raf = requestAnimationFrame(() => {
      const ia = blocks.findIndex((x) => x.id === s.from);
      const ib = blocks.findIndex((x) => x.id === s.to);
      const squeeze = (t: string) => t.replace(/\s+/g, "");
      let have = "";
      if (ia >= 0 && ib >= ia)
        for (const blk of blocks.slice(ia, ib + 1)) have += root.querySelector(`[data-block-id="${CSS.escape(blk.id)}"]`)?.textContent ?? "";
      if (have && squeeze(have).includes(squeeze(s.text))) return;
      reported.current = null;
      setPinAt(null);
      onSelect(null);
    });
    return () => cancelAnimationFrame(raf);
    // only when the content changes; onSelect is a fresh closure each render
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [blocks]);
  const staticBlocks = () => blocks.map((b) => (b.type === "opaque" && b.hidden ? null : <BlockView key={b.id} block={b} images={images} numbers={numbers} />));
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
        onMouseDown={(e) => (pressed.current = { x: e.clientX, y: e.clientY })}
        onMouseUp={(e) => {
          report();
          onClickCell(e);
        }}
        onKeyUp={report}
        onContextMenu={(e) => {
          if (!canEdit) return;
          const target = e.target as Element;
          const td = target.closest("td[data-r]");
          const id = blockIdOf(target);
          if (!td || !id || blocks.find((b) => b.id === id)?.type !== "table") return;
          e.preventDefault();
          setMenu({ x: e.clientX, y: e.clientY, id, r: Number(td.getAttribute("data-r")), c: Number(td.getAttribute("data-c")) });
        }}
      >
        {live ? (
          <Suspense fallback={staticBlocks()}>
            <WordDocEditor
              blocks={blocks}
              images={images}
              gen={gen}
              onEdit={(ops, label, g) => onEdit?.(ops, label, g)}
              onReady={onDocReady}
              onMarks={onMarks}
              onCaret={onCaret}
              onHistory={onHistory}
              onNotice={onNotice}
              renderCell={renderCell}
              editingTable={cell?.id}
              editable={canEdit}
            />
          </Suspense>
        ) : blocks.length === 0 ? (
          <p className="text-muted-foreground">（空文档）</p>
        ) : (
          staticBlocks()
        )}
      </article>
      {menu && (
        <div
          className="fixed z-50 min-w-36 rounded-md border bg-popover p-1 text-sm text-popover-foreground shadow-md"
          style={{ left: Math.min(menu.x, window.innerWidth - 160), top: Math.min(menu.y, window.innerHeight - 290) }}
          onPointerDown={(e) => e.stopPropagation()}
        >
          {TABLE_MENU.map((item, k) =>
            item === "-" ? (
              <div key={k} className="-mx-1 my-1 h-px bg-border" />
            ) : (
              <button
                key={item[0]}
                type="button"
                className={cn("flex w-full rounded-sm px-2 py-1.5 text-left hover:bg-accent", item[0].startsWith("delete") && "text-destructive")}
                onClick={() => {
                  setMenu(null);
                  tableAction(item[0], menu.id, menu.r, menu.c);
                }}
              >
                {item[1]}
              </button>
            ),
          )}
        </div>
      )}
    </div>
  );
  if (print || (!canEdit && !readOnlyReason)) return page;
  return (
    <div className="flex min-h-0 flex-1 flex-col">
      {canEdit ? (
        <WordToolbar
          marks={marks}
          // In a table cell the paragraph tools are off (they act on the document's paragraphs).
          para={!cell && caret ? { type: "p", id: caret.id ?? "", role: caret.role, align: caret.align, list: caret.list, runs: [] } : undefined}
          textActive
          onMark={(m) => (cell ? cellHandle.current?.toggle(m) : docHandle.current?.toggle(m))}
          onStyle={(a) => (cell ? cellHandle.current?.setStyle(a) : docHandle.current?.setStyle(a))}
          onLink={(url) => (cell ? cellHandle.current?.setLink(url) : docHandle.current?.setLink(url))}
          onParagraph={(op, label) => {
            const ids = docHandle.current?.selectedParagraphs() ?? [];
            if (ids.length) onEdit?.({ kind: "style", ids, ...op }, label, gen);
          }}
          inTable={!!cell}
          onTable={(action) => cell && tableAction(action, cell.id, cell.r, cell.c)}
          onInsertTable={insertTable}
        />
      ) : (
        <div className="flex h-8 shrink-0 items-center border-b px-3 text-xs text-muted-foreground">{readOnlyReason}</div>
      )}
      {page}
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
    fontFamily: m.font ? `"${m.font.replace(/"/g, "")}", sans-serif` : undefined,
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
  const starts = table.rows.map(gridStarts);
  /** Rows a vertically merged cell covers: itself and the "continue" cells below it. */
  const rowSpan = (ri: number, ci: number) => {
    const g = starts[ri]![ci]!;
    let n = 1;
    while (table.rows[ri + n]?.cells[starts[ri + n]!.indexOf(g)]?.vMerge === "continue") n++;
    return n;
  };
  return (
    <div className="my-3 overflow-x-auto">
      <table className="w-full border-collapse text-sm leading-6">
        <tbody>
          {table.rows.map((r, ri) => (
            <tr key={ri}>
              {r.gridBefore ? <td colSpan={r.gridBefore} /> : null}
              {r.cells.map((c, ci) =>
                // Covered by the merged cell above.
                c.vMerge === "continue" && ri > 0 ? null : (
                  <td
                    key={ci}
                    data-r={ri}
                    data-c={ci}
                    colSpan={c.span}
                    rowSpan={c.vMerge === "restart" ? rowSpan(ri, ci) : undefined}
                    className="border border-border px-2 py-1 align-top"
                  >
                    {cellContent?.(ri, ci) ?? c.paras.map((p) => <ParaView key={p.id} para={p} images={images} />)}
                  </td>
                ),
              )}
            </tr>
          ))}
        </tbody>
      </table>
    </div>
  );
}
