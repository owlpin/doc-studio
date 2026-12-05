/** A column's filter list, as Excel's: search, select all, a checkbox per value with its row count. */
import { useEffect, useMemo, useRef, useState } from "react";
import { bridge } from "@/lib/bridge";
import { Button } from "@/components/ui/button";

/** How a value shows in the list: blank as （空白）; leading / trailing spaces made visible (" 华南" is not "华南"). */
const label = (t: string) => (t === "" ? "（空白）" : t !== t.trim() ? `“${t}”` : t);

type Values = Awaited<ReturnType<NonNullable<typeof bridge>["filterValues"]>>;

export function SheetFilterPopover({
  docId,
  sheet,
  col,
  colName,
  x,
  y,
  onApply,
  onClose,
}: {
  docId: string;
  sheet: string;
  col: number;
  /** "B" or the header text, for the title. */
  colName: string;
  /** Where to show it (viewport pixels). */
  x: number;
  y: number;
  /** values: the texts to show ("" = blank); null: no criterion on this column. */
  onApply: (values: string[] | null) => void;
  onClose: () => void;
}) {
  const [data, setData] = useState<Values | null>(null);
  const [checked, setChecked] = useState<Set<string>>(new Set());
  const [search, setSearch] = useState("");
  const box = useRef<HTMLDivElement>(null);

  useEffect(() => {
    let stale = false;
    void bridge!
      .filterValues(docId, sheet, col)
      .then((d) => {
        if (stale) return;
        setData(d);
        setChecked(new Set(d.selected ?? d.values.map((v) => v.text)));
      })
      .catch(() => !stale && onClose());
    return () => {
      stale = true;
    };
  }, [docId, sheet, col, onClose]);

  // Closes on a click outside or Esc.
  useEffect(() => {
    const down = (e: PointerEvent) => !box.current?.contains(e.target as Node) && onClose();
    const key = (e: KeyboardEvent) => e.key === "Escape" && onClose();
    window.addEventListener("pointerdown", down);
    window.addEventListener("keydown", key);
    return () => {
      window.removeEventListener("pointerdown", down);
      window.removeEventListener("keydown", key);
    };
  }, [onClose]);

  const shown = useMemo(() => {
    const q = search.trim().toLowerCase();
    return (data?.values ?? []).filter((v) => !q || label(v.text).toLowerCase().includes(q));
  }, [data, search]);
  const allShownChecked = shown.length > 0 && shown.every((v) => checked.has(v.text));

  const apply = () => {
    if (!data) return;
    const all = data.values.every((v) => checked.has(v.text)) && data.total === data.values.length;
    onApply(all ? null : [...checked]);
  };

  return (
    <div
      ref={box}
      className="fixed z-50 flex w-64 flex-col gap-2 rounded-md border bg-popover p-2 text-sm text-popover-foreground shadow-md"
      style={{ left: Math.max(8, Math.min(x, window.innerWidth - 272)), top: Math.max(8, Math.min(y, window.innerHeight - 380)) }}
    >
      <div className="truncate text-xs text-muted-foreground">
        筛选「{data?.header !== null && data?.header !== undefined && data.header !== "" ? String(data.header) : colName}」
      </div>
      <input
        autoFocus
        data-own-undo
        className="h-7 rounded border bg-background px-2 text-xs outline-none focus:border-ring"
        placeholder="搜索"
        value={search}
        onChange={(e) => setSearch(e.target.value)}
        onKeyDown={(e) => e.key === "Enter" && !e.nativeEvent.isComposing && apply()}
      />
      <div className="h-56 overflow-y-auto rounded border p-1 text-xs">
        {!data ? (
          <div className="p-2 text-muted-foreground">加载中…</div>
        ) : (
          <>
            <label className="flex items-center gap-2 rounded px-1 py-0.5 hover:bg-accent">
              <input
                type="checkbox"
                checked={allShownChecked}
                onChange={() =>
                  setChecked((cur) => {
                    const next = new Set(cur);
                    for (const v of shown) allShownChecked ? next.delete(v.text) : next.add(v.text);
                    return next;
                  })
                }
              />
              {search ? "全选搜索结果" : "全选"}
            </label>
            {shown.map((v) => (
              <label key={v.text} className="flex items-center gap-2 rounded px-1 py-0.5 hover:bg-accent">
                <input
                  type="checkbox"
                  checked={checked.has(v.text)}
                  onChange={() =>
                    setChecked((cur) => {
                      const next = new Set(cur);
                      if (next.has(v.text)) next.delete(v.text);
                      else next.add(v.text);
                      return next;
                    })
                  }
                />
                <span className="min-w-0 flex-1 truncate whitespace-pre">{label(v.text)}</span>
                <span className="text-muted-foreground tabular-nums">{v.count}</span>
              </label>
            ))}
            {data.total > data.values.length && <div className="p-1 text-muted-foreground">只列出前 {data.values.length} 个值</div>}
          </>
        )}
      </div>
      <div className="flex items-center justify-between gap-2">
        <Button variant="ghost" size="sm" disabled={!data?.selected} onClick={() => onApply(null)}>
          清除此列筛选
        </Button>
        <div className="flex gap-1">
          <Button variant="ghost" size="sm" onClick={onClose}>
            取消
          </Button>
          <Button size="sm" disabled={!data || checked.size === 0} onClick={apply}>
            确定
          </Button>
        </div>
      </div>
    </div>
  );
}
