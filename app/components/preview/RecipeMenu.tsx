import { BookMarked, Loader2, Pencil, Trash2 } from "lucide-react";
import { Popover } from "radix-ui";
import { useCallback, useEffect, useState } from "react";
import { Button } from "@/components/ui/button";
import { Tooltip, TooltipContent, TooltipTrigger } from "@/components/ui/tooltip";
import { bridge, type RecipeInfo } from "@/lib/bridge";
import { cn } from "@/lib/utils";

const ipcMessage = (e: unknown) => (e as Error).message.replace(/^Error invoking remote method '[^']+': (Error: )?/, "");

/**
 * Saved recipes for spreadsheets: apply one to the current sheet (it goes through the draft like
 * any AI change), rename or delete. Recipes are saved from the draft bar's "⋯ → 存为配方".
 */
export function RecipeMenu({
  docId,
  sheet,
  disabled,
  onApplied,
  flash,
}: {
  docId: string;
  sheet?: string;
  disabled?: boolean;
  /** After a recipe went into the draft (refresh the preview). */
  onApplied: () => void;
  flash: (message: string) => void;
}) {
  const [open, setOpen] = useState(false);
  const [recipes, setRecipes] = useState<RecipeInfo[] | null>(null);
  const [busy, setBusy] = useState<string | null>(null);
  const [renaming, setRenaming] = useState<{ id: string; name: string } | null>(null);
  const [confirmDelete, setConfirmDelete] = useState<string | null>(null);

  const load = useCallback(() => {
    bridge?.recipes.list().then(setRecipes, (e) => flash(ipcMessage(e)));
  }, [flash]);
  useEffect(() => {
    if (open) load();
    else {
      setRenaming(null);
      setConfirmDelete(null);
    }
  }, [open, load]);

  const apply = async (r: RecipeInfo) => {
    setBusy(r.id);
    try {
      const out = await bridge!.recipes.apply(docId, r.id, sheet);
      setOpen(false);
      onApplied();
      const tail = out.notes.length ? `；${out.notes.join("；")}` : "";
      flash(out.status === "pending" ? `已套用配方「${out.name}」，请在预览中确认修改${tail}` : `已套用配方「${out.name}」${tail}`);
    } catch (e) {
      flash(ipcMessage(e));
    } finally {
      setBusy(null);
    }
  };

  const rename = async () => {
    if (!renaming?.name.trim()) return;
    try {
      await bridge!.recipes.rename(renaming.id, renaming.name);
      setRenaming(null);
      load();
    } catch (e) {
      flash(ipcMessage(e));
    }
  };

  const remove = async (id: string) => {
    try {
      await bridge!.recipes.remove(id);
      setConfirmDelete(null);
      load();
    } catch (e) {
      flash(ipcMessage(e));
    }
  };

  return (
    <Popover.Root open={open} onOpenChange={setOpen}>
      <Tooltip>
        <TooltipTrigger asChild>
          <Popover.Trigger asChild>
            <Button variant="ghost" size="icon-sm" aria-label="配方" disabled={disabled}>
              <BookMarked />
            </Button>
          </Popover.Trigger>
        </TooltipTrigger>
        <TooltipContent>{disabled ? "请先接受或拒绝 AI 提议的修改" : "配方：套用保存过的处理步骤"}</TooltipContent>
      </Tooltip>
      <Popover.Portal>
        <Popover.Content
          align="end"
          sideOffset={4}
          className="z-50 flex max-h-[420px] w-80 flex-col rounded-md border bg-popover text-sm text-popover-foreground shadow-md"
        >
          <div className="border-b px-3 py-2">
            <div className="font-medium">配方</div>
            <div className="text-xs text-muted-foreground">把保存过的处理步骤套用到{sheet ? `「${sheet}」` : "当前工作表"}，结果进入草稿。</div>
          </div>
          <div className="min-h-0 flex-1 overflow-y-auto p-1">
            {recipes === null ? (
              <div className="flex justify-center py-6 text-muted-foreground">
                <Loader2 className="size-4 animate-spin" />
              </div>
            ) : recipes.length === 0 ? (
              <p className="px-2 py-4 text-xs text-muted-foreground">
                还没有配方。处理完一张表后，在草稿栏点「⋯ → 存为配方」，下次同样结构的表就能一键套用。
              </p>
            ) : (
              recipes.map((r) => (
                <div key={r.id} className="group rounded-sm px-2 py-1.5 hover:bg-accent/60">
                  {renaming?.id === r.id ? (
                    <input
                      autoFocus
                      value={renaming.name}
                      maxLength={40}
                      aria-label="配方名称"
                      className="h-7 w-full rounded border bg-background px-2 text-sm outline-none focus:ring-1 focus:ring-ring"
                      onChange={(e) => setRenaming({ id: r.id, name: e.target.value })}
                      onBlur={() => setRenaming(null)}
                      onKeyDown={(e) => {
                        if (e.key === "Enter" && !e.nativeEvent.isComposing) void rename();
                        else if (e.key === "Escape") {
                          e.stopPropagation();
                          setRenaming(null);
                        }
                      }}
                    />
                  ) : (
                    <div className="flex items-center gap-1">
                      <span className="min-w-0 flex-1 truncate font-medium" title={r.name}>
                        {r.name}
                      </span>
                      {confirmDelete === r.id ? (
                        <>
                          <Button variant="ghost" size="xs" onClick={() => setConfirmDelete(null)}>
                            取消
                          </Button>
                          <Button variant="destructive" size="xs" onClick={() => void remove(r.id)}>
                            删除
                          </Button>
                        </>
                      ) : (
                        <>
                          <Button
                            variant="ghost"
                            size="icon-xs"
                            aria-label="改名"
                            title="改名"
                            className="opacity-0 group-hover:opacity-100 focus-visible:opacity-100"
                            onClick={() => setRenaming({ id: r.id, name: r.name })}
                          >
                            <Pencil />
                          </Button>
                          <Button
                            variant="ghost"
                            size="icon-xs"
                            aria-label="删除"
                            title="删除"
                            className="opacity-0 group-hover:opacity-100 focus-visible:opacity-100"
                            onClick={() => setConfirmDelete(r.id)}
                          >
                            <Trash2 />
                          </Button>
                          <Button size="xs" disabled={busy !== null} onClick={() => void apply(r)}>
                            {busy === r.id ? <Loader2 className="animate-spin" /> : "套用"}
                          </Button>
                        </>
                      )}
                    </div>
                  )}
                  <div className={cn("mt-0.5 text-xs text-muted-foreground", renaming?.id === r.id && "mt-1")}>
                    {r.steps.length} 步 · 来自「{r.source}」 · {new Date(r.createdAt).toLocaleDateString("zh-CN")}
                  </div>
                  <ol className="mt-0.5 list-decimal space-y-0.5 pl-4 text-xs text-muted-foreground">
                    {r.steps.slice(0, 4).map((s, i) => (
                      <li key={i} className="truncate" title={s}>
                        {s}
                      </li>
                    ))}
                    {r.steps.length > 4 && <li className="list-none">……另 {r.steps.length - 4} 步</li>}
                  </ol>
                </div>
              ))
            )}
          </div>
        </Popover.Content>
      </Popover.Portal>
    </Popover.Root>
  );
}
