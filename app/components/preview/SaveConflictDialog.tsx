import { Button } from "@/components/ui/button";
import { Dialog, DialogContent, DialogDescription, DialogFooter, DialogHeader, DialogTitle } from "@/components/ui/dialog";

/**
 * 保存 found the original changed elsewhere since the working copy was last synced with it:
 * the user picks which side wins (nothing is lost either way: the losing side stays in the history).
 */
export function SaveConflictDialog({
  name,
  open,
  busy,
  onPull,
  onOverwrite,
  onSaveAs,
  onClose,
  converted,
}: {
  name: string;
  /** The copy is of another type than the original (e.g. a CSV now .xlsx): saving makes a new file next to it, named this. */
  converted?: string | null;
  open: boolean;
  busy: boolean;
  onPull: () => void;
  onOverwrite: () => void;
  onSaveAs: () => void;
  onClose: () => void;
}) {
  return (
    <Dialog open={open} onOpenChange={(o) => !o && !busy && onClose()}>
      <DialogContent className="sm:max-w-md">
        <DialogHeader>
          <DialogTitle>原文件已在别处被修改</DialogTitle>
          <DialogDescription>
            {converted
              ? `「${converted}」在你上次保存后，被 Excel / Word / WPS 等程序改过。副本已是另一种格式，保存会在它旁边另存一个文件，并从此改存到那个文件，原文件的这些修改不会进到副本里。`
              : `「${name}」在你上次保存后，被 Excel / Word / WPS 等程序改过。直接保存会覆盖那些修改。`}
          </DialogDescription>
        </DialogHeader>
        <ul className="grid gap-1.5 text-xs text-muted-foreground">
          <li>
            <span className="font-medium text-foreground">更新副本</span>：用原文件的内容替换这里的副本，副本里还没保存的修改留在变更记录里。
          </li>
          <li>
            {converted ? (
              <>
                <span className="font-medium text-foreground">仍然保存</span>：在原文件旁边另存，原文件保持不动。
              </>
            ) : (
              <>
                <span className="font-medium text-foreground">仍然覆盖</span>：把副本写入原文件，原文件被覆盖前的内容先存进变更记录。
              </>
            )}
          </li>
          <li>
            <span className="font-medium text-foreground">另存为</span>：两边都不动，把副本存成另一个文件。
          </li>
        </ul>
        <DialogFooter>
          <Button variant="ghost" size="sm" disabled={busy} onClick={onSaveAs}>
            另存为…
          </Button>
          <Button variant="outline" size="sm" disabled={busy} onClick={onPull}>
            更新副本
          </Button>
          <Button variant="destructive" size="sm" disabled={busy} onClick={onOverwrite}>
            {converted ? "仍然保存" : "仍然覆盖"}
          </Button>
        </DialogFooter>
      </DialogContent>
    </Dialog>
  );
}
