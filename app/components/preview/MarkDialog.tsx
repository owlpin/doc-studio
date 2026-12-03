import { useEffect, useRef, useState } from "react";
import { Button } from "@/components/ui/button";
import { Dialog, DialogContent, DialogDescription, DialogFooter, DialogHeader, DialogTitle } from "@/components/ui/dialog";
import { Input } from "@/components/ui/input";

/** 标记此刻: asks for the mark's name (prefilled); `onSave` rejects with a message to show. */
export function MarkDialog({
  open,
  defaultName,
  onClose,
  onSave,
}: {
  open: boolean;
  defaultName: string;
  onClose: () => void;
  onSave: (name: string) => Promise<void>;
}) {
  const [name, setName] = useState("");
  const [error, setError] = useState<string | null>(null);
  const [busy, setBusy] = useState(false);
  const input = useRef<HTMLInputElement>(null);

  useEffect(() => {
    if (!open) return;
    setError(null);
    setBusy(false);
  }, [open]);
  useEffect(() => {
    if (!open) return;
    setName(defaultName);
    requestAnimationFrame(() => input.current?.select());
    // Only when it opens: the suggested name carries the time, which mustn't overwrite what is typed.
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [open]);

  async function submit() {
    if (!name.trim() || busy) return;
    setBusy(true);
    setError(null);
    try {
      await onSave(name.trim());
    } catch (e) {
      setError((e as Error).message.replace(/^Error invoking remote method '[^']+': (Error: )?/, ""));
      setBusy(false);
    }
  }

  return (
    <Dialog open={open} onOpenChange={(o) => !o && onClose()}>
      <DialogContent className="sm:max-w-sm">
        <DialogHeader>
          <DialogTitle>标记此刻</DialogTitle>
          <DialogDescription>给当前内容起个名字，记进变更记录。标记会一直保留，之后可以随时与当前对比或恢复。</DialogDescription>
        </DialogHeader>
        <div className="flex items-center gap-2">
          <Input
            ref={input}
            value={name}
            maxLength={60}
            aria-label="标记名"
            onChange={(e) => setName(e.target.value)}
            onKeyDown={(e) => {
              if (e.key === "Enter" && !e.nativeEvent.isComposing) {
                e.preventDefault();
                void submit();
              }
            }}
          />
        </div>
        {error && <p className="text-sm text-destructive">{error}</p>}
        <DialogFooter>
          <Button variant="ghost" onClick={onClose}>
            取消
          </Button>
          <Button onClick={() => void submit()} disabled={!name.trim() || busy}>
            标记
          </Button>
        </DialogFooter>
      </DialogContent>
    </Dialog>
  );
}
