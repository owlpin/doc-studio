import { useEffect, useRef, useState } from "react";
import { Button } from "@/components/ui/button";
import { Dialog, DialogContent, DialogDescription, DialogFooter, DialogHeader, DialogTitle } from "@/components/ui/dialog";
import { Input } from "@/components/ui/input";

/** 存为版本: asks for the version's name (prefilled); `onSave` rejects with a message to show. */
export function SaveVersionDialog({
  open,
  ext,
  defaultName,
  onClose,
  onSave,
}: {
  open: boolean;
  ext: string;
  /** "原名（版本 N）", null while it loads. */
  defaultName: string | null;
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
    if (!open || defaultName === null) return;
    setName(defaultName);
    requestAnimationFrame(() => input.current?.select());
  }, [open, defaultName]);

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
          <DialogTitle>存为版本</DialogTitle>
          <DialogDescription>把当前内容另存为一个独立的版本，挂在这个文档下面，之后可以对比或单独修改。</DialogDescription>
        </DialogHeader>
        <div className="flex items-center gap-2">
          <Input
            ref={input}
            value={name}
            maxLength={120}
            aria-label="版本名"
            disabled={defaultName === null}
            onChange={(e) => setName(e.target.value)}
            onKeyDown={(e) => {
              if (e.key === "Enter" && !e.nativeEvent.isComposing) {
                e.preventDefault();
                void submit();
              }
            }}
          />
          <span className="shrink-0 text-sm text-muted-foreground">.{ext}</span>
        </div>
        {error && <p className="text-sm text-destructive">{error}</p>}
        <DialogFooter>
          <Button variant="ghost" onClick={onClose}>
            取消
          </Button>
          <Button onClick={() => void submit()} disabled={!name.trim() || busy}>
            存为版本
          </Button>
        </DialogFooter>
      </DialogContent>
    </Dialog>
  );
}
