import { useEffect, useRef, useState } from "react";
import { Button } from "@/components/ui/button";
import { Dialog, DialogContent, DialogFooter, DialogHeader, DialogTitle } from "@/components/ui/dialog";
import { Input } from "@/components/ui/input";

export type BlankKind = "word" | "excel";

const LABEL: Record<BlankKind, { title: string; name: string; ext: string }> = {
  word: { title: "新建 Word 文档", name: "未命名文档", ext: ".docx" },
  excel: { title: "新建 Excel 表格", name: "未命名表格", ext: ".xlsx" },
};

/** Asks for the new document's name; `onCreate` rejects with a message to show. */
export function NewDocDialog({
  kind,
  onClose,
  onCreate,
}: {
  kind: BlankKind | null;
  onClose: () => void;
  onCreate: (kind: BlankKind, name: string) => Promise<void>;
}) {
  const [name, setName] = useState("");
  const [error, setError] = useState<string | null>(null);
  const [busy, setBusy] = useState(false);
  const input = useRef<HTMLInputElement>(null);

  useEffect(() => {
    if (!kind) return;
    setName(LABEL[kind].name);
    setError(null);
    setBusy(false);
    requestAnimationFrame(() => input.current?.select());
  }, [kind]);

  async function submit() {
    if (!kind || !name.trim() || busy) return;
    setBusy(true);
    setError(null);
    try {
      await onCreate(kind, name.trim());
    } catch (e) {
      setError((e as Error).message.replace(/^Error invoking remote method '[^']+': (Error: )?/, ""));
      setBusy(false);
    }
  }

  return (
    <Dialog open={kind !== null} onOpenChange={(open) => !open && onClose()}>
      <DialogContent className="sm:max-w-sm">
        <DialogHeader>
          <DialogTitle>{kind ? LABEL[kind].title : ""}</DialogTitle>
        </DialogHeader>
        <div className="flex items-center gap-2">
          <Input
            ref={input}
            value={name}
            maxLength={80}
            aria-label="文件名"
            onChange={(e) => setName(e.target.value)}
            onKeyDown={(e) => {
              if (e.key === "Enter" && !e.nativeEvent.isComposing) {
                e.preventDefault();
                void submit();
              }
            }}
          />
          <span className="shrink-0 text-sm text-muted-foreground">{kind ? LABEL[kind].ext : ""}</span>
        </div>
        {error && <p className="text-sm text-destructive">{error}</p>}
        <DialogFooter>
          <Button variant="ghost" onClick={onClose}>
            取消
          </Button>
          <Button onClick={() => void submit()} disabled={!name.trim() || busy}>
            创建
          </Button>
        </DialogFooter>
      </DialogContent>
    </Dialog>
  );
}
