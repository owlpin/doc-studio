import { AlertCircle, Download, FileSpreadsheet, FileText, Loader2 } from "lucide-react";
import { lazy, Suspense, useEffect, useMemo, useState } from "react";
import { Markdown } from "@/components/Markdown";
import { Button } from "@/components/ui/button";
import { bridge, type DocMeta, type DocPreview } from "@/lib/bridge";
import { cn } from "@/lib/utils";
import type { SheetData } from "./SheetPreview";

const SheetPreview = lazy(() => import("./SheetPreview"));

function colLetter(i: number) {
  let n = i + 1;
  let s = "";
  while (n > 0) {
    const m = (n - 1) % 26;
    s = String.fromCharCode(65 + m) + s;
    n = Math.floor((n - 1) / 26);
  }
  return s;
}

/** Right-hand panel: renders the active document by format (excel grid / report markdown). */
export function PreviewPanel({
  doc,
  opening = false,
  onSave,
}: {
  doc: DocMeta | undefined;
  /** A document was selected but isn't in the list yet (just produced by a tool). */
  opening?: boolean;
  onSave: (docId: string, sheet?: string) => void;
}) {
  const [preview, setPreview] = useState<DocPreview | null>(null);
  const [sheet, setSheet] = useState<string | undefined>();
  const [error, setError] = useState<string | null>(null);
  const [loading, setLoading] = useState(false);

  useEffect(() => setSheet(undefined), [doc?.id]);

  useEffect(() => {
    if (!doc || !bridge) {
      setPreview(null);
      return;
    }
    let cancelled = false;
    setLoading(true);
    setError(null);
    bridge
      .preview(doc.id, sheet)
      .then((p) => !cancelled && setPreview(p))
      .catch((e: Error) => !cancelled && setError(e.message))
      .finally(() => !cancelled && setLoading(false));
    return () => {
      cancelled = true;
    };
  }, [doc?.id, sheet]);

  const grid = useMemo<SheetData | null>(() => {
    if (preview?.kind !== "excel") return null;
    const cols = Math.max(preview.colCount, 1);
    return { columns: Array.from({ length: cols }, (_, i) => colLetter(i)), rows: preview.rows };
  }, [preview]);

  if (!doc) {
    return (
      <div className="flex flex-1 flex-col items-center justify-center gap-2 text-sm text-muted-foreground">
        {opening ? <Loader2 className="size-6 animate-spin opacity-60" /> : <FileSpreadsheet className="size-8 opacity-40" />}
        {opening ? "正在打开…" : "在左侧选择或导入一个文档"}
      </div>
    );
  }

  const Icon = doc.format === "report" ? FileText : FileSpreadsheet;
  return (
    <div className="flex min-h-0 flex-1 flex-col">
      <div className="flex h-11 shrink-0 items-center gap-2 border-b px-3">
        <Icon className="size-4 shrink-0 text-muted-foreground" />
        <span className="truncate text-sm font-medium" title={doc.name}>
          {doc.name}
        </span>
        {loading && <Loader2 className="size-3.5 animate-spin text-muted-foreground" />}
        <Button
          variant="outline"
          size="sm"
          className="ml-auto"
          onClick={() => onSave(doc.id, preview?.kind === "excel" ? preview.sheet : undefined)}
        >
          <Download /> 另存为
        </Button>
      </div>

      {error ? (
        <div className="m-4 flex items-start gap-2 rounded-md border border-destructive/40 p-3 text-sm text-destructive">
          <AlertCircle className="mt-0.5 size-4 shrink-0" /> {error}
        </div>
      ) : preview?.kind === "report" ? (
        <div className="min-h-0 flex-1 overflow-y-auto px-6 py-5">
          <Markdown text={preview.markdown} />
        </div>
      ) : grid && preview?.kind === "excel" ? (
        <>
          <div className="relative min-h-0 flex-1">
            <Suspense fallback={null}>
              <SheetPreview key={`${preview.docId}:${preview.sheet}`} data={grid} />
            </Suspense>
          </div>
          {preview.truncatedRows > 0 && (
            <div className="border-t px-3 py-1 text-xs text-muted-foreground">
              预览仅显示前 {preview.rows.length.toLocaleString()} 行（另有 {preview.truncatedRows.toLocaleString()} 行）
            </div>
          )}
          <div className="flex shrink-0 gap-0.5 overflow-x-auto border-t bg-muted/30 px-2 py-1">
            {preview.sheets.map((s) => (
              <button
                key={s.name}
                type="button"
                onClick={() => setSheet(s.name)}
                className={cn(
                  "shrink-0 rounded px-2.5 py-1 text-xs text-muted-foreground hover:bg-accent",
                  s.name === preview.sheet && "bg-background font-medium text-foreground shadow-xs",
                  s.hidden && "italic opacity-60",
                )}
                title={`${s.rowCount} 行 × ${s.colCount} 列`}
              >
                {s.name}
              </button>
            ))}
          </div>
        </>
      ) : null}
    </div>
  );
}
