import { useEffect, useState } from "react";
import { Markdown } from "@/components/Markdown";
import DocxPreview from "@/components/preview/DocxPreview";
import { bridge, type DocPreview } from "@/lib/bridge";

/**
 * The page a hidden window prints to PDF (`#print=<docId>`): a Word document or a report, rendered
 * like the preview without the app around it. Tells the main process when every image and chart
 * has drawn.
 */
export function PrintView({ docId }: { docId: string }) {
  const [preview, setPreview] = useState<DocPreview | null>(null);

  useEffect(() => {
    bridge!
      .preview(docId)
      .then((p) => {
        if (p.kind !== "word" && p.kind !== "report") throw new Error("只有 Word 文档和报告可以导出 PDF");
        setPreview(p);
      })
      .catch((e: unknown) => bridge!.printReady(e instanceof Error ? e.message : String(e)));
  }, [docId]);

  useEffect(() => {
    if (!preview) return;
    let cancelled = false;
    const charts = preview.kind === "report" ? (preview.markdown.match(/```chart\s*\n/g)?.length ?? 0) : 0;
    const frame = () => new Promise((r) => requestAnimationFrame(r));
    (async () => {
      const deadline = Date.now() + 15_000;
      while (!cancelled && document.querySelectorAll("[data-chart-ready]").length < charts && Date.now() < deadline) await frame();
      await document.fonts.ready;
      await Promise.all(Array.from(document.images, (img) => img.decode().catch(() => undefined)));
      await frame();
      await frame();
      if (!cancelled) bridge!.printReady();
    })();
    return () => {
      cancelled = true;
    };
  }, [preview]);

  if (!preview) return null;
  return (
    <main className="print-page">
      {preview.kind === "word" ? (
        <DocxPreview blocks={preview.blocks} images={preview.images} print />
      ) : preview.kind === "report" ? (
        <Markdown text={preview.markdown} />
      ) : null}
    </main>
  );
}
