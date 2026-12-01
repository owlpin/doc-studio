import path from "node:path";
import { writeFile } from "node:fs/promises";
import { describe, expect, it } from "vitest";
import { tmpDir } from "./helpers";

const dir = await tmpDir();
process.env.DOC_STUDIO_WORKSPACE = path.join(dir, "ws");

const { DocumentStore } = await import("../agent/lib/document-store");
const { formatForPath } = await import("../agent/lib/formats/registry");
const pdfRead = (await import("../agent/tools/pdf_read")).default as any;
const imageRead = (await import("../agent/tools/image_read")).default as any;

const ctx = { abortSignal: new AbortController().signal } as any;
const run = async (tool: any, input: unknown) => {
  const out = await tool.execute(tool.inputSchema.parse(input), ctx);
  return { out, model: tool.toModelOutput(out) };
};

/** A minimal PDF with one line of text per page (pdf.js rebuilds the missing xref). */
function makePdf(pages: string[]): string {
  const objs: string[] = [];
  const kids = pages.map((_, i) => `${3 + i * 2} 0 R`).join(" ");
  objs.push("<< /Type /Catalog /Pages 2 0 R >>");
  objs.push(`<< /Type /Pages /Kids [${kids}] /Count ${pages.length} >>`);
  const font = 3 + pages.length * 2;
  pages.forEach((text, i) => {
    const stream = `BT /F1 12 Tf 72 720 Td (${text}) Tj ET`;
    objs.push(`<< /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] /Resources << /Font << /F1 ${font} 0 R >> >> /Contents ${4 + i * 2} 0 R >>`);
    objs.push(`<< /Length ${stream.length} >>\nstream\n${stream}\nendstream`);
  });
  objs.push("<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica >>");
  let body = "%PDF-1.4\n";
  const offsets: number[] = [];
  objs.forEach((o, i) => {
    offsets.push(body.length);
    body += `${i + 1} 0 obj\n${o}\nendobj\n`;
  });
  const xref = body.length;
  body += `xref\n0 ${objs.length + 1}\n0000000000 65535 f \n` + offsets.map((o) => `${String(o).padStart(10, "0")} 00000 n \n`).join("");
  body += `trailer\n<< /Size ${objs.length + 1} /Root 1 0 R >>\nstartxref\n${xref}\n%%EOF\n`;
  return body;
}

describe("files referenced from the computer: PDF and images", () => {
  it("PDF and images can only be referenced, not imported into the workspace", async () => {
    expect(() => formatForPath("a.pdf")).toThrow(/不支持/);
    expect(formatForPath("a.pdf", { reference: true }).format).toBe("pdf");
    expect(formatForPath("a.JPG", { reference: true }).format).toBe("image");
    const src = path.join(dir, "a.png");
    await writeFile(src, Buffer.from("89504e470d0a1a0a", "hex"));
    await expect(new DocumentStore().importFile(src)).rejects.toThrow(/不支持/);
    expect((await new DocumentStore().importFile(src, { external: true })).format).toBe("image");
  });

  it("pdf_read reads the text page by page", async () => {
    const src = path.join(dir, "合同.pdf");
    await writeFile(src, makePdf(["Hello page one", "Total 1200 yuan"]));
    const meta = await new DocumentStore().importFile(src, { external: true });
    const { out, model } = await run(pdfRead, { docId: meta.id });
    expect(out.totalPages).toBe(2);
    expect(model.value).toContain("--- 第 2 页 ---");
    expect(model.value).toContain("Total 1200 yuan");
    const page2 = await run(pdfRead, { docId: meta.id, fromPage: 2 });
    expect(page2.out.text).not.toContain("Hello page one");
  });

  it("pdf_read and image_read refuse other formats", async () => {
    const src = path.join(dir, "b.png");
    await writeFile(src, Buffer.from("89504e470d0a1a0a", "hex"));
    const img = await new DocumentStore().importFile(src, { external: true });
    await expect(run(pdfRead, { docId: img.id })).rejects.toThrow(/不是 PDF/);
    const pdfSrc = path.join(dir, "c.pdf");
    await writeFile(pdfSrc, makePdf(["x"]));
    const pdf = await new DocumentStore().importFile(pdfSrc, { external: true });
    await expect(run(imageRead, { docId: pdf.id, question: "?" })).rejects.toThrow(/不是图片/);
  });
});
