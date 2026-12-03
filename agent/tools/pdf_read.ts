import { readFile } from "node:fs/promises";
import { defineTool } from "eve/tools";
import { z } from "zod";
import { store } from "../lib/context";
import { docIdSchema } from "../lib/schemas";

const MAX_CHARS = 12_000;

export default defineTool({
  // Low-frequency: kept out of the tool list sent on every call; found via eve__search, called via eve__tool.
  deferred: true,
  label: { start: () => "读取 PDF" },
  description:
    "读取用户引用的 PDF 文件的文字，按页给出（`--- 第 3 页 ---`）。内容过长时会截断并给出继续读取的页码（单页过长时还有页内的字符位置）。" +
    "扫描件或纯图片的 PDF 没有可提取的文字，会提示用户。PDF 只读，不能修改。",
  inputSchema: z.object({
    docId: docIdSchema,
    fromPage: z.number().int().min(1).optional().describe("起始页（含），省略=第 1 页"),
    toPage: z.number().int().min(1).optional().describe("结束页（含），省略=到最后一页"),
    fromChar: z.number().int().min(0).optional().describe("从起始页的第几个字符开始；只在上一次返回说某一页没读完时使用"),
  }),
  async execute({ docId, fromPage, toPage, fromChar }) {
    const meta = await store().get(docId);
    if (meta.format !== "pdf") throw new Error(`「${meta.name}」不是 PDF 文件。`);
    const { extractText, getDocumentProxy } = await import("unpdf");
    const pdf = await getDocumentProxy(new Uint8Array(await readFile(store().filePath(meta))));
    const { totalPages, text } = await extractText(pdf, { mergePages: false });
    const from = Math.min(fromPage ?? 1, totalPages);
    const to = Math.min(toPage ?? totalPages, totalPages);
    if (to < from) throw new Error("结束页在起始页之前。");
    const parts: string[] = [];
    let used = 0;
    let next: number | null = null;
    // A page longer than one answer holds is read in pieces: where the next piece of it starts.
    let nextChar: number | null = null;
    for (let p = from; p <= to; p++) {
      const whole = (text[p - 1] ?? "").trim();
      const start = p === from ? Math.min(fromChar ?? 0, whole.length) : 0;
      const body = whole.slice(start);
      const head = `--- 第 ${p} 页${start ? `（接第 ${start} 个字符）` : ""} ---\n`;
      if (used + head.length + body.length > MAX_CHARS && parts.length) {
        next = p;
        break;
      }
      if (body.length > MAX_CHARS) {
        parts.push(`${head}${body.slice(0, MAX_CHARS)}`);
        next = p;
        nextChar = start + MAX_CHARS;
        break;
      }
      parts.push(head + body);
      used += head.length + body.length;
    }
    const empty = text.every((t) => !t.trim());
    return { docId, name: meta.name, totalPages, from, to: next ? (nextChar === null ? next - 1 : next) : to, text: parts.join("\n\n"), next, nextChar, empty };
  },
  toModelOutput(out) {
    if (out.empty) {
      return { type: "text", value: `「${out.name}」共 ${out.totalPages} 页，没有可提取的文字（可能是扫描件或图片）。请告诉用户这一点。` };
    }
    const tail = !out.next
      ? ""
      : out.nextChar === null
        ? `\n…内容较长已截断，从第 ${out.next} 页继续读取（fromPage: ${out.next}）。`
        : `\n…第 ${out.next} 页很长，还没读完，继续读取这一页（fromPage: ${out.next}, fromChar: ${out.nextChar}）。`;
    return { type: "text", value: `「${out.name}」共 ${out.totalPages} 页，第 ${out.from}–${out.to} 页：\n${out.text}${tail}` };
  },
});
