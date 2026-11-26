import path from "node:path";
import { describe, expect, it } from "vitest";
import { tmpDir } from "./helpers";

const dir = await tmpDir();
process.env.DOC_STUDIO_WORKSPACE = path.join(dir, "ws");

const { DocumentStore } = await import("../agent/lib/document-store");
const { blankName, createBlankDoc, isBlankSource } = await import("../agent/lib/blank");
const { readDocx } = await import("../agent/lib/formats/word/read");
const { readWorkbook } = await import("../agent/lib/formats/excel/read");
const { paraText } = await import("../agent/lib/formats/word/model");
const { drafts } = await import("../agent/lib/excel-context");
const { wordDrafts } = await import("../agent/lib/word-context");
const wordEdit = (await import("../agent/tools/word_edit")).default as any;
const excelEdit = (await import("../agent/tools/excel_edit")).default as any;
const ctx = { abortSignal: new AbortController().signal } as any;
const run = async (tool: any, input: unknown) => tool.execute(tool.inputSchema.parse(input), ctx);

describe("blank documents", () => {
  it("names: extension added once, unsafe characters dropped, duplicates numbered", () => {
    expect(blankName("word", "周报", [])).toBe("周报.docx");
    expect(blankName("word", "周报.DOCX", [])).toBe("周报.docx");
    expect(blankName("excel", "  a/b:c*?  ", [])).toBe("abc.xlsx");
    expect(blankName("excel", "   ", [])).toBe("未命名表格.xlsx");
    expect(blankName("word", "周报", ["周报.docx", "周报（2）.docx"])).toBe("周报（3）.docx");
  });

  it("a blank Word document opens empty and the AI can write into it", async () => {
    const store = new DocumentStore();
    const meta = await createBlankDoc(store, "word", "项目周报");
    expect(meta).toMatchObject({ name: "项目周报.docx", format: "word", ext: "docx", rootId: meta.id });
    expect(isBlankSource(meta)).toBe(true);
    const doc = await readDocx(store.filePath(meta));
    expect(doc.blocks.every((b) => b.type === "p" && paraText(b) === "")).toBe(true);

    const out = await run(wordEdit, { docId: meta.id, edits: [{ action: "insert", markdown: "# 项目周报\n\n## 本周进展\n- 完成了登录页" }] });
    expect(out.status).toBe("pending");
    await wordDrafts().accept(meta.id);
    const saved = await wordDrafts().commit(meta.id);
    const text = (await readDocx(store.filePath(saved.meta))).blocks.map((b) => (b.type === "p" ? paraText(b) : "")).join("|");
    expect(text).toContain("项目周报|本周进展|完成了登录页");
  });

  it("a blank Excel workbook has one empty sheet and the AI can fill it", async () => {
    const store = new DocumentStore();
    const meta = await createBlankDoc(store, "excel", "预算");
    expect(meta).toMatchObject({ name: "预算.xlsx", format: "excel", ext: "xlsx" });
    const wb = await readWorkbook(store.filePath(meta));
    expect(wb.sheets.map((s) => s.name)).toEqual(["Sheet1"]);
    expect(wb.sheets[0]!.rows.flat().every((v) => v === null || v === "")).toBe(true);

    await run(excelEdit, {
      docId: meta.id,
      sheet: "Sheet1",
      actions: [
        { type: "set", range: "A1:C2", values: [["类别", "预算", "实际"], ["房租", 3000, 3000]] },
        { type: "formula", range: "D2", formula: "=B2-C2" },
      ],
    });
    const m = await drafts().load(meta.id);
    if (m.pending.length) await drafts().accept(meta.id);
    const saved = await drafts().commit(meta.id);
    const rows = (await readWorkbook(store.filePath(saved.meta))).sheets[0]!.rows;
    expect(rows[0]!.slice(0, 3)).toEqual(["类别", "预算", "实际"]);
    expect(rows[1]!.slice(0, 3)).toEqual(["房租", 3000, 3000]);
  });
});
