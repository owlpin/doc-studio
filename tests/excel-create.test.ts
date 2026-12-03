import path from "node:path";
import { describe, expect, it } from "vitest";
import { tmpDir } from "./helpers";

const dir = await tmpDir();
process.env.DOC_STUDIO_WORKSPACE = path.join(dir, "ws");

const create = (await import("../agent/tools/excel_create")).default as any;
const { DocumentStore } = await import("../agent/lib/document-store");
const ctx = { abortSignal: new AbortController().signal, messages: [] } as any;

describe("excel_create", () => {
  it("writes a new workbook of its own with a bold header row", async () => {
    const out = await create.execute(
      create.inputSchema.parse({ name: "预算", sheet: "12月", rows: [["类别", "预算", "实际"], ["餐饮", 2000, 1800], ["交通", 500, null]] }),
      ctx,
    );
    expect(out).toMatchObject({ name: "预算.xlsx", sheet: "12月", rows: 3, cols: 3 });
    const s = new DocumentStore();
    const meta = await s.get(out.newDocId);
    // No conversation file: a root file, not a derived one hanging under another.
    expect(meta.rootId).toBe(meta.id);
    expect(meta.source).toMatchObject({ kind: "derived", tool: "excel_create" });
    const ExcelJS = (await import("exceljs")).default;
    const wb = new ExcelJS.Workbook();
    await wb.xlsx.readFile(s.filePath(meta));
    const ws = wb.getWorksheet("12月")!;
    expect(ws.getRow(1).values).toEqual([undefined, "类别", "预算", "实际"]);
    expect(ws.getCell("B2").value).toBe(2000);
    expect(ws.getCell("A1").font?.bold).toBe(true);
  });

  it("makes an empty Sheet1 without rows", async () => {
    const out = await create.execute(create.inputSchema.parse({ name: "清单.xlsx" }), ctx);
    expect(out).toMatchObject({ name: "清单.xlsx", sheet: "Sheet1", rows: 0 });
  });
});
