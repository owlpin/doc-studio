// Regression tests for the project audit: block ids after a save, charts kept when a sheet is
// appended, quoted sheet names in formulas, chart blocks of the wrong shape.
import { readFile, writeFile } from "node:fs/promises";
import path from "node:path";
import { describe, expect, it } from "vitest";
import { tmpDir } from "./helpers";

const dir = await tmpDir();
process.env.DOC_STUDIO_WORKSPACE = path.join(dir, "ws");
// As in the app: every change is saved as it is made (which is what renumbers Word blocks).
process.env.DOC_STUDIO_DRAFTS_ONLY = "0";

const ExcelJS = (await import("exceljs")).default;
const JSZip = (await import("jszip")).default;
const { DocumentStore } = await import("../agent/lib/document-store");
const { emptyDocx } = await import("../agent/lib/formats/word/template");
const { paraText } = await import("../agent/lib/formats/word/model");
const { loadWordDoc } = await import("../agent/lib/word-context");
const { blockRenames, describeRenames } = await import("../agent/lib/drafts/word-ops");
const { shiftFormula, translateFormula } = await import("../agent/lib/drafts/engine");
const { isChartData } = await import("../agent/lib/chart-spec");
const wordEdit = (await import("../agent/tools/word_edit")).default as any;
const excelChart = (await import("../agent/tools/excel_chart")).default as any;

const store = new DocumentStore();
const run = async (tool: any, input: unknown) => {
  const out = await tool.execute(tool.inputSchema.parse(input), {});
  return { out, text: tool.toModelOutput(out).value as string };
};

describe("Word block ids after a saved edit", () => {
  const P = (t: string) => `<w:p><w:r><w:t>${t}</w:t></w:r></w:p>`;
  const texts = async (docId: string) => (await loadWordDoc(docId)).doc.blocks.map((b: any) => `${b.id}:${paraText(b)}`);
  async function importDoc(name: string) {
    const file = path.join(dir, name);
    await writeFile(file, await emptyDocx({ bodyXml: ["一", "二", "三", "四", "五"].map(P).join("") }));
    return (await store.importFile(file)).id;
  }

  it("an insert reports the saved id of the new block and the ids that moved", async () => {
    const docId = await importDoc("insert.docx");
    const { out, text } = await run(wordEdit, { docId, edits: [{ action: "insert", after: "b1", markdown: "新" }] });
    expect(await texts(docId)).toEqual(["b0:一", "b1:二", "b2:新", "b3:三", "b4:四", "b5:五"]);
    expect(out.newIds).toEqual(["b2"]);
    expect(text).toContain("新插入的块 id：b2");
    expect(text).toContain("b2–b4 → b3–b5");
    // The ids it reports are the ones that work next.
    await run(wordEdit, { docId, edits: [{ action: "rewrite", id: "b4", text: "四改" }, { action: "rewrite", id: out.newIds[0], text: "新改" }] });
    expect(await texts(docId)).toEqual(["b0:一", "b1:二", "b2:新改", "b3:三", "b4:四改", "b5:五"]);
  });

  it("a delete reports the ids that moved; an edit that moves nothing reports none", async () => {
    const docId = await importDoc("delete.docx");
    const del = await run(wordEdit, { docId, edits: [{ action: "delete", ids: ["b1"] }] });
    expect(del.text).toContain("b2–b4 → b1–b3");
    const rewrite = await run(wordEdit, { docId, edits: [{ action: "rewrite", id: "b0", text: "壹" }] });
    expect(rewrite.out.renumbered).toBeNull();
    expect(rewrite.text).not.toContain("重新编号");
  });

  it("renames: ranges, unknown when the blocks don't line up", () => {
    expect(blockRenames(["b0", "b1"], ["b0", "b1"])).toBeUndefined();
    expect(blockRenames(["b0", "b1"], ["b0"])).toBeNull();
    const moved = blockRenames(["b0", "b2", "b3", "b7"], ["b0", "b1", "b2", "b3"]);
    expect(describeRenames(moved!)).toBe("b2–b3 → b1–b2，b7 → b3");
    expect(describeRenames(Object.fromEntries(Array.from({ length: 40 }, (_, i) => [`b${i * 3}`, `b${i}`])))).toBeNull();
  });
});

describe("charts survive appending a sheet", () => {
  it("a second chart keeps the first", async () => {
    const file = path.join(dir, "charts.xlsx");
    const wb = new ExcelJS.Workbook();
    const ws = wb.addWorksheet("S");
    for (const r of [["区域", "金额"], ["华东", 100], ["华南", 50]]) ws.addRow(r);
    await wb.xlsx.writeFile(file);
    const docId = (await store.importFile(file)).id;
    const chart = (title: string, type: string) => ({ docId, type, title, x: "区域", y: [{ column: "金额" }], saveToWorkbook: true });
    await run(excelChart, chart("图1", "bar"));
    const second = await run(excelChart, chart("图2", "pie"));
    expect(second.out.warnings).toEqual([]);

    const zip = await JSZip.loadAsync(await readFile(store.filePath(await store.get(docId))));
    const charts = Object.keys(zip.files).filter((n) => /^xl\/charts\/chart\d+\.xml$/.test(n));
    expect(charts).toHaveLength(2);
    const titles = (await Promise.all(charts.map((n) => zip.file(n)!.async("string")))).join("");
    expect(titles).toContain("图1");
    expect(titles).toContain("图2");
    const withDrawing = [];
    for (const n of Object.keys(zip.files).filter((x) => /^xl\/worksheets\/sheet\d+\.xml$/.test(x)))
      if (/<drawing /.test(await zip.file(n)!.async("string"))) withDrawing.push(n);
    expect(withDrawing).toHaveLength(2);
  });
});

describe("quoted sheet names in formulas are not cell references", () => {
  it("whole-column references on a sheet named like a cell", () => {
    const f = "SUMIF('Q1'!A:A,A2,'Q1'!B:B)";
    expect(translateFormula(f, 1, 0)).toBe("SUMIF('Q1'!A:A,A3,'Q1'!B:B)");
    expect(translateFormula(f, -5, 0)).toBe("SUMIF('Q1'!A:A,#REF!,'Q1'!B:B)");
    expect(shiftFormula(f, "Summary", true, "row", 0, 1)).toBe("SUMIF('Q1'!A:A,A3,'Q1'!B:B)");
    expect(translateFormula("SUM('FY24 Q1'!C:C)+Q1!A:A+'It''s A1'!2:2", 2, 0)).toBe("SUM('FY24 Q1'!C:C)+Q1!A:A+'It''s A1'!2:2");
    expect(shiftFormula("SUM('2:3'!A1:A9)", "Summary", true, "row", 0, 1)).toBe("SUM('2:3'!A1:A9)");
  });

  it("references on quoted sheets still follow their own sheet", () => {
    expect(shiftFormula("'Q1 Sales'!B2+B2", "Q1 Sales", false, "row", 0, 1)).toBe("'Q1 Sales'!B3+B2");
    expect(shiftFormula("SUM('Q1'!A:A)", "Q1", false, "col", 0, 1)).toBe("SUM('Q1'!B:B)");
  });
});

describe("chart blocks", () => {
  it("only a chart of the right shape is drawn", () => {
    expect(isChartData({ type: "bar", title: "t", xName: "x", yName: "y", categories: ["a"], series: [{ name: "s", data: [1, null] }] })).toBe(true);
    expect(isChartData({ type: "scatter", title: "t", xName: "x", yName: "y", series: [{ name: "s", data: [[1, 2]] }] })).toBe(true);
    for (const bad of [null, {}, [], "x", { type: "bar" }, { type: "radar", series: [] }, { type: "bar", series: [{ name: "s" }] }, { type: "bar", series: [{ data: ["1"] }] }, { type: "pie", series: {}, categories: [] }])
      expect(isChartData(bad)).toBe(false);
  });
});
