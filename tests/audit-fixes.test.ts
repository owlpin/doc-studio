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
const engine = await import("../agent/lib/drafts/engine");
const { shiftFormula, translateFormula } = engine;
const { readWorkbook } = await import("../agent/lib/formats/excel/read");
const { withoutTokens } = await import("../app/lib/selections");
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

describe("formulas after a transform follow the columns and rows they referred to", () => {
  const { applyOps, cloneState, initialState } = engine;
  const show = (st: any) => st.sheets[0].rows.map((row: any[], r: number) => row.map((v, c) => (st.sheets[0].formulas[r]?.[c] ? `=${st.sheets[0].formulas[r][c]}` : v)));
  async function state(name: string, rows: unknown[][]) {
    const wb = new ExcelJS.Workbook();
    const ws = wb.addWorksheet("S");
    for (const r of rows) ws.addRow(r);
    const file = path.join(dir, name);
    await wb.xlsx.writeFile(file);
    return initialState(await readWorkbook(file));
  }
  const transform = (base: any, ...ops: unknown[]) => {
    const st = cloneState(base);
    applyOps(st, [{ kind: "transform", sheet: "S", headerRow: 0, ops }] as any);
    return show(st);
  };

  it("dropped and reordered columns", async () => {
    const base = await state("cols.xlsx", [
      ["名称", "备注", "单价", "数量", "金额"],
      ["a", "x", 10, 2, { formula: "C2*D2", result: 20 }],
      ["b", "y", 5, 3, { formula: "C3*D3", result: 15 }],
    ]);
    expect(transform(base, { op: "dropColumns", columns: ["备注"] })[1]).toEqual(["a", 10, 2, "=B2*C2"]);
    // A dropped operand is an error, not the column that slid into its place.
    expect(transform(base, { op: "dropColumns", columns: ["数量"] })[1]).toEqual(["a", "x", 10, "=C2*#REF!"]);
    expect(transform(base, { op: "reorderColumns", columns: ["名称", "金额"] })[2]).toEqual(["b", "=D3*E3", "y", 5, 3]);
    expect(transform(base, { op: "reorderColumns", columns: ["名称", "备注", "数量", "单价"] })[1]).toEqual(["a", "x", 2, 10, "=D2*C2"]);
  });

  it("removed rows: references to the total under the data, and to the whole data block", async () => {
    const data = [["华东", 100], ["华南", 50], ["华南", 50], ["华北", 50]];
    const base = await state("rows.xlsx", [
      ["区域", "金额", "占比", "占比2"],
      ...data.map(([n, v], i) => [n, v, { formula: `B${i + 2}/$B$6`, result: (v as number) / 250 }, { formula: `B${i + 2}/SUM(B$2:B$5)`, result: (v as number) / 250 }]),
      ["合计", { formula: "SUM(B2:B5)", result: 250 }],
    ]);
    expect(transform(base, { op: "dedupe", keep: "first" })).toEqual([
      ["区域", "金额", "占比", "占比2"],
      ["华东", 100, "=B2/$B$5", "=B2/SUM(B$2:B$4)"],
      ["华南", 50, "=B3/$B$5", "=B3/SUM(B$2:B$4)"],
      ["华北", 50, "=B4/$B$5", "=B4/SUM(B$2:B$4)"],
      ["合计", "=SUM(B2:B4)", null, null],
    ]);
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

describe("a quick action leaves what was typed around the references", () => {
  it("drops the tokens it sent, keeps the rest", () => {
    expect(withoutTokens("对比 [S!A1:B2] 和 [T!A1] 的差异", ["[S!A1:B2]", "[T!A1]"])).toBe("对比 和 的差异");
    expect(withoutTokens("[S!A1:B2] ", ["[S!A1:B2]"])).toBe("");
    expect(withoutTokens("先别发", [])).toBe("先别发");
  });
});

describe("second round: medium-priority findings", () => {
  const { applyOps, cloneState, initialState } = engine;
  async function workbook(name: string, sheets: Record<string, unknown[][]>, setup?: (wb: any) => void) {
    const wb = new ExcelJS.Workbook();
    for (const [sheet, rows] of Object.entries(sheets)) {
      const ws = wb.addWorksheet(sheet);
      for (const r of rows) ws.addRow(r);
    }
    setup?.(wb);
    const file = path.join(dir, name);
    await wb.xlsx.writeFile(file);
    return file;
  }

  it("a formula filled from another cell moves its relative references", async () => {
    const st = cloneState(initialState(await readWorkbook(await workbook("fill.xlsx", { S: [["a", "b", "c"], [1, 2, { formula: "A2*$B$2", result: 2 }], [3, 4, null]] }))));
    applyOps(st, [{ kind: "setCells", sheet: "S", cells: [{ r: 2, c: 2, v: null, f: "A2*$B$2", from: { r: 1, c: 2 } }, { r: 3, c: 2, v: null, f: "=a2*$b$2" }] }] as any);
    expect((st.sheets[0] as any).formulas[2][2]).toBe("A3*$B$2");
    // Typed, not filled: as written.
    expect((st.sheets[0] as any).formulas[3][2]).toBe("A2*$B$2");
  });

  it("a sheet name with a quote: other sheets' formulas follow inserts and renames", async () => {
    const file = await workbook("quote.xlsx", { "Bob's": [["k", "v"], ["a", 1], ["b", 2]], T: [[{ formula: "'Bob''s'!B3", result: 2 }]] });
    const base = initialState(await readWorkbook(file));
    const inserted = cloneState(base);
    applyOps(inserted, [{ kind: "insertRows", sheet: "Bob's", at: 1, count: 1 }] as any);
    expect((inserted.sheets[1] as any).formulas[0][0]).toBe("'Bob''s'!B4");
    const renamed = cloneState(base);
    applyOps(renamed, [{ kind: "renameSheet", sheet: "Bob's", name: "Bobs" }] as any);
    expect((renamed.sheets[1] as any).formulas[0][0]).toBe("Bobs!B3");
  });

  it("pivot formulas agree with the values written beside them", async () => {
    const pivot = (await import("../agent/tools/excel_pivot")).default as any;
    const rows = [["部门", "姓名", "金额"], ["销售", "a", 10], ["销售", "b", 20], ["研发", "c", 30], ["研发", "d", 40], ["合计", null, { formula: "SUM(C2:C5)", result: 100 }]];
    // A total row under the data: left out of the ranges.
    const plain = (await store.importFile(await workbook("pivot.xlsx", { S: rows }))).id;
    await run(pivot, { docId: plain, rows: ["部门"], value: { fn: "avg", column: "金额" } });
    const { loadExcelDoc } = await import("../agent/lib/excel-context");
    const sheet = (await loadExcelDoc(plain)).wb.sheets.at(-1)!;
    const formulas = (sheet.formulas ?? []).flatMap((f) => Object.values(f ?? {}));
    expect(formulas.length).toBeGreaterThan(0);
    for (const f of formulas) expect(f).not.toContain("$C$6");
    // Grouping column merged down its rows: only the first cell holds the value, so no formulas.
    const mergedRows = [rows[0]!, ["销售", "a", 10], [null, "b", 20], ["研发", "c", 30], [null, "d", 40]];
    const merged = (await store.importFile(await workbook("pivot-merged.xlsx", { S: mergedRows }, (wb) => (wb.worksheets[0].mergeCells("A2:A3"), wb.worksheets[0].mergeCells("A4:A5"))))).id;
    const out = await run(pivot, { docId: merged, rows: ["部门"], value: { fn: "sum", column: "金额" } });
    expect(out.out.formulas).toBe(false);
    expect(out.text).toContain("纵向合并");
  });

  it("the signature of saved data is that of a file holding it", async () => {
    const { dataSignature, fileSignature } = await import("../agent/lib/document-store");
    const file = path.join(dir, "sig.bin");
    const data = Buffer.from("内容".repeat(1000));
    await writeFile(file, data);
    expect(dataSignature(data)).toBe(await fileSignature(file));
  });

  it("Word: a paragraph numbered next to a numbered list joins it", async () => {
    const { applyWordOps } = await import("../agent/lib/drafts/word-engine");
    const p = (id: string, list?: object) => ({ type: "p", id, role: "p", runs: [{ t: id, m: {} }], ...(list ? { list } : {}) });
    const state: any[] = [p("b0", { ordered: true, level: 0, numId: "7" }), p("b1"), p("b2")];
    applyWordOps(state, [{ kind: "style", ids: ["b1"], list: "number" }]);
    expect(state[1].list).toEqual({ ordered: true, level: 0, numId: "7" });
    // Not next to one: a list of its own.
    applyWordOps(state, [{ kind: "style", ids: ["b2"], list: "bullet" }]);
    expect(state[2].list).toEqual({ ordered: false, level: 0 });
  });
});

describe("third round: low-priority findings", () => {
  it("cell references in replies: times and lowercase ranges stay code", async () => {
    const { parseCellRef } = await import("../app/lib/cell-ref");
    for (const t of ["mm:ss", "HH:mm", "a:b", "min:max", "HH:MM", "MM:SS"]) expect(parseCellRef(t), t).toBeNull();
    for (const t of ["A:C", "B2:D9", "销售!a1:b2", "D2", "AA:AB"]) expect(parseCellRef(t), t).not.toBeNull();
  });

  it("Word find/replace leaves a ⟦…⟧ or ↵ typed in the document alone", async () => {
    const { applyWordOps } = await import("../agent/lib/drafts/word-engine");
    const state: any[] = [
      { type: "p", id: "b0", role: "p", runs: [{ t: "详见⟦附件一⟧，共 3 页", m: {} }] },
      { type: "p", id: "b1", role: "p", runs: [{ t: "按 ↵ 键确认，共 3 页", m: {} }] },
    ];
    applyWordOps(state, [{ kind: "replace", ids: ["b0", "b1"], find: "3 页", replace: "5 页" }]);
    expect(state.map((b) => paraText(b))).toEqual(["详见⟦附件一⟧，共 5 页", "按 ↵ 键确认，共 5 页"]);
  });

  it("an edit that names a block deleted in an earlier save is refused, not moved to its neighbour", async () => {
    const { GONE, renameWordOp } = await import("../agent/lib/drafts/word-ops");
    // b1 deleted, then saved: b2 and b3 moved up.
    const map = blockRenames(["b0", "b2", "b3"], ["b0", "b1", "b2"], ["b0", "b1", "b2", "b3"]);
    expect(map).toEqual({ b1: GONE, b2: "b1", b3: "b2" });
    expect(renameWordOp({ kind: "delete", ids: ["b1"] }, [map!])).toBeNull();
    expect(renameWordOp({ kind: "delete", ids: ["b3"] }, [map!])).toEqual({ kind: "delete", ids: ["b2"] });
  });

  it("merged cells follow rows inserted in the draft", async () => {
    const { applyOps, cloneState, initialState } = engine;
    const wb = new ExcelJS.Workbook();
    const ws = wb.addWorksheet("S");
    for (const r of [["姓名", "一季度", null], [null, "销量", "金额"], ["a", 1, 2]]) ws.addRow(r);
    ws.mergeCells("B1:C1");
    ws.mergeCells("A1:A2");
    const file = path.join(dir, "merges.xlsx");
    await wb.xlsx.writeFile(file);
    const st = cloneState(initialState(await readWorkbook(file)));
    applyOps(st, [{ kind: "insertRows", sheet: "S", at: 0, count: 1 }] as any);
    expect([...st.sheets[0]!.merges].sort()).toEqual(["A2:A3", "B2:C2"]);
    applyOps(st, [{ kind: "deleteRows", sheet: "S", at: 2, count: 1 }] as any);
    expect([...st.sheets[0]!.merges].sort()).toEqual(["B2:C2"]);
  });

  it("casting to number keeps numbers too long to hold exactly as text", async () => {
    const { applyTransforms } = await import("../agent/lib/formats/excel/table");
    const { table, log } = applyTransforms({ columns: ["证件号", "数量"], rows: [["110101199003071234", "12"], ["12", "1,200"]] }, [{ op: "cast", column: "证件号", to: "number" }, { op: "cast", column: "数量", to: "number" }] as any);
    expect(table.rows).toEqual([["110101199003071234", 12], [12, 1200]]);
    expect(log[0]).toContain("无法转换");
  });
});

describe("Word rewrite of a list item", () => {
  it("drops the number or bullet copied from word_read, keeps one the text really starts with", async () => {
    const { applyWordOps } = await import("../agent/lib/drafts/word-engine");
    const { paraText } = await import("../agent/lib/formats/word/model");
    const p = (id: string, text: string, list?: object) => ({ type: "p", id, role: "p", runs: [{ t: text, m: {} }], ...(list ? { list } : {}) });
    const state: any[] = [
      p("b0", "所有资料须经审核", { ordered: true, level: 0, numId: "7" }),
      p("b1", "演示设备提前调试", { ordered: false, level: 0 }),
      p("b2", "2026 年计划", { ordered: true, level: 0, numId: "7" }),
      p("b3", "1. 手写的编号", { ordered: true, level: 0, numId: "7" }),
      p("b4", "**重点**提示", { ordered: false, level: 0 }),
      p("b5", "普通段落"),
    ];
    applyWordOps(state, [
      { kind: "rewrite", id: "b0", text: "1. 所有对外资料必须经市场部审核后方可发布。" },
      { kind: "rewrite", id: "b1", text: "- 演示设备须提前一天调试。" },
      { kind: "rewrite", id: "b2", text: "2026 年度计划" },
      { kind: "rewrite", id: "b3", text: "1. 手写的编号（改）" },
      { kind: "rewrite", id: "b4", text: "**重点**提示（改）" },
      { kind: "rewrite", id: "b5", text: "1. 不是列表" },
    ]);
    expect(state.map((b) => paraText(b))).toEqual([
      "所有对外资料必须经市场部审核后方可发布。",
      "演示设备须提前一天调试。",
      "2026 年度计划",
      "1. 手写的编号（改）",
      "重点提示（改）",
      "1. 不是列表",
    ]);
  });

  it("keeps a leading decimal, which is not a list number", async () => {
    const { applyWordOps } = await import("../agent/lib/drafts/word-engine");
    const { paraText } = await import("../agent/lib/formats/word/model");
    const state: any[] = [{ type: "p", id: "b0", role: "p", runs: [{ t: "增长三倍半", m: {} }], list: { ordered: true, level: 0, numId: "7" } }];
    applyWordOps(state, [{ kind: "rewrite", id: "b0", text: "1.5 倍的增长" }]);
    expect(paraText(state[0])).toBe("1.5 倍的增长");
  });
});

describe("Word insert of a numbered list", () => {
  it("continues the list right next to it, not one far away", async () => {
    const { applyWordOps } = await import("../agent/lib/drafts/word-engine");
    const p = (id: string, o: number, list?: object) => ({ type: "p", id, o, role: "p", runs: [{ t: id, m: {} }], ...(list ? { list } : {}) });
    const state: any[] = [p("b0", 0, { ordered: true, level: 0, numId: "1" }), p("b1", 1), p("b2", 2)];
    applyWordOps(state, [{ kind: "insert", after: "b2", markdown: "正文\n\n1. x\n2. y", prefix: "n" }]);
    const items = state.filter((b) => b.list);
    expect(items).toHaveLength(3);
    expect(items[1].list.numId).toBeUndefined();
    expect(items[2].list.numId).toBeUndefined();
    // Right after the list: it goes on.
    applyWordOps(state, [{ kind: "insert", after: "b0", markdown: "1. z", prefix: "m" }]);
    expect(state[1].list.numId).toBe("1");
  });
});

describe("Word rewrite of a paragraph with ⟦…⟧ or ↵ of its own", () => {
  it("keeps them as text; an object's placeholder stays an object", async () => {
    const { applyWordOps } = await import("../agent/lib/drafts/word-engine");
    const { paraText } = await import("../agent/lib/formats/word/model");
    const state: any[] = [
      { type: "p", id: "b0", role: "p", runs: [{ t: "见⟦注⟧说明", m: {} }] },
      { type: "p", id: "b1", role: "p", runs: [{ t: "甲↵乙", m: {} }] },
    ];
    applyWordOps(state, [
      { kind: "rewrite", id: "b0", text: "请见⟦注⟧的说明" },
      { kind: "rewrite", id: "b1", text: "甲↵乙丙" },
    ]);
    expect(paraText(state[0])).toBe("请见⟦注⟧的说明");
    expect(paraText(state[1])).toBe("甲↵乙丙");
    // A placeholder the paragraph doesn't have is still refused.
    const plain: any[] = [{ type: "p", id: "b2", role: "p", runs: [{ t: "正文", m: {} }] }];
    expect(() => applyWordOps(plain, [{ kind: "rewrite", id: "b2", text: "正文⟦图9⟧" }])).toThrow(/占位符/);
  });
});
