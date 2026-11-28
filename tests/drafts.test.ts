import path from "node:path";
import { readFile } from "node:fs/promises";
import { describe, expect, it } from "vitest";
import { makeSalesXlsx, tmpDir } from "./helpers";

const dir = await tmpDir();
process.env.DOC_STUDIO_WORKSPACE = path.join(dir, "ws");

const { DocumentStore } = await import("../agent/lib/document-store");
const { DraftService } = await import("../agent/lib/drafts/service");
const { readWorkbook } = await import("../agent/lib/formats/excel/read");
const { drafts } = await import("../agent/lib/excel-context");
const { applyOps, cloneState, diffSheet, initialState, shiftFormula, translateFormula } = await import("../agent/lib/drafts/engine");
const edit = (await import("../agent/tools/excel_edit")).default as any;
const transform = (await import("../agent/tools/excel_transform")).default as any;
const formatTool = (await import("../agent/tools/excel_format")).default as any;
const sheetsTool = (await import("../agent/tools/excel_sheets")).default as any;
const lookupTool = (await import("../agent/tools/excel_lookup")).default as any;
const pivotTool = (await import("../agent/tools/excel_pivot")).default as any;
const recipeSave = (await import("../agent/tools/recipe_save")).default as any;
const recipeApply = (await import("../agent/tools/recipe_apply")).default as any;
const recipeList = (await import("../agent/tools/recipe_list")).default as any;
const recipeDelete = (await import("../agent/tools/recipe_delete")).default as any;
const ExcelJS = (await import("exceljs")).default;

const ctx = { abortSignal: new AbortController().signal } as any;
const run = async (tool: any, input: unknown) => tool.execute(tool.inputSchema.parse(input), ctx);

async function importSales(name = "销售.xlsx") {
  const src = path.join(dir, name);
  await makeSalesXlsx(src);
  return (await new DocumentStore().importFile(src)).id;
}

async function openSaved(docId: string) {
  const s = new DocumentStore();
  const wb = new ExcelJS.Workbook();
  await wb.xlsx.readFile(s.filePath(await s.get(docId)));
  return wb;
}

describe("shiftFormula", () => {
  it("shifts, grows and breaks references like Excel", () => {
    expect(shiftFormula("D5*E5", "S", true, "row", 3, 1)).toBe("D6*E6");
    expect(shiftFormula("SUM(D3:D10)", "S", true, "row", 5, 2)).toBe("SUM(D3:D12)"); // insert inside -> grows
    expect(shiftFormula("SUM(D3:D10)", "S", true, "row", 2, 1)).toBe("SUM(D4:D11)"); // insert at start -> moves
    expect(shiftFormula("D5+1", "S", true, "row", 4, -1)).toBe("#REF!+1"); // row 5 deleted
    expect(shiftFormula("SUM(D3:D10)", "S", true, "row", 3, -2)).toBe("SUM(D3:D8)"); // shrinks
    expect(shiftFormula("$C$2*2", "S", true, "col", 1, 1)).toBe("$D$2*2");
    expect(shiftFormula('"A1"&A1', "S", true, "row", 0, 1)).toBe('"A1"&A2'); // strings untouched
    expect(shiftFormula("LOG10(A1)", "S", true, "row", 0, 1)).toBe("LOG10(A2)"); // function names untouched
    expect(shiftFormula("SUM(明细!B2:B4)+B2", "明细", false, "row", 2, 1)).toBe("SUM(明细!B2:B5)+B2");
    expect(shiftFormula("'My S'!A3", "My S", false, "row", 0, 1)).toBe("'My S'!A4");
  });

  it("translates relative references when a formula cell moves", () => {
    expect(translateFormula("D6*E6", -1, 0)).toBe("D5*E5");
    expect(translateFormula("D6*$E$1+SUM(明细!B6:B9)", -2, 1)).toBe("E4*$E$1+SUM(明细!C4:C7)");
    expect(translateFormula("A1", -1, 0)).toBe("#REF!");
  });
});

describe("engine", () => {
  const wb = {
    definedNames: [],
    sheets: [
      {
        name: "S",
        hidden: false,
        rows: [["标题", null, null], ["名", "数", "倍"], [" a ", 1, 2], ["b", 2, 4], [" a ", 1, 2]],
        rowCount: 5,
        colCount: 3,
        merges: [],
        formulaCount: 2,
        referencedSheets: [],
        formulas: [undefined, undefined, { 2: "B3*2" }, { 2: "B4*2" }],
      },
    ],
  };

  it("tracks provenance and diffs a transform; base data is untouched", () => {
    const base = initialState(wb as any);
    const s = cloneState(base);
    applyOps(s, [{ kind: "transform", sheet: "S", headerRow: 1, ops: [{ op: "trim" }, { op: "dedupe", keep: "first" }] }]);
    const out = s.sheets[0]!;
    expect(out.rows[0]).toEqual(["标题", null, null]); // title row kept
    expect(out.rows.slice(2)).toEqual([["a", 1, 2], ["b", 2, 4]]);
    expect(out.rowOrigin).toEqual([0, 1, 2, 3]);
    expect(out.formulas[3]).toEqual({ 2: "B4*2" }); // unmoved formula kept
    const d = diffSheet(base.sheets[0], out);
    expect(d.changedCount).toBe(1); // " a " -> "a"
    expect(d.removedRowCount).toBe(1);
    expect(d.removedRows[0]!.at).toBe(4);
    expect(wb.sheets[0]!.rows[2]![0]).toBe(" a "); // copy-on-write
  });

  it("copy-on-write: edits on a clone never leak into the source state", () => {
    const base = initialState(wb as any);
    const a = cloneState(base);
    applyOps(a, [{ kind: "setCells", sheet: "S", cells: [{ r: 2, c: 0, v: "A1", f: "1+1" }] }]);
    const b = cloneState(a);
    applyOps(b, [
      { kind: "setCells", sheet: "S", cells: [{ r: 2, c: 0, v: "B" }, { r: 3, c: 4, v: 9 }] },
      { kind: "clearRange", sheet: "S", r0: 4, r1: 4, c0: 0, c1: 2 },
      { kind: "insertCols", sheet: "S", at: 0, count: 1 },
      { kind: "insertRows", sheet: "S", at: 0, count: 1 },
    ]);
    expect(a.sheets[0]!.rows[2]).toEqual(["A1", 1, 2]);
    expect(a.sheets[0]!.formulas[2]).toEqual({ 0: "1+1", 2: "B3*2" });
    expect(a.sheets[0]!.rows[4]).toEqual([" a ", 1, 2]);
    expect(a.sheets[0]!.colCount).toBe(3);
    expect(base.sheets[0]!.rows[2]).toEqual([" a ", 1, 2]);
    expect(wb.sheets[0]!.formulas[2]).toEqual({ 2: "B3*2" });
    expect(b.sheets[0]!.rows[3]).toEqual([null, "B", 1, 2, null, null]);
    expect(b.sheets[0]!.formulas[4]).toEqual({ 3: "C5*2" });
    // An untouched row is still shared between states.
    expect(b.sheets[0]!.rows[1]).not.toBe(a.sheets[0]!.rows[0]);
    const c = cloneState(a);
    applyOps(c, [{ kind: "setCells", sheet: "S", cells: [{ r: 0, c: 0, v: "t" }] }]);
    expect(c.sheets[0]!.rows[3]).toBe(a.sheets[0]!.rows[3]);
  });

  it("subtractRect splits overlapped ranges", async () => {
    const { subtractRect } = await import("../agent/lib/drafts/engine");
    const parts = subtractRect([{ r0: 0, r1: 9, c0: 0, c1: 4, id: 1 }], { r0: 3, r1: 5, c0: 1, c1: 2 });
    expect(parts).toEqual([
      { r0: 0, r1: 2, c0: 0, c1: 4, id: 1 },
      { r0: 6, r1: 9, c0: 0, c1: 4, id: 1 },
      { r0: 3, r1: 5, c0: 0, c1: 0, id: 1 },
      { r0: 3, r1: 5, c0: 3, c1: 4, id: 1 },
    ]);
    const cells = parts.reduce((n, p) => n + (p.r1 - p.r0 + 1) * (p.c1 - p.c0 + 1), 0);
    expect(cells).toBe(50 - 6);
    expect(subtractRect([{ r0: 0, r1: 1, c0: 0, c1: 1 }], { r0: 0, r1: 5, c0: 0, c1: 5 })).toEqual([]);
  });

  it("sortRows sorts below the header, keeps titles and blanks, moves formulas", () => {
    const g = {
      definedNames: [],
      sheets: [{
        name: "S", hidden: false, merges: [], formulaCount: 3, referencedSheets: [], rowCount: 7, colCount: 3,
        rows: [["标题", null, null], ["名", "数", "倍"], ["b", 2, 4], ["a", null, null], ["c", 10, 20], ["d", 1, 2], [null, null, null]],
        formulas: [undefined, undefined, { 2: "B3*2" }, undefined, { 2: "B5*2" }, { 2: "B6*2" }],
      }],
    };
    const st = cloneState(initialState(g as any));
    applyOps(st, [{ kind: "sortRows", sheet: "S", col: 1, desc: false }]);
    const out = st.sheets[0]!;
    expect(out.rows.map((r) => r[0])).toEqual(["标题", "名", "d", "b", "c", "a", null]);
    expect(out.formulas.slice(2, 6)).toEqual([{ 2: "B3*2" }, { 2: "B4*2" }, { 2: "B5*2" }, undefined]);
    expect(out.rowOrigin).toEqual([0, 1, 5, 2, 4, 3, 6]);
    applyOps(st, [{ kind: "sortRows", sheet: "S", col: 0, desc: true }]);
    expect(st.sheets[0]!.rows.map((r) => r[0])).toEqual(["标题", "名", "d", "c", "b", "a", null]);
    expect(g.sheets[0]!.rows[2]![0]).toBe("b"); // source untouched
  });

  it("sortRows and insertRows handle sheets past the call-argument limit (200k rows)", () => {
    const n = 200_000;
    const rows: unknown[][] = [["名", "数"]];
    for (let i = 0; i < n; i++) rows.push([`客户${n - i}`, n - i]);
    const g = {
      definedNames: [],
      sheets: [{ name: "S", hidden: false, merges: [], formulaCount: 0, referencedSheets: [], rowCount: n + 1, colCount: 2, rows, formulas: [] }],
    };
    const st = cloneState(initialState(g as any));
    applyOps(st, [{ kind: "sortRows", sheet: "S", col: 0, desc: false }]);
    const out = st.sheets[0]!;
    expect(out.rows.length).toBe(n + 1);
    expect(out.rows[1]![0]).toBe("客户1"); // numeric-aware text order
    expect(out.rows[n]![0]).toBe(`客户${n}`);
    applyOps(st, [{ kind: "insertRows", sheet: "S", at: 1, count: 150_000 }]);
    expect(st.sheets[0]!.rows.length).toBe(n + 1 + 150_000);
    expect(st.sheets[0]!.rows[150_001]![0]).toBe("客户1");
  });

  it("inserting rows shifts formulas and marks the new row", () => {
    const base = initialState(wb as any);
    const s = cloneState(base);
    applyOps(s, [{ kind: "insertRows", sheet: "S", at: 2, count: 1 }]);
    const out = s.sheets[0]!;
    expect(out.rows[2]).toEqual([null, null, null]);
    expect(out.formulas[3]).toEqual({ 2: "B4*2" });
    const d = diffSheet(base.sheets[0], out);
    expect(d.addedRows).toEqual([2]);
    expect(d.changedCount).toBe(0); // shifted formula text with the same value is not a change
  });
});

describe("draft service + writer", () => {
  it("review → accept → manual edit → undo/redo → save keeps formatting", async () => {
    const docId = await importSales();
    const service = drafts();

    const t = await run(transform, { docId, sheet: "销售", ops: [{ op: "trim" }, { op: "dedupe" }] });
    expect(t.status).toBe("pending");
    let p = await service.preview(docId, "销售");
    expect(p.draft.mode).toBe("review");
    expect(p.diff!.removedRows).toHaveLength(1);
    await expect(service.addEntry(docId, { author: "user", label: "x", ops: [] })).rejects.toThrow(/接受或拒绝/);
    await service.accept(docId);

    // a small agent edit is applied without review
    const e = await run(edit, { docId, sheet: "销售", actions: [{ type: "set", range: "E3", values: 25 }] });
    expect(e.status).toBe("applied");
    await service.addEntry(docId, {
      author: "user",
      label: "编辑 B3",
      ops: [{ kind: "setCells", sheet: "销售", cells: [{ r: 2, c: 1, v: "华东区" }] }],
    });
    p = await service.preview(docId, "销售");
    expect(p.draft.mode).toBe("draft");
    expect(p.rows[2]![1]).toBe("华东区");
    await service.undo(docId);
    expect((await service.preview(docId, "销售")).rows[2]![1]).toBe("华东");
    await service.redo(docId);
    expect((await service.preview(docId, "销售")).rows[2]![1]).toBe("华东区");

    const { meta, warnings } = await service.commit(docId);
    expect(meta.name).toBe("销售（编辑）.xlsx");
    expect(warnings).toEqual([]);
    expect(await service.drafts.read(docId)).toBeNull();

    const wb = await openSaved(meta.id);
    const ws = wb.getWorksheet("销售")!;
    expect(ws.getCell("A1").value).toBe("2026 年销售明细");
    expect(ws.getCell("A1").isMerged).toBe(true); // merge survived the row deletion
    expect(ws.getCell("B3").value).toBe("华东区");
    expect(ws.getCell("E3").value).toBe(25);
    expect(ws.getCell("A3").value).toBeInstanceOf(Date); // dates stay dates
    expect(ws.getColumn(1).width).toBe(14);
    expect(ws.getCell("B5").value).toBe("华北"); // trimmed, moved up after the duplicate was removed
    expect(ws.getCell("A7").value).toBeNull(); // old last row cleared
    // The untouched sheet keeps its styling.
    expect(wb.getWorksheet("说明")!.getCell("A1").font?.color?.argb).toBe("FFFF0000");
    // Row 3 kept its formula (did not move); the original file is unchanged.
    expect((ws.getCell("F3").value as any).formula).toBe("D3*E3");
    // Rows that moved up after the dedupe keep their formulas, re-pointed at their new row.
    expect((ws.getCell("F5").value as any).formula).toBe("D5*E5");
    expect((ws.getCell("F6").value as any).formula).toBe("D6*E6");
  });

  it("excel_edit inserts rows, fills formulas, and rejecting restores", async () => {
    const docId = await importSales("销售2.xlsx");
    const service = drafts();
    const out = await run(edit, {
      docId,
      sheet: "销售",
      actions: [
        { type: "insertRows", before: 3, count: 1 },
        { type: "set", range: "A3:E3", values: [["2026-01-01", "西南", "D 型", 2, 10]] },
        { type: "formula", range: "G3:G8", formula: "=D{row}*2" },
      ],
    });
    expect(out.status).toBe("pending");
    let p = await service.preview(docId, "销售");
    const f = new Map(p.formulas.map(([r, c, t]) => [`${r}:${c}`, t]));
    expect(f.get("3:5")).toBe("D4*E4"); // original F3 formula shifted down with its row
    expect(f.get("2:6")).toBe("D3*2");
    expect(p.diff!.addedRows).toEqual([2]);

    await service.reject(docId);
    p = await service.preview(docId, "销售");
    expect(p.draft.mode).toBe("clean");
    expect(p.rows[2]![1]).toBe("华东");

    await run(edit, { docId, sheet: "销售", actions: [{ type: "insertRows", before: 3, count: 1 }, { type: "set", range: "B3", values: "新" }] });
    await service.accept(docId);
    const { meta } = await service.commit(docId, "插入");
    const ws = (await openSaved(meta.id)).getWorksheet("销售")!;
    expect(meta.name).toBe("插入.xlsx");
    expect(ws.getCell("B3").value).toBe("新");
    expect(ws.getCell("B4").value).toBe("华东");
    expect((ws.getCell("F4").value as any).formula).toBe("D4*E4");
    expect(ws.getCell("A4").value).toBeInstanceOf(Date);
  });

  it("csv drafts save as csv", async () => {
    const src = path.join(dir, "t.csv");
    (await import("node:fs")).writeFileSync(src, "名称,数量\nA,1\nB,2\n");
    const docId = (await new DocumentStore().importFile(src)).id;
    const service = drafts();
    const sheet = (await service.preview(docId)).sheet;
    await service.addEntry(docId, { author: "user", label: "x", ops: [{ kind: "setCells", sheet, cells: [{ r: 1, c: 1, v: 5 }] }] });
    const { meta } = await service.commit(docId);
    expect(meta.ext).toBe("csv");
    const text = await readFile(new DocumentStore().filePath(meta), "utf8");
    expect(text.replace(/^﻿/, "")).toBe("名称,数量\r\nA,5\r\nB,2");
  });

  it("serves large sheets in windows and clears ranges without listing cells", async () => {
    const src = path.join(dir, "big.csv");
    const lines = ["编号,值"];
    for (let i = 1; i <= 150_000; i++) lines.push(`${i},${i * 2}`);
    (await import("node:fs")).writeFileSync(src, lines.join("\n"));
    const docId = (await new DocumentStore().importFile(src)).id;
    const service = drafts();

    const p = await service.preview(docId);
    expect(p.rowCount).toBe(150_001);
    expect(p.rows).toHaveLength(500);
    const w = await service.rows(docId, p.sheet, 120_000, 120_500);
    expect(w.from).toBe(120_000);
    expect(w.rows).toHaveLength(500);
    expect(w.rows[0]).toEqual([120_000, 240_000]);
    expect(w.rev).toBe(p.rev);
    expect((await service.rows(docId, p.sheet, 150_000, 151_000)).rows).toHaveLength(1);

    await service.addEntry(docId, { author: "user", label: "清除", ops: [{ kind: "clearRange", sheet: p.sheet, r0: 1, r1: 149_999, c0: 1, c1: 1 }] });
    const after = await service.rows(docId, p.sheet, 120_000, 120_002);
    expect(after.rev).not.toBe(p.rev);
    expect(after.rows[0]).toEqual([120_000, null]);
    expect((await service.rows(docId, p.sheet, 150_000, 150_001)).rows[0]).toEqual([150_000, 300_000]);
    await service.discard(docId);
  }, 60_000);

  it("incremental loading (checkpoints) matches a full replay", async () => {
    const docId = await importSales("增量.xlsx");
    const service = drafts();
    const sheet = "销售";
    const snap = (m: any) =>
      JSON.stringify(
        [m.applied, m.current].map((st: any) =>
          st.sheets.map((x: any) => [x.name, x.sheetOrigin, x.copiedFrom ?? null, x.rows, x.formulas, x.rowOrigin, x.colOrigin, x.colCount]),
        ),
      );
    const check = async () => {
      const fresh = new DraftService(new DocumentStore(), readWorkbook);
      expect(snap(await service.load(docId))).toBe(snap(await fresh.load(docId)));
      const name = (await service.load(docId)).current.sheets[0]!.name;
      const [a, b] = [await service.preview(docId, name), await fresh.preview(docId, name)];
      expect(JSON.stringify(a.diff)).toBe(JSON.stringify(b.diff));
    };
    const user = (cells: any[]) => service.addEntry(docId, { author: "user", label: "e", ops: [{ kind: "setCells", sheet, cells }] });

    await user([{ r: 2, c: 1, v: "甲" }]);
    await check();
    await run(transform, { docId, sheet, ops: [{ op: "trim" }, { op: "dedupe" }, { op: "sort", by: [{ column: "销量", desc: true }] }] });
    await check();
    await service.accept(docId);
    await check();
    await user([{ r: 3, c: 2, v: "乙" }]);
    await service.addEntry(docId, { author: "user", label: "i", ops: [{ kind: "insertRows", sheet, at: 4, count: 2 }] });
    await user([{ r: 4, c: 0, v: "新行" }]);
    await check();
    await service.undo(docId);
    await service.undo(docId);
    await check();
    await service.redo(docId);
    await check();
    await run(edit, { docId, sheet, actions: [{ type: "set", range: "H3", values: 1 }] }); // minor -> applied
    await check();
    await run(edit, { docId, sheet, actions: [{ type: "deleteRows", from: 3, count: 1 }] }); // pending
    await check();
    await service.reject(docId);
    await check();
    // Sheet identity through checkpoints: rename, copy, edit the copy, then a pending rename.
    await service.addEntry(docId, { author: "user", label: "r", ops: [{ kind: "renameSheet", sheet, name: "销售2" }] });
    await service.addEntry(docId, { author: "user", label: "c", ops: [{ kind: "duplicateSheet", sheet: "销售2", name: "副本" }] });
    await service.addEntry(docId, { author: "user", label: "e", ops: [{ kind: "setCells", sheet: "副本", cells: [{ r: 2, c: 1, v: "改" }] }] });
    await check();
    await service.addEntry(docId, { author: "agent", label: "p", ops: [{ kind: "renameSheet", sheet: "副本", name: "副本2" }] });
    await check();
    await service.accept(docId);
    await check();
    const m = await service.load(docId);
    expect(m.applied.sheets.map((x) => [x.name, x.sheetOrigin, x.copiedFrom ?? null])).toEqual([
      ["销售2", "销售", null],
      ["副本2", null, "销售"],
      ["说明", "说明", null],
    ]);
    await service.discard(docId);
  });

  it("sheet management: rename/duplicate/delete/move/add keep styles and fix references", async () => {
    const docId = await importSales("工作表.xlsx");
    const service = drafts();
    const add = (ops: any[]) => service.addEntry(docId, { author: "user", label: "s", ops });
    // A formula on 说明 that points at 销售, so the rename has something to rewrite.
    await add([{ kind: "setCells", sheet: "说明", cells: [{ r: 1, c: 0, v: null, f: "SUM(销售!E3:E7)" }] }]);
    await add([{ kind: "renameSheet", sheet: "销售", name: "Sales 2026" }]);
    let m = await service.load(docId);
    expect(m.current.sheets.map((s) => s.name)).toEqual(["Sales 2026", "说明"]);
    expect(m.current.sheets[1]!.formulas[1]).toEqual({ 0: "SUM('Sales 2026'!E3:E7)" });
    // Renaming alone is not a cell change.
    expect((await service.preview(docId, "Sales 2026")).diff!.changedCount).toBe(0);

    await add([{ kind: "duplicateSheet", sheet: "Sales 2026", name: "副本" }]);
    await add([{ kind: "setCells", sheet: "副本", cells: [{ r: 2, c: 1, v: "副本改" }] }]);
    m = await service.load(docId);
    expect(m.current.sheets[0]!.rows[2]![1]).toBe("华东"); // the original is untouched
    expect((await service.preview(docId, "副本")).diff!.addedRows.length).toBeGreaterThan(0); // a copy is new

    await add([{ kind: "addSheet", sheet: "汇总" }]);
    await add([{ kind: "setCells", sheet: "汇总", cells: [{ r: 0, c: 0, v: "合计" }] }]);
    await add([{ kind: "moveSheet", sheet: "说明", to: 0 }]);
    await expect(add([{ kind: "renameSheet", sheet: "汇总", name: "说明" }])).rejects.toThrow(/已存在/);
    await expect(add([{ kind: "addSheet", sheet: "a/b" }])).rejects.toThrow(/字符/);

    const { meta } = await service.commit(docId);
    const wb = await openSaved(meta.id);
    expect(wb.worksheets.map((w) => w.name)).toEqual(["说明", "Sales 2026", "副本", "汇总"]);
    const sales = wb.getWorksheet("Sales 2026")!;
    expect(sales.getCell("A1").isMerged).toBe(true);
    expect(sales.getCell("A3").value).toBeInstanceOf(Date);
    expect(sales.getColumn(1).width).toBe(14);
    const copy = wb.getWorksheet("副本")!;
    expect(copy.getCell("B3").value).toBe("副本改");
    expect(copy.getCell("A1").isMerged).toBe(true); // copied with its merges and formats
    expect(copy.getColumn(1).width).toBe(14);
    expect((copy.getCell("F4").value as any).formula).toBe("D4*E4");
    expect(wb.getWorksheet("说明")!.getCell("A1").font?.color?.argb).toBe("FFFF0000");
    expect((wb.getWorksheet("说明")!.getCell("A2").value as any).formula).toBe("SUM('Sales 2026'!E3:E7)");
    expect(wb.getWorksheet("汇总")!.getCell("A1").value).toBe("合计");

    // Deleting a sheet turns references to it into #REF! and drops it from the file.
    const id2 = await importSales("删表.xlsx");
    await service.addEntry(id2, { author: "user", label: "f", ops: [{ kind: "setCells", sheet: "说明", cells: [{ r: 1, c: 0, v: null, f: "销售!E3*2" }] }] });
    await service.addEntry(id2, { author: "user", label: "d", ops: [{ kind: "deleteSheet", sheet: "销售" }] });
    await expect(service.addEntry(id2, { author: "user", label: "d", ops: [{ kind: "deleteSheet", sheet: "说明" }] })).rejects.toThrow(/至少/);
    const saved = await openSaved((await service.commit(id2)).meta.id);
    expect(saved.worksheets.map((w) => w.name)).toEqual(["说明"]);
    expect((saved.getWorksheet("说明")!.getCell("A2").value as any).formula).toBe("#REF!*2");
  });

  it("renamed/deleted sheets update defined names; copies keep the source's own rules", async () => {
    const service = drafts();
    const wb = new ExcelJS.Workbook();
    const ws = wb.addWorksheet("参数表");
    ws.addRows([["税率", 0.13], ["状态", "进行中"]]);
    ws.addConditionalFormatting({ ref: "B1:B1", rules: [{ type: "cellIs", operator: "greaterThan", formulae: ["0.1"], priority: 1, style: { font: { bold: true } } } as any] });
    (ws as any).dataValidations.add("B2", { type: "list", formulae: ['"待办,进行中,完成"'], allowBlank: true });
    wb.addWorksheet("旧表").addRow(["x"]);
    wb.definedNames.add("'参数表'!$B$1", "税率");
    wb.definedNames.add("旧表!$A$1", "旧值");
    const f = path.join(dir, "命名区域.xlsx");
    await wb.xlsx.writeFile(f);
    const docId = (await new DocumentStore().importFile(f)).id;
    const add = (ops: any[]) => service.addEntry(docId, { author: "user", label: "s", ops });
    await add([{ kind: "renameSheet", sheet: "参数表", name: "Params 2026" }]);
    await add([{ kind: "duplicateSheet", sheet: "Params 2026", name: "副本" }]);
    await add([{ kind: "deleteSheet", sheet: "旧表" }]);
    const m = await service.load(docId);
    expect(m.current.definedNames.map((n) => [n.name, n.ref])).toEqual([["税率", "'Params 2026'!$B$1"]]);
    const saved = await openSaved((await service.commit(docId)).meta.id);
    const names = (saved.definedNames as any).model as { name: string; ranges: string[] }[];
    expect(names.map((n) => [n.name, n.ranges])).toEqual([["税率", ["'Params 2026'!$B$1"]]]);
    const copy = saved.getWorksheet("副本")! as any;
    expect(copy.conditionalFormattings).toHaveLength(1);
    expect(Object.values(copy.dataValidations.model).some((v: any) => v?.type === "list")).toBe(true);
  });

  it("agent sheet changes always wait for review", async () => {
    const docId = await importSales("审阅表.xlsx");
    const r = await drafts().addEntry(docId, { author: "agent", label: "x", ops: [{ kind: "renameSheet", sheet: "说明", name: "备注" }] });
    expect(r.entry.status).toBe("pending");
    await drafts().discard(docId);
  });

  it("formatting follows rows, merges over the file's style and is saved", async () => {
    const docId = await importSales("格式.xlsx");
    const service = drafts();
    const add = (ops: any[]) => service.addEntry(docId, { author: "user", label: "f", ops });
    const sheet = "销售";
    // Header row bold + fill; B3 red text; amounts with thousands separators.
    await add([{ kind: "format", sheet, r0: 1, r1: 1, c0: 0, c1: 5, style: { bold: true, fill: "FFF2CC" } }]);
    await add([{ kind: "format", sheet, r0: 2, r1: 2, c0: 1, c1: 1, style: { color: "FF0000", align: "center" } }]);
    await add([{ kind: "format", sheet, r0: 2, r1: 6, c0: 4, c1: 4, style: { numFmt: "#,##0.00" } }]);
    let p = await service.preview(docId, sheet);
    expect(p.styles).toContainEqual([2, 1, { color: "FF0000", align: "center" }]);
    // Insert a row above row 3 and sort: B3's formatting moves with its row (华东 -> row 4, then wherever 华东 goes).
    await add([{ kind: "insertRows", sheet, at: 2, count: 1 }]);
    p = await service.preview(docId, sheet);
    expect(p.styles).toContainEqual([3, 1, { color: "FF0000", align: "center" }]);
    // null removes one attribute; clear resets.
    await add([{ kind: "format", sheet, r0: 3, r1: 3, c0: 1, c1: 1, style: { align: null } }]);
    await add([{ kind: "format", sheet, r0: 1, r1: 1, c0: 5, c1: 5, style: { clear: true } }]);
    p = await service.preview(docId, sheet);
    expect(p.styles).toContainEqual([3, 1, { color: "FF0000" }]);
    expect(p.styles).toContainEqual([1, 5, { clear: true }]);

    const { meta } = await service.commit(docId);
    const ws = (await openSaved(meta.id)).getWorksheet(sheet)!;
    expect(ws.getCell("A2").font?.bold).toBe(true);
    expect((ws.getCell("A2").fill as any)?.fgColor?.argb).toBe("FFFFF2CC");
    expect(ws.getCell("F2").font?.bold).toBeFalsy(); // cleared
    expect(ws.getCell("B4").font?.color?.argb).toBe("FFFF0000");
    expect(ws.getCell("B4").value).toBe("华东");
    expect(ws.getCell("B5").font?.color?.argb).toBeUndefined(); // shared styles were not mutated
    expect(ws.getCell("E4").numFmt).toBe("#,##0.00");
    expect(ws.getCell("A4").value).toBeInstanceOf(Date); // date format kept beside the new formats
  });

  it("formatting a range past the data doesn't grow the sheet", async () => {
    const docId = await importSales("大范围格式.xlsx");
    const f = await run(formatTool, { docId, sheet: "销售", actions: [{ type: "style", range: "A1:Z1000", style: { bold: true } }] });
    expect(f.status).toBe("applied"); // no "990 added rows"
    const p = await drafts().preview(docId, "销售");
    expect([p.rowCount, p.colCount]).toEqual([7, 6]);
    expect(p.styles).toHaveLength(7 * 6);
    const ws = (await openSaved((await drafts().commit(docId)).meta.id)).getWorksheet("销售")!;
    expect(ws.rowCount).toBe(7);
    expect(ws.getCell("A1").isMerged).toBe(true); // patched in place, not rebuilt
  });

  it("formatting moves through transforms and sorting", () => {
    const g = {
      definedNames: [],
      sheets: [{
        name: "S", hidden: false, merges: [], formulaCount: 0, referencedSheets: [], rowCount: 4, colCount: 2,
        rows: [["名", "数"], ["b", 2], ["a", 1], ["b", 2]],
      }],
    };
    const st = cloneState(initialState(g as any));
    applyOps(st, [{ kind: "format", sheet: "S", r0: 2, r1: 2, c0: 0, c1: 1, style: { bold: true } }]);
    applyOps(st, [{ kind: "sortRows", sheet: "S", col: 0, desc: false }]);
    expect(st.sheets[0]!.styles[1]).toEqual({ 0: { bold: true }, 1: { bold: true } }); // "a" moved to row 2
    applyOps(st, [{ kind: "transform", sheet: "S", headerRow: 0, ops: [{ op: "reorderColumns", columns: ["数", "名"] }, { op: "dedupe", keep: "first" }] }]);
    const out = st.sheets[0]!;
    expect(out.rows).toEqual([["数", "名"], [1, "a"], [2, "b"]]);
    expect(out.styles[1]).toEqual({ 0: { bold: true }, 1: { bold: true } });
    expect(out.styles[2]).toBeUndefined();
  });

  it("freeze panes are saved (and can be removed)", async () => {
    const service = drafts();
    const docId = await importSales("冻结.xlsx");
    await service.addEntry(docId, { author: "user", label: "f", ops: [{ kind: "freeze", sheet: "销售", rows: 2, cols: 1 }] });
    expect((await service.preview(docId, "销售")).freeze).toEqual({ rows: 2, cols: 1 });
    const ws = (await openSaved((await service.commit(docId)).meta.id)).getWorksheet("销售")!;
    expect(ws.views[0]).toMatchObject({ state: "frozen", xSplit: 1, ySplit: 2 });
    expect(ws.getCell("A1").isMerged).toBe(true);
  });

  it("conditional formats follow row inserts and are saved as Excel rules", async () => {
    const service = drafts();
    const docId = await importSales("条件格式.xlsx");
    const add = (ops: any[]) => service.addEntry(docId, { author: "user", label: "c", ops });
    await add([{ kind: "addConditional", sheet: "销售", r0: 2, r1: 6, c0: 4, c1: 4, rule: { when: { type: "compare", op: "gt", value: 25 }, style: { fill: "FFC7CE", color: "9C0006" } } }]);
    await add([{ kind: "addConditional", sheet: "销售", r0: 2, r1: 6, c0: 1, c1: 1, rule: { when: { type: "contains", text: "华东" }, style: { bold: true } } }]);
    await add([{ kind: "insertRows", sheet: "销售", at: 0, count: 1 }]);
    let p = await service.preview(docId, "销售");
    expect(p.conditional.map((f) => [f.r0, f.r1, f.c0])).toEqual([[3, 7, 4], [3, 7, 1]]);
    // Clearing part of a range keeps the rule on the rest; clearing all of it removes it.
    await add([{ kind: "clearConditional", sheet: "销售", r0: 3, r1: 3, c0: 1, c1: 1 }]);
    p = await service.preview(docId, "销售");
    expect(p.conditional.filter((f) => f.c0 === 1).map((f) => [f.r0, f.r1])).toEqual([[4, 7]]);
    await add([{ kind: "clearConditional", sheet: "销售", r0: 3, r1: 7, c0: 1, c1: 1 }]);
    p = await service.preview(docId, "销售");
    expect(p.conditional).toHaveLength(1);
    const ws = (await openSaved((await service.commit(docId)).meta.id)).getWorksheet("销售")!;
    const cf = (ws as any).conditionalFormattings as { ref: string; rules: any[] }[];
    expect(cf).toHaveLength(1);
    expect(cf[0]!.ref).toBe("E4:E8");
    expect(cf[0]!.rules[0]).toMatchObject({ type: "cellIs", operator: "greaterThan", formulae: ["25"] });

    // Text with quotes stays a valid formula.
    const id2 = await importSales("引号.xlsx");
    await service.addEntry(id2, { author: "user", label: "c", ops: [{ kind: "addConditional", sheet: "销售", r0: 2, r1: 6, c0: 1, c1: 1, rule: { when: { type: "contains", text: '他说"好"' }, style: { bold: true } } }] });
    const ws2 = (await openSaved((await service.commit(id2)).meta.id)).getWorksheet("销售")!;
    expect(((ws2 as any).conditionalFormattings[0].rules[0] as any).formulae).toEqual(['NOT(ISERROR(SEARCH("他说""好""",B3)))']);
  });

  it("agent tools: excel_format applies directly, excel_sheets waits for review, excel_edit sorts", async () => {
    const service = drafts();
    const docId = await importSales("AI格式.xlsx");
    const f = await run(formatTool, {
      docId,
      sheet: "销售",
      actions: [
        { type: "style", range: "A2:F2", style: { bold: true, fill: "DDEBF7" } },
        { type: "style", range: "E:E", style: { numFmt: "#,##0.00" } },
        { type: "conditional", range: "E3:E7", rule: { when: { type: "compare", op: "gte", value: 30 }, style: { fill: "FFC7CE" } } },
        { type: "freeze", rows: 2, cols: 0 },
      ],
    });
    expect(f.status).toBe("applied"); // formatting changes no values: no review needed
    expect(formatTool.toModelOutput(f).value).toMatch(/冻结/);
    expect(formatTool.toModelOutput(f).value).not.toMatch(/没有实际变化/);
    const readTool = (await import("../agent/tools/excel_read_range")).default as any;
    const read = readTool.toModelOutput(await run(readTool, { docId, sheet: "销售", range: "A1:F3" })).value;
    expect(read).toMatch(/A2: \{"bold":true,"fill":"DDEBF7"\}/);
    expect(read).toMatch(/条件格式/);
    expect(read).toMatch(/冻结窗格：前 2 行/);
    const p = await service.preview(docId, "销售");
    expect(p.styles).toContainEqual([1, 0, { bold: true, fill: "DDEBF7" }]);
    expect(p.styles.filter(([, c]) => c === 4).length).toBe(p.rowCount);
    expect(p.freeze).toEqual({ rows: 2, cols: 0 });
    expect(p.conditional).toHaveLength(1);

    const sh = await run(sheetsTool, { docId, actions: [{ type: "add", name: "汇总", position: 1 }, { type: "rename", sheet: "说明", name: "备注" }] });
    expect(sh.status).toBe("pending");
    expect(sh.sheets).toEqual(["汇总", "销售", "备注"]);
    await service.accept(docId);

    const e = await run(edit, { docId, sheet: "销售", actions: [{ type: "sort", column: "E", desc: true }] });
    expect(e.status).toBe("pending"); // rows moved
    await service.accept(docId);
    const rows = (await service.preview(docId, "销售")).rows;
    expect(rows.slice(2, 7).map((r) => r[4])).toEqual([50, 30, 30, 20, 20]);
    expect(rows[0]![0]).toBe("2026 年销售明细");
    await service.discard(docId);
  });

  it("data validation: lists and number ranges are saved, follow inserts, newer rules replace older", async () => {
    const service = drafts();
    const docId = await importSales("数据验证.xlsx");
    await run(formatTool, {
      docId,
      sheet: "销售",
      actions: [
        { type: "validation", range: "B3:B7", rule: { type: "list", values: ["华东", "华南", "华北"] } },
        { type: "validation", range: "D3:D7", rule: { type: "number", min: 0, max: 1000, integer: true } },
        { type: "validation", range: "D3:D4", rule: { type: "number", min: 1 } }, // replaces D3:D4 only
      ],
    });
    await service.addEntry(docId, { author: "user", label: "i", ops: [{ kind: "insertRows", sheet: "销售", at: 0, count: 1 }] });
    const p = await service.preview(docId, "销售");
    expect(p.validations.map((v) => [v.r0, v.r1, v.c0, v.rule.type === "number" ? v.rule.min : "list"])).toEqual([
      [3, 7, 1, "list"],
      [5, 7, 3, 0], // D5:D7 (now D6:D8) keeps the 0–1000 rule
      [3, 4, 3, 1],
    ]);
    const ws = (await openSaved((await service.commit(docId)).meta.id)).getWorksheet("销售")!;
    const model = (ws as any).dataValidations.model as Record<string, any>;
    const list = Object.entries(model).find(([, v]) => v?.type === "list");
    expect(list?.[1]).toMatchObject({ type: "list", formulae: ['"华东,华南,华北"'], showErrorMessage: true });
    const nums = Object.values(model).filter((v: any) => v?.type === "decimal" || v?.type === "whole");
    expect(nums).toContainEqual(expect.objectContaining({ type: "decimal", operator: "greaterThanOrEqual", formulae: [1] }));
    expect(nums).toContainEqual(expect.objectContaining({ type: "whole", operator: "between", formulae: [0, 1000] }));

    // "Integers only" (no bounds) accepts every integer, not "≤ 0".
    const id2 = await importSales("整数验证.xlsx");
    await run(formatTool, { docId: id2, sheet: "销售", actions: [{ type: "validation", range: "D3:D7", rule: { type: "number", integer: true } }] });
    const ws2 = (await openSaved((await service.commit(id2)).meta.id)).getWorksheet("销售")!;
    const v2 = Object.values((ws2 as any).dataValidations.model as Record<string, any>).find((v: any) => v?.type === "whole");
    expect(v2).toMatchObject({ operator: "between", formulae: [-2147483648, 2147483647], error: "请输入整数" });
    // Lists Excel can't store inline are rejected up front.
    await expect(run(formatTool, { docId: id2, sheet: "销售", actions: [{ type: "validation", range: "B3", rule: { type: "list", values: ["北京,朝阳"] } }] })).rejects.toThrow(/逗号/);
    const long = Array.from({ length: 60 }, (_, i) => `很长的产品名称${i}`);
    await expect(run(formatTool, { docId: id2, sheet: "销售", actions: [{ type: "validation", range: "B3", rule: { type: "list", values: long } }] })).rejects.toThrow(/255/);
  });

  it("excel_lookup matches across documents and within a workbook (INDEX/MATCH)", async () => {
    const service = drafts();
    const make = async (name: string, sheets: Record<string, unknown[][]>) => {
      const wb = new ExcelJS.Workbook();
      for (const [n, rows] of Object.entries(sheets)) wb.addWorksheet(n).addRows(rows);
      const f = path.join(dir, name);
      await wb.xlsx.writeFile(f);
      return (await new DocumentStore().importFile(f)).id;
    };
    const orders = await make("订单.xlsx", {
      订单: [["订单号", "客户", "金额"], [1, "张三", 100], [2, " 李四 ", 50], [3, "王五", 70], [4, "ZHAO", 30]],
      客户: [["客户", "城市"], ["张三", "上海"], ["李四", "北京"]],
    });
    const customers = await make("客户表.xlsx", {
      名单: [["客户名", "电话", "等级"], ["张三", "138", "A"], ["李四", "139", "B"], ["zhao", "137", "C"], ["张三", "000", "Z"]],
    });

    const out = await run(lookupTool, {
      docId: orders, sheet: "订单", key: "客户", from: { docId: customers, key: "客户名" }, columns: ["电话", "等级"], rename: { 等级: "客户等级" },
    });
    expect(out.status).toBe("pending");
    expect([out.matched, out.rows, out.missingCount]).toEqual([3, 4, 1]);
    expect(out.missing).toEqual(["第 4 行：王五"]);
    expect(out.duplicateKeys).toEqual(["张三"]);
    expect(out.newColumns).toEqual(["D 电话", "E 客户等级"]);
    let rows = (await service.preview(orders, "订单")).rows;
    expect(rows.map((r) => [r[3], r[4]])).toEqual([["电话", "客户等级"], ["138", "A"], ["139", "B"], [null, null], ["137", "C"]]);
    await service.accept(orders);

    const f = await run(lookupTool, { docId: orders, sheet: "订单", key: "客户", from: { sheet: "客户" }, columns: ["城市"], asFormula: true });
    expect(f.formula).toBe(true);
    // " 李四 " (padded) matches 李四 for the tool but not for MATCH: that row gets a value.
    expect(f.valueOnly).toBe(1);
    expect(lookupTool.toModelOutput(f).value).toMatch(/1 行.*数值/);
    await service.accept(orders);
    const p = await service.preview(orders, "订单");
    expect(p.rows[1]![5]).toBe("上海");
    expect(p.formulas).toContainEqual([1, 5, 'IFERROR(INDEX(客户!$B:$B,MATCH(B2,客户!$A:$A,0)),"")']);
    expect(p.rows[2]![5]).toBe("北京");
    expect(p.formulas.some(([r, c]) => r === 2 && c === 5)).toBe(false);
    const ws = (await openSaved((await service.commit(orders)).meta.id)).getWorksheet("订单")!;
    expect((ws.getCell("F2").value as any).formula).toBe('IFERROR(INDEX(客户!$B:$B,MATCH(B2,客户!$A:$A,0)),"")');
    expect(ws.getCell("D2").value).toBe("138");
  });

  it("excel_pivot builds a summary sheet with SUMIFS formulas, totals and a values fallback", async () => {
    const service = drafts();
    const wb = new ExcelJS.Workbook();
    wb.addWorksheet("明细").addRows([
      ["区域", "产品", "金额", "日期"],
      ["华东", "A", 10, new Date(Date.UTC(2026, 0, 1))],
      ["华南", "B", 5, new Date(Date.UTC(2026, 0, 2))],
      ["华东", "B", 7, new Date(Date.UTC(2026, 0, 2))],
      ["华东", "A", 3, new Date(Date.UTC(2026, 0, 3))],
      [null, "A", 1, new Date(Date.UTC(2026, 0, 3))],
    ]);
    const f = path.join(dir, "透视.xlsx");
    await wb.xlsx.writeFile(f);
    const docId = (await new DocumentStore().importFile(f)).id;

    const out = await run(pivotTool, { docId, sheet: "明细", rows: ["区域"], columns: "产品", value: { fn: "sum", column: "金额" } });
    expect(out.status).toBe("pending");
    expect(out.formulas).toBe(true);
    expect(out.sheet).toBe("明细汇总");
    await service.accept(docId);
    const p = await service.preview(docId, "明细汇总");
    expect(p.rows).toEqual([
      ["区域", "A", "B", "合计"],
      ["华东", 13, 7, 20],
      ["华南", 0, 5, 5],
      ["(空)", 1, 0, 1],
      ["合计", 14, 12, 26],
    ]);
    const fm = new Map(p.formulas.map(([r, c, t]) => [`${r}:${c}`, t]));
    expect(fm.get("1:1")).toBe('IFERROR(SUMIFS(明细!$C$2:$C$6,明细!$A$2:$A$6,"=华东",明细!$B$2:$B$6,"=A"),"")');
    expect(fm.get("3:1")).toBeUndefined(); // blank key: value only
    expect(fm.get("1:3")).toBe("SUM(B2:C2)");
    expect(fm.get("4:1")).toBe("SUM(B2:B4)");
    expect(p.freeze).toEqual({ rows: 1, cols: 1 });

    // Grouping by a date column can't be expressed with SUMIFS criteria: values instead.
    const byDate = await run(pivotTool, { docId, sheet: "明细", rows: ["日期"], value: { fn: "avg", column: "金额" } });
    expect(byDate.formulas).toBe(false);
    expect(pivotTool.toModelOutput(byDate).value).toMatch(/按日期分组/);
    await service.accept(docId);
    const d = await service.preview(docId, "明细汇总 2");
    expect(d.rows.slice(1, 4)).toEqual([["2026-01-01", 10], ["2026-01-02", 6], ["2026-01-03", 2]]);
    // avg without filters: the grand total is a plain AVERAGE, not an argument-less AVERAGEIFS.
    const avg = await run(pivotTool, { docId, sheet: "明细", rows: ["产品"], value: { fn: "avg", column: "金额" } });
    expect(avg.formulas).toBe(true);
    await service.accept(docId);
    const a = await service.preview(docId, "明细汇总 3");
    const af = new Map(a.formulas.map(([r, c, t]) => [`${r}:${c}`, t]));
    expect(af.get("3:1")).toBe('IFERROR(AVERAGE(明细!$C$2:$C$6),"")');
    expect(af.get("1:1")).toBe('IFERROR(AVERAGEIFS(明细!$C$2:$C$6,明细!$B$2:$B$6,"=A"),"")');
    expect(a.styles.find(([r, c]) => r === 1 && c === 1)?.[2].numFmt).toBe("#,##0.00"); // 4.666…
    // Counting a column counts its non-blank cells, in formulas too.
    const cnt = await run(pivotTool, { docId, sheet: "明细", rows: ["产品"], value: { fn: "count", column: "区域" } });
    await service.accept(docId);
    const cn = await service.preview(docId, cnt.sheet);
    expect(cn.rows[1]).toEqual(["A", 2]); // one A row has no 区域
    expect(new Map(cn.formulas.map(([r, c, t]) => [`${r}:${c}`, t])).get("1:1")).toBe('COUNTIFS(明细!$B$2:$B$6,"=A",明细!$A$2:$A$6,"<>")');
    expect(cn.styles.find(([r, c]) => r === 1 && c === 1)?.[2].numFmt).toBe("#,##0");
    const ws = (await openSaved((await service.commit(docId)).meta.id)).getWorksheet("明细汇总")!;
    expect((ws.getCell("B2").value as any).formula).toMatch(/^IFERROR\(SUMIFS/);
    expect((ws.getCell("B2").value as any).result).toBe(13);
    expect(ws.getCell("A1").font?.bold).toBe(true);
  });

  it("excel_pivot falls back to values when keys differ only by case", async () => {
    const wb = new ExcelJS.Workbook();
    wb.addWorksheet("S").addRows([["名", "值"], ["abc", 1], ["ABC", 2], [">5", 3]]);
    const f = path.join(dir, "大小写.xlsx");
    await wb.xlsx.writeFile(f);
    const docId = (await new DocumentStore().importFile(f)).id;
    const out = await run(pivotTool, { docId, sheet: "S", rows: ["名"], value: { fn: "sum", column: "值" } });
    expect(out.formulas).toBe(false);
    expect(pivotTool.toModelOutput(out).value).toMatch(/大小写/);
    await drafts().discard(docId);
    // Without the collision, a label like ">5" is matched literally ("=>5"), not as an operator.
    const wb2 = new ExcelJS.Workbook();
    wb2.addWorksheet("S").addRows([["名", "值"], ["abc", 1], [">5", 3], ["a*", 4]]);
    const f2 = path.join(dir, "运算符.xlsx");
    await wb2.xlsx.writeFile(f2);
    const id2 = (await new DocumentStore().importFile(f2)).id;
    await run(pivotTool, { docId: id2, sheet: "S", rows: ["名"], value: { fn: "sum", column: "值" } });
    await drafts().accept(id2);
    const fs2 = (await drafts().preview(id2, "S汇总")).formulas.map(([, , t]) => t).join(" ");
    expect(fs2).toContain('"=>5"');
    expect(fs2).toContain('"=a~*"');
    await drafts().discard(id2);
  });

  it("recipes: capture portable steps from one table and replay them on a bigger one", async () => {
    const service = drafts();
    const make = async (name: string, sheet: string, rows: unknown[][]) => {
      const wb = new ExcelJS.Workbook();
      wb.addWorksheet(sheet).addRows(rows);
      const f = path.join(dir, name);
      await wb.xlsx.writeFile(f);
      return (await new DocumentStore().importFile(f)).id;
    };
    const jan = await make("一月.xlsx", "一月", [["客户", "区域", "金额"], [" 张三 ", "华东", 10], ["李四", "华南", 30], ["李四", "华南", 30]]);
    await run(transform, { docId: jan, sheet: "一月", ops: [{ op: "trim" }, { op: "dedupe" }] });
    await service.accept(jan);
    const add = (ops: any[]) => service.addEntry(jan, { author: "user", label: "x", ops });
    await add([{ kind: "sortRows", sheet: "一月", col: 2, desc: true }]);
    await add([{ kind: "format", sheet: "一月", r0: 0, r1: 0, c0: 0, c1: 2, style: { bold: true } }]);
    await add([{ kind: "format", sheet: "一月", r0: 1, r1: 2, c0: 2, c1: 2, style: { numFmt: "#,##0.00" } }]); // runs to the last row
    await add([{ kind: "setCells", sheet: "一月", cells: [{ r: 1, c: 0, v: "手改" }] }]); // data-specific: skipped
    await add([{ kind: "freeze", sheet: "一月", rows: 1, cols: 0 }]);

    const saved = await run(recipeSave, { docId: jan, name: "月度清洗" });
    expect(saved.skipped).toBe(1);
    expect(saved.steps).toEqual([
      "清洗：trim、dedupe",
      "按「金额」降序排序",
      "格式（「客户、区域、金额」列 · 表头）",
      "格式（「金额」列 · 全部数据行）",
      "冻结到表头",
    ]);
    expect(recipeList.toModelOutput(await run(recipeList, {})).value).toMatch(/月度清洗/);

    // A different month: another sheet name, a title row above the header, more rows, columns in another order.
    const feb = await make("二月.xlsx", "Sheet1", [
      ["二月客户明细"],
      ["区域", "客户", "金额"],
      ["华北", "王五 ", 5],
      ["华东", "赵六", 50],
      ["华东", "赵六", 50],
      ["华南", "孙七", 20],
      ["华东", "周八", 8],
    ]);
    const applied = await run(recipeApply, { docId: feb, recipe: "月度清洗" });
    expect(applied.status).toBe("pending");
    await service.accept(feb);
    const p = await service.preview(feb, "Sheet1");
    expect(p.rows.slice(0, 6)).toEqual([
      ["二月客户明细", null, null],
      ["区域", "客户", "金额"],
      ["华东", "赵六", 50],
      ["华南", "孙七", 20],
      ["华东", "周八", 8],
      ["华北", "王五", 5],
    ]);
    // Header formatting lands on the new header row (below the title), "to the end" covers every
    // data row, and the 金额 column is found by name.
    expect(p.styles.filter(([, , st]) => st.bold).map(([r, c]) => [r, c])).toEqual([[1, 0], [1, 1], [1, 2]]);
    const fmtRows = p.styles.filter(([, c, st]) => c === 2 && st.numFmt).map(([r]) => r);
    expect([Math.min(...fmtRows), Math.max(...fmtRows)]).toEqual([2, 5]);
    expect(p.freeze).toEqual({ rows: 2, cols: 0 }); // through the header
    // A sheet name that doesn't exist gets a clear error.
    await expect(run(recipeApply, { docId: feb, recipe: "月度清洗", sheet: "不存在" })).rejects.toThrow(/没有名为「不存在」/);
    // Freezing only the title rows above the header survives the round trip.
    const title = await make("标题冻结.xlsx", "T", [["标题"], ["名", "值"], ["a", 1]]);
    await service.addEntry(title, { author: "user", label: "f", ops: [{ kind: "freeze", sheet: "T", rows: 1, cols: 0 }] });
    expect((await run(recipeSave, { docId: title, name: "冻结标题" })).steps).toEqual(["冻结表头上方的行"]);
    const other = await make("另一张.xlsx", "T", [["标题"], ["名", "值"], ["b", 2]]);
    await run(recipeApply, { docId: other, recipe: "冻结标题" });
    await service.accept(other);
    expect((await service.preview(other, "T")).freeze).toEqual({ rows: 1, cols: 0 });
    // Columns found by name even when reordered.
    const mar = await make("三月.xlsx", "三月", [["金额", "客户", "区域"], [1, "a", "x"], [2, "b", "y"]]);
    await run(recipeApply, { docId: mar, recipe: "月度清洗" });
    await service.accept(mar);
    const q = await service.preview(mar, "三月");
    expect(q.styles.filter(([, c, st]) => c === 0 && st.numFmt).map(([r]) => r)).toEqual([1, 2]);
    expect(q.rows.slice(1).map((r) => r[0])).toEqual([2, 1]); // sorted by 金额 desc, found by name
    await service.discard(mar);
    expect((await run(recipeDelete, { recipe: "冻结标题" })).name).toBe("冻结标题");
    expect(recipeList.toModelOutput(await run(recipeList, {})).value).not.toMatch(/冻结标题/);
    await service.discard(feb);
  });
});

const { addNativeCharts, rangeRef } = await import("../agent/lib/formats/excel/native-chart");
const { renameInFormulas } = await import("../agent/lib/formats/excel/carry-charts");
const JSZip = (await import("jszip")).default;

describe("charts survive saving a draft", () => {
  /** The sales workbook with a bar chart on 销售 and a pie chart on 说明, both plotting 销售!B3:D7. */
  async function importWithCharts(name: string) {
    const src = path.join(dir, name);
    await makeSalesXlsx(src);
    const cats = { ref: rangeRef("销售", 1, 3, 7), values: ["华东", "华南", "华南", "华北", "华东"] };
    const series = [{ name: "销量", nameRef: rangeRef("销售", 3, 2), ref: rangeRef("销售", 3, 3, 7), values: [10, 5, 5, null, null] }];
    const buf = await addNativeCharts(await readFile(src), [
      { sheet: "销售", type: "bar", title: "销量", categories: cats, series, at: { col: 7, row: 1 } },
      { sheet: "说明", type: "pie", title: "占比", categories: cats, series, at: { col: 2, row: 1 } },
    ]);
    const { writeFile } = await import("node:fs/promises");
    await writeFile(src, buf);
    return (await new DocumentStore().importFile(src)).id;
  }

  async function savedZip(docId: string) {
    const s = new DocumentStore();
    return JSZip.loadAsync(await readFile(s.filePath(await s.get(docId))));
  }

  async function chartsBySheet(zip: import("jszip")) {
    const out: Record<string, string[]> = {};
    const wb = await zip.file("xl/workbook.xml")!.async("string");
    const rels = await zip.file("xl/_rels/workbook.xml.rels")!.async("string");
    for (const [, name, rid] of wb.matchAll(/<sheet [^>]*name="([^"]+)"[^>]*r:id="([^"]+)"/g)) {
      const target = new RegExp(`Id="${rid}"[^>]*Target="([^"]+)"`).exec(rels)?.[1] ?? new RegExp(`Target="([^"]+)"[^>]*Id="${rid}"`).exec(rels)![1];
      const part = `xl/${target!.replace(/^\/?xl\//, "")}`;
      const sheetRels = await zip.file(part.replace(/([^/]+)$/, "_rels/$1.rels"))?.async("string");
      const drawing = sheetRels && /Target="\.\.\/drawings\/([^"]+)"/.exec(sheetRels)?.[1];
      if (!drawing) continue;
      expect(await zip.file(part)!.async("string")).toMatch(/<drawing r:id=/);
      const dRels = await zip.file(`xl/drawings/_rels/${drawing}.rels`)!.async("string");
      out[name!] = await Promise.all([...dRels.matchAll(/Target="\.\.\/charts\/([^"]+)"/g)].map(([, c]) => zip.file(`xl/charts/${c}`)!.async("string")));
    }
    return out;
  }

  it("a plain edit keeps every chart", async () => {
    const docId = await importWithCharts("图表1.xlsx");
    await run(edit, { docId, sheet: "销售", actions: [{ type: "set", range: "E3", values: 25 }] });
    const { meta, warnings } = await drafts().commit(docId);
    expect(warnings).toEqual([]);
    const zip = await savedZip(meta.id);
    const charts = await chartsBySheet(zip);
    expect(Object.keys(charts).sort()).toEqual(["说明", "销售"]);
    expect(charts["销售"]![0]).toContain("<c:barChart>");
    expect(charts["说明"]![0]).toContain("<c:doughnutChart>");
    const types = await zip.file("[Content_Types].xml")!.async("string");
    expect(types.match(/drawingml\.chart\+xml/g)).toHaveLength(2);
    expect((await openSaved(meta.id)).getWorksheet("销售")!.getCell("E3").value).toBe(25);
  });

  it("renaming a sheet renames it in chart formulas; moved rows ask for a check", async () => {
    const docId = await importWithCharts("图表2.xlsx");
    await run(sheetsTool, { docId, actions: [{ type: "rename", sheet: "销售", name: "销售明细" }] });
    await drafts().accept(docId).catch(() => {});
    let r = await drafts().commit(docId);
    let charts = await chartsBySheet(await savedZip(r.meta.id));
    expect(charts["销售明细"]![0]).toContain("<c:f>'销售明细'!$B$3:$B$7</c:f>");
    expect(charts["说明"]![0]).toContain("<c:f>'销售明细'!$D$3:$D$7</c:f>");
    expect(r.warnings).toEqual([]);

    await run(edit, { docId: r.meta.id, sheet: "销售明细", actions: [{ type: "insertRows", before: 3, count: 1 }] });
    await drafts().accept(r.meta.id).catch(() => {});
    r = await drafts().commit(r.meta.id);
    charts = await chartsBySheet(await savedZip(r.meta.id));
    expect(Object.keys(charts).sort()).toEqual(["说明", "销售明细"]);
    expect(r.warnings.join("\n")).toMatch(/「销售明细」的行列有变化，请在 Excel 中核对图表的数据范围/);
  });

  it("deleting the data sheet warns about the charts that pointed at it", async () => {
    const docId = await importWithCharts("图表3.xlsx");
    await run(sheetsTool, { docId, actions: [{ type: "delete", sheet: "销售" }] });
    await drafts().accept(docId).catch(() => {});
    const { meta, warnings } = await drafts().commit(docId);
    const charts = await chartsBySheet(await savedZip(meta.id));
    expect(Object.keys(charts)).toEqual(["说明"]);
    expect(warnings.join("\n")).toMatch(/引用了已删除的工作表「销售」/);
  });

  it("renameInFormulas handles quoted and bare names", () => {
    const xml = "<c:f>'A b'!$A$1:$A$3</c:f><c:f>Sheet1!$B$1</c:f><c:f>(Sheet1!$A$1,Sheet10!$A$1)</c:f>";
    expect(renameInFormulas(xml, new Map([["A b", "C's"], ["Sheet1", "数据"]]))).toBe(
      "<c:f>'C''s'!$A$1:$A$3</c:f><c:f>'数据'!$B$1</c:f><c:f>('数据'!$A$1,Sheet10!$A$1)</c:f>",
    );
  });
});

describe("recipe suggestions", () => {
  it("recipeColumns lists the columns a recipe reads, not the ones it makes", async () => {
    const { recipeColumns } = await import("../agent/lib/drafts/recipes");
    const r = {
      id: "r_000000000000", name: "x", createdAt: "", source: "a.xlsx",
      steps: [
        { kind: "transform", sheet: "销售", ops: [
          { op: "trim" },
          { op: "rename", from: "区域", to: "大区" },
          { op: "cast", column: "大区", to: "string" }, // made by the rename: not required
          { op: "addColumn", name: "金额2", expr: "[销量] * [单价]", asFormula: true },
          { op: "fillNull", column: "金额2", method: "zero" },
          { op: "deleteRows", where: [{ column: "产品", op: "isEmpty" }] },
        ] },
        { kind: "sortRows", sheet: "销售", column: "日期", col: 0, desc: false },
      ],
    } as any;
    expect([...recipeColumns(r)].sort()).toEqual(["产品", "单价", "区域", "日期", "销量"].sort());
  });

  it("matchRecipes suggests recipes whose columns a sheet has", async () => {
    const { matchRecipes } = await import("../agent/lib/drafts/recipes");
    const docId = await importSales("建议.xlsx");
    const state = (await drafts().load(docId)).current;
    const recipe = (name: string, columns: string[], source = "一月.xlsx") =>
      ({ id: `r_${name.padEnd(12, "0")}`, name, createdAt: "", source, steps: [{ kind: "transform", sheet: "Sheet1", ops: [{ op: "trim", columns }] }] }) as any;
    const out = matchRecipes(
      [
        recipe("fits", ["区域", "销量"]),
        recipe("missing", ["区域", "客户"]),
        recipe("tooGeneric", ["区域"]),
        recipe("sameDoc", ["区域", "销量"], "建议.xlsx"),
      ],
      state,
      "建议.xlsx",
    );
    expect(out).toEqual([{ id: "r_fits00000000", name: "fits", sheet: "销售" }]);
  });
});

describe("recipes on many documents", () => {
  async function importOther(name: string) {
    const src = path.join(dir, name);
    const wb = new ExcelJS.Workbook();
    wb.addWorksheet("客户").addRows([["客户", "城市"], ["甲", "上海"]]);
    await wb.xlsx.writeFile(src);
    return (await new DocumentStore().importFile(src)).id;
  }

  it("applies to every fitting document, skips the rest, and can save each as a version", async () => {
    const { applyRecipeToMany, RecipeStore } = await import("../agent/lib/drafts/recipes");
    const store = new RecipeStore(process.env.DOC_STUDIO_WORKSPACE!);
    await store.save({
      name: "批量清洗",
      source: "模板.xlsx",
      steps: [{ kind: "transform", sheet: "销售", ops: [{ op: "trim", columns: ["区域"] }, { op: "dedupe", keep: "first" }] } as any],
    });
    const a = await importSales("批量-一月.xlsx");
    const b = await importSales("批量-二月.xlsx");
    const other = await importOther("批量-客户.xlsx");
    const busy = await importSales("批量-忙.xlsx");
    await run(transform, { docId: busy, sheet: "销售", ops: [{ op: "dedupe" }] }); // pending review

    const service = drafts();
    const first = await applyRecipeToMany(service, store, "批量清洗", [a, b, other, busy, a]);
    expect(first.results.map((r) => [r.name, r.ok, r.status ?? r.error])).toEqual([
      ["批量-一月.xlsx", true, "pending"], // dedupe removes a row: waits for review
      ["批量-二月.xlsx", true, "pending"],
      ["批量-客户.xlsx", false, "表头和配方不一致，已跳过"],
      ["批量-忙.xlsx", false, "有待确认的 AI 修改，已跳过"],
    ]);
    await service.discard(a);
    await service.discard(b);

    const saved = await applyRecipeToMany(service, store, "批量清洗", [a, b], { save: true });
    expect(saved.results.every((r) => r.ok && r.saved)).toBe(true);
    for (const r of saved.results) {
      expect(r.saved!.name).toMatch(/（编辑）\.xlsx$/);
      expect(await service.drafts.read(r.docId)).toBeNull(); // the draft went into the version
      const ws = (await openSaved(r.saved!.docId)).getWorksheet("销售")!;
      expect(ws.getCell("B5").value).toBe("华北"); // trimmed, moved up after the duplicate was removed
    }
    await service.discard(busy);
  });

  it("recipe_apply_many reports each document to the model", async () => {
    const many = (await import("../agent/tools/recipe_apply_many")).default as any;
    const a = await importSales("工具-一月.xlsx");
    const other = await importOther("工具-客户.xlsx");
    const out = await run(many, { recipe: "批量清洗", docIds: [a, other] });
    const text = many.toModelOutput(out).value as string;
    expect(text).toContain("1/2 个文档已套用");
    expect(text).toContain("「工具-客户.xlsx」");
    expect(text).toContain("表头和配方不一致");
    expect(text).toContain("不要替用户保存");
    await drafts().discard(a);
  });
});
