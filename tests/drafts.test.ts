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
        [m.applied, m.current].map((st: any) => st.sheets.map((x: any) => [x.rows, x.formulas, x.rowOrigin, x.colOrigin, x.colCount])),
      );
    const check = async () => {
      const fresh = new DraftService(new DocumentStore(), readWorkbook);
      expect(snap(await service.load(docId))).toBe(snap(await fresh.load(docId)));
      const [a, b] = [await service.preview(docId, sheet), await fresh.preview(docId, sheet)];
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
    await service.discard(docId);
  });
});
