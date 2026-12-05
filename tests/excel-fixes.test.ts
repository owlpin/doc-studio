// Regression tests for the Excel draft pipeline fixes (shared formulas, defined names, .xls
// conversion, consistent loads, data validations after row changes).
import path from "node:path";
import { describe, expect, it } from "vitest";
import { tmpDir } from "./helpers";

const dir = await tmpDir();
process.env.DOC_STUDIO_WORKSPACE = path.join(dir, "ws");

const ExcelJS = (await import("exceljs")).default;
const { DocumentStore } = await import("../agent/lib/document-store");
const { drafts } = await import("../agent/lib/excel-context");

type Wb = import("exceljs").Workbook;

let n = 0;
async function importWorkbook(build: (wb: Wb) => void): Promise<string> {
  const wb = new ExcelJS.Workbook();
  build(wb);
  const f = path.join(dir, `book-${n++}.xlsx`);
  await wb.xlsx.writeFile(f);
  return (await new DocumentStore().importFile(f)).id;
}

async function openDoc(docId: string): Promise<Wb> {
  const s = new DocumentStore();
  const wb = new ExcelJS.Workbook();
  await wb.xlsx.readFile(s.filePath(await s.get(docId)));
  return wb;
}

const names = (wb: Wb) => ((wb.definedNames as any).model as { name: string; ranges: string[] }[]).map((d) => [d.name, d.ranges]);
const add = (docId: string, ops: any[], author: "user" | "agent" = "user", label = "x") =>
  drafts().addEntry(docId, { author, label, ops });

describe("1. shared formulas survive a same-layout save", () => {
  it("rewrites the clones of a changed master from their own formula", async () => {
    const docId = await importWorkbook((wb) => {
      const ws = wb.addWorksheet("S");
      [1, 2, 3, 4].forEach((v, i) => (ws.getCell(i + 1, 1).value = v));
      ws.getCell("B1").value = { formula: "A1*2", shareType: "shared", ref: "B1:B4", result: 2 } as any;
      for (let r = 2; r <= 4; r++) ws.getCell(`B${r}`).value = { sharedFormula: "B1", result: r * 2 } as any;
    });
    await add(docId, [{ kind: "setCells", sheet: "S", cells: [{ r: 0, c: 1, v: 99 }] }]);
    await drafts().save(docId);
    const ws = (await openDoc(docId)).getWorksheet("S")!;
    expect(ws.getCell("B1").value).toBe(99);
    for (let r = 2; r <= 4; r++) {
      const v = ws.getCell(`B${r}`).value as any;
      expect(v.formula ?? v.sharedFormula).toBeDefined();
      expect((ws.getCell(`B${r}`) as any).formula).toBe(`A${r}*2`);
    }
  });
});

describe("2. row/column inserts and deletes move defined names", () => {
  it("shifts a name on the changed sheet and writes it", async () => {
    const docId = await importWorkbook((wb) => {
      wb.addWorksheet("明细").addRows([["名称"], ["a"], ["b"]]);
      wb.addWorksheet("其他").addRow(["x"]);
      wb.definedNames.add("明细!$A$2:$A$3", "数据");
      wb.definedNames.add("其他!$A$1", "别处");
    });
    await add(docId, [{ kind: "insertRows", sheet: "明细", at: 0, count: 2 }]);
    const m = await drafts().load(docId);
    expect(m.current.definedNames.find((d) => d.name === "数据")?.ref.replace(/'/g, "")).toBe("明细!$A$4:$A$5");
    await drafts().save(docId);
    const unquote = (l: any[]) => l.map(([k, r]) => [k, r.map((x: string) => x.replace(/'/g, ""))]);
    expect(unquote(names(await openDoc(docId))).sort()).toEqual([
      ["别处", ["其他!$A$1"]],
      ["数据", ["明细!$A$4:$A$5"]],
    ]);
  });

  it("drops a name whose whole range was deleted", async () => {
    const docId = await importWorkbook((wb) => {
      wb.addWorksheet("S").addRows([["h"], ["a"], ["b"]]);
      wb.definedNames.add("S!$A$2:$A$3", "数据");
      wb.definedNames.add("S!$A$1", "标题");
    });
    await add(docId, [{ kind: "deleteRows", sheet: "S", at: 1, count: 2 }]);
    await drafts().save(docId);
    expect(names(await openDoc(docId)).map(([k, r]) => [k, (r as string[]).map((x) => x.replace(/'/g, ""))])).toEqual([["标题", ["S!$A$1"]]]);
  });
});

describe("3. whole-column references follow sheet renames and deletes", () => {
  it("renames and breaks 明细!A:A", async () => {
    const docId = await importWorkbook((wb) => {
      wb.addWorksheet("明细").addRows([[1], [2]]);
      wb.addWorksheet("汇总").getCell("A1").value = { formula: "SUM(明细!A:A)", result: 3 } as any;
      wb.addWorksheet("其他").getCell("A1").value = { formula: "COUNTA(明细!1:2)", result: 2 } as any;
    });
    await add(docId, [{ kind: "renameSheet", sheet: "明细", name: "数据" }]);
    let m = await drafts().load(docId);
    expect(m.current.sheets.find((s) => s.name === "汇总")!.formulas[0]![0]).toBe("SUM(数据!A:A)");
    expect(m.current.sheets.find((s) => s.name === "其他")!.formulas[0]![0]).toBe("COUNTA(数据!1:2)");
    await add(docId, [{ kind: "deleteSheet", sheet: "数据" }]);
    m = await drafts().load(docId);
    expect(m.current.sheets.find((s) => s.name === "汇总")!.formulas[0]![0]).toBe("SUM(#REF!)");
    await drafts().discard(docId);
  });
});

describe("4. .xls saved as .xlsx keeps hidden sheets and names", () => {
  it("carries the hidden flag over", async () => {
    const XLSX = await import("xlsx");
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet([["税率", 0.13]]), "参数");
    XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet([["secret"]]), "隐藏");
    wb.Workbook = { Sheets: [{ Hidden: 0 }, { Hidden: 1 }] as any };
    const f = path.join(dir, "old.xls");
    (await import("node:fs")).writeFileSync(f, XLSX.write(wb, { type: "buffer", bookType: "xls" }));
    const docId = (await new DocumentStore().importFile(f)).id;
    await add(docId, [{ kind: "setCells", sheet: "参数", cells: [{ r: 0, c: 1, v: 0.09 }] }]);
    const saved = await openDoc((await drafts().commit(docId)).meta.id);
    expect(saved.getWorksheet("隐藏")!.state).toBe("hidden");
    expect(saved.getWorksheet("参数")!.state).toBe("visible");
  });

  it("writes the draft's defined names into a workbook built from scratch", async () => {
    // SheetJS can't write names into .xls: build the parsed state from an .xlsx and write it the
    // way an .xls base is written (a new workbook, nothing patched).
    const { writeDraft } = await import("../agent/lib/drafts/commit");
    const { applyOps, initialState } = await import("../agent/lib/drafts/engine");
    const { readWorkbook } = await import("../agent/lib/formats/excel/read");
    const src = path.join(dir, "names-src.xlsx");
    const wb = new ExcelJS.Workbook();
    wb.addWorksheet("参数").addRows([["税率", 0.13], ["x", 1]]);
    wb.definedNames.add("参数!$B$1", "税率");
    await wb.xlsx.writeFile(src);
    const base = initialState(await readWorkbook(src));
    const final = initialState(await readWorkbook(src));
    applyOps(final, [{ kind: "insertRows", sheet: "参数", at: 0, count: 1 }]);
    const out = path.join(dir, "names-out.xlsx");
    await writeDraft({ basePath: path.join(dir, "missing.xls"), baseExt: "xls", base, final, outPath: out, outExt: "xlsx" });
    const saved = new ExcelJS.Workbook();
    await saved.xlsx.readFile(out);
    expect(names(saved).map(([k, r]) => [k, (r as string[]).map((x) => x.replace(/'/g, ""))])).toEqual([["税率", ["参数!$B$2"]]]);
  });
});

describe("7. load never pairs a saved file with the draft it already contains", () => {
  it("waits for an in-place save in progress", async () => {
    const docId = await importWorkbook((wb) => wb.addWorksheet("S").addRows([["a"], [1]]));
    await add(docId, [{ kind: "insertRows", sheet: "S", at: 0, count: 1 }]);
    const service = drafts();
    const first = await service.load(docId);
    expect(first.current.sheets[0]!.rows.length).toBe(3);
    // Simulate save-in-place midway: the file is already overwritten, the draft not yet removed.
    const saved = path.join(dir, "saved-midway.xlsx");
    await service.render(docId, () => saved);
    let resolveHold!: () => void;
    const hold = new Promise<void>((r) => (resolveHold = r));
    let entered!: () => void;
    const inLock = new Promise<void>((r) => (entered = r));
    const saving = service.drafts.removeIfUnchanged(docId, first.draft?.version, async () => {
      await service.docs.overwrite(docId, saved);
      entered();
      await hold;
    });
    await inLock;
    const loading = service.load(docId);
    setTimeout(resolveHold, 100);
    const m = await loading;
    await saving;
    expect(m.draft).toBeNull();
    expect(m.current.sheets[0]!.rows.length).toBe(3); // not 4: the insert isn't applied twice
  });
});

describe("8. the file's data validations follow inserted and deleted rows", () => {
  it("moves validations with their cells", async () => {
    const docId = await importWorkbook((wb) => {
      const ws = wb.addWorksheet("S");
      ws.addRows([["状态"], ["待办"], ["完成"]]);
      (ws as any).dataValidations.add("A2", { type: "list", formulae: ['"待办,完成"'], allowBlank: true });
      (ws as any).dataValidations.add("A3", { type: "list", formulae: ['"待办,完成"'], allowBlank: true });
    });
    await add(docId, [{ kind: "insertRows", sheet: "S", at: 1, count: 2 }]);
    await add(docId, [{ kind: "deleteRows", sheet: "S", at: 4, count: 1 }]); // the old A3
    await drafts().save(docId);
    const model = ((await openDoc(docId)).getWorksheet("S") as any).dataValidations.model as Record<string, any>;
    const keys = Object.keys(model).filter((k) => model[k]);
    expect(keys).toEqual(["A4"]);
    expect(model.A4.type).toBe("list");
  });
});

describe("deleted rows leave no empty rows behind", () => {
  it("the saved sheet is shorter, so reading it back shows the new row count", async () => {
    const docId = await importWorkbook((wb) => {
      const ws = wb.addWorksheet("S");
      ws.addRows([["h", "v"], ["a", 1], ["b", 2], ["c", 3], ["d", 4]]);
      ws.getRow(5).height = 30;
    });
    await add(docId, [{ kind: "deleteRows", sheet: "S", at: 1, count: 2 }]);
    await drafts().save(docId);
    const s = new DocumentStore();
    const { readWorkbook } = await import("../agent/lib/formats/excel/read");
    const sheet = (await readWorkbook(s.filePath(await s.get(docId)))).sheets[0]!;
    expect(sheet.rows.map((r) => r[0])).toEqual(["h", "c", "d"]);
    const ws = (await openDoc(docId)).getWorksheet("S")!;
    expect(ws.rowCount).toBe(3);
    // The last row's height moved up with it.
    expect(ws.getRow(3).height).toBe(30);
  });

  it("deleted columns don't leave empty cells past the new last column", async () => {
    const docId = await importWorkbook((wb) => {
      wb.addWorksheet("S").addRows([["a", "b", "c", "d"], [1, 2, 3, 4]]);
    });
    await add(docId, [{ kind: "deleteCols", sheet: "S", at: 1, count: 2 }]);
    await drafts().save(docId);
    const s = new DocumentStore();
    const { readWorkbook } = await import("../agent/lib/formats/excel/read");
    const sheet = (await readWorkbook(s.filePath(await s.get(docId)))).sheets[0]!;
    expect(sheet.colCount).toBe(2);
    expect(sheet.rows).toEqual([["a", "d"], [1, 4]]);
  });
});

describe("the file's own fill and number format", () => {
  const saved = async (docId: string) => {
    if ((await drafts().drafts.read(docId))?.entries.length) await drafts().save(docId);
  };
  const styleAt = (p: { styles: [number, number, any][] }, r: number, c: number) => p.styles.find(([y, x]) => y === r && x === c)?.[2];
  const solid = (hex: string) => ({ type: "pattern", pattern: "solid", fgColor: { argb: `FF${hex}` } }) as any;

  it("is read from the file and shown in the preview, following moved rows and columns", async () => {
    const docId = await importWorkbook((wb) => {
      const ws = wb.addWorksheet("S");
      ws.addRows([["名称", "金额"], ["a", 1200], ["b", 3400]]);
      ws.getCell("A1").fill = solid("F2F2F2");
      ws.getCell("B3").fill = solid("DDEBF7");
      ws.getCell("B3").numFmt = "#,##0.00";
    });
    let p = await drafts().preview(docId, "S");
    expect(styleAt(p, 0, 0)).toEqual({ fill: "F2F2F2" });
    expect(styleAt(p, 2, 1)).toEqual({ fill: "DDEBF7", numFmt: "#,##0.00" });
    // A row and a column inserted before it: the styles move with their cells.
    await add(docId, [{ kind: "insertRows", sheet: "S", at: 1, count: 1 }, { kind: "insertCols", sheet: "S", at: 0, count: 1 }]);
    await saved(docId);
    p = await drafts().preview(docId, "S");
    expect(styleAt(p, 0, 1)).toEqual({ fill: "F2F2F2" });
    expect(styleAt(p, 3, 2)).toEqual({ fill: "DDEBF7", numFmt: "#,##0.00" });
    expect(styleAt(p, 2, 1)).toBeUndefined();
  });

  it("shows the draft's formatting over the file's, and 清除格式 hides both", async () => {
    const docId = await importWorkbook((wb) => {
      const ws = wb.addWorksheet("S");
      ws.addRows([["x", 1]]);
      ws.getCell("A1").fill = solid("F2F2F2");
      ws.getCell("B1").fill = solid("F2F2F2");
    });
    // Unsaved (no autosave): the draft's style is merged over the file's.
    const svc = new (await import("../agent/lib/drafts/service")).DraftService(new DocumentStore(), (f) => import("../agent/lib/formats/excel/read").then((m) => m.readWorkbook(f)));
    await svc.addEntry(docId, { author: "user", label: "x", ops: [{ kind: "format", sheet: "S", r0: 0, r1: 0, c0: 0, c1: 0, style: { bold: true } }, { kind: "format", sheet: "S", r0: 0, r1: 0, c0: 1, c1: 1, style: { clear: true } }] });
    const p = await svc.preview(docId, "S");
    expect(styleAt(p, 0, 0)).toEqual({ fill: "F2F2F2", bold: true });
    expect(styleAt(p, 0, 1)).toBeUndefined();
    await svc.discard(docId);
  });

  it("无填充 / 默认颜色 remove a saved fill and font color", async () => {
    const docId = await importWorkbook((wb) => {
      const ws = wb.addWorksheet("S");
      ws.addRows([["x"]]);
      ws.getCell("A1").fill = solid("FFFF00");
      ws.getCell("A1").font = { color: { argb: "FFC00000" }, bold: true };
    });
    await add(docId, [{ kind: "format", sheet: "S", r0: 0, r1: 0, c0: 0, c1: 0, style: { fill: "none", color: "auto" } }]);
    await saved(docId);
    const cell = (await openDoc(docId)).getWorksheet("S")!.getCell("A1");
    expect((cell.fill as any)?.pattern ?? "none").toBe("none");
    expect(cell.font?.color).toBeUndefined();
    expect(cell.font?.bold).toBe(true);
    expect(styleAt(await drafts().preview(docId, "S"), 0, 0)).toEqual({ bold: true });
  });

  it("alignment, bold, italic and font color still show after the edit is saved", async () => {
    const docId = await importWorkbook((wb) => wb.addWorksheet("S").addRows([["名称", "数量"], ["a", 2000], ["b", 10]]));
    await add(docId, [
      { kind: "format", sheet: "S", r0: 1, r1: 2, c0: 0, c1: 1, style: { align: "center" } },
      { kind: "format", sheet: "S", r0: 0, r1: 0, c0: 0, c1: 1, style: { bold: true, italic: true, color: "C00000" } },
    ]);
    await saved(docId);
    expect((await drafts().drafts.read(docId))?.entries.length ?? 0).toBe(0); // read back from the file
    let p = await drafts().preview(docId, "S");
    expect(styleAt(p, 1, 1)).toEqual({ align: "center" });
    expect(styleAt(p, 2, 0)).toEqual({ align: "center" });
    expect(styleAt(p, 0, 0)).toEqual({ bold: true, italic: true, color: "C00000" });
    // Clicking 居中 again (general) removes the saved alignment.
    await add(docId, [{ kind: "format", sheet: "S", r0: 1, r1: 1, c0: 1, c1: 1, style: { align: "general" } }]);
    await saved(docId);
    p = await drafts().preview(docId, "S");
    expect(styleAt(p, 1, 1)).toBeUndefined();
    expect(styleAt(p, 2, 1)).toEqual({ align: "center" });
    expect((await openDoc(docId)).getWorksheet("S")!.getCell("B2").alignment?.horizontal).toBeUndefined();
  });

  it("a range picked by hand (grow) formats empty cells past the data; otherwise only existing cells", async () => {
    const docId = await importWorkbook((wb) => wb.addWorksheet("S").addRows([["a", "b"], [1, 2]]));
    await add(docId, [{ kind: "format", sheet: "S", r0: 0, r1: 0, c0: 2, c1: 2, style: { fill: "FFF2CC" } }]);
    await saved(docId);
    expect((await drafts().preview(docId, "S")).colCount).toBe(2);
    await add(docId, [{ kind: "format", sheet: "S", r0: 0, r1: 3, c0: 2, c1: 2, style: { fill: "FFF2CC" }, grow: true }]);
    await saved(docId);
    const p = await drafts().preview(docId, "S");
    expect([p.rowCount, p.colCount]).toEqual([4, 3]);
    expect(styleAt(p, 3, 2)).toEqual({ fill: "FFF2CC" });
    expect(((await openDoc(docId)).getWorksheet("S")!.getCell("C4").fill as any).fgColor.argb).toBe("FFFFF2CC");
  });
});

describe("saved number formats, frozen panes, conditional formats and validations", () => {
  const saved = async (docId: string) => {
    if ((await drafts().drafts.read(docId))?.entries.length) await drafts().save(docId);
  };
  const sheet = async (docId: string) => (await openDoc(docId)).getWorksheet("S")! as any;
  const pink = { fill: { type: "pattern", pattern: "solid", bgColor: { argb: "FFFFC7CE" } } };

  it("常规 removes a saved number format", async () => {
    const docId = await importWorkbook((wb) => {
      const ws = wb.addWorksheet("S");
      ws.addRows([[1234.5]]);
      ws.getCell("A1").numFmt = "#,##0.00";
    });
    await add(docId, [{ kind: "format", sheet: "S", r0: 0, r1: 0, c0: 0, c1: 0, style: { numFmt: "General" } }]);
    await saved(docId);
    expect((await sheet(docId)).getCell("A1").numFmt ?? "General").toBe("General");
    expect((await drafts().preview(docId, "S")).styles).toEqual([]);
  });

  it("frozen panes show after saving, and unfreezing keeps the view's other settings", async () => {
    const docId = await importWorkbook((wb) => {
      const ws = wb.addWorksheet("S");
      ws.addRows([["h"], [1]]);
      ws.views = [{ zoomScale: 150 } as any];
    });
    await add(docId, [{ kind: "freeze", sheet: "S", rows: 1, cols: 1 }]);
    await saved(docId);
    expect((await drafts().preview(docId, "S")).freeze).toEqual({ rows: 1, cols: 1 });
    await add(docId, [{ kind: "freeze", sheet: "S", rows: 0, cols: 0 }]);
    await saved(docId);
    expect((await drafts().preview(docId, "S")).freeze).toBeNull();
    const view = (await sheet(docId)).views[0];
    expect([view.state, view.zoomScale]).toEqual(["normal", 150]);
  });

  it("conditional formats show after saving, follow inserted rows, and clearing removes them from the file", async () => {
    const docId = await importWorkbook((wb) => {
      const ws = wb.addWorksheet("S");
      ws.addRows([["n"], [5], [50]]);
      // Not one of ours (a theme color): shown nowhere, left in the file.
      ws.addConditionalFormatting({ ref: "A2:A3", rules: [{ priority: 1, type: "cellIs", operator: "lessThan", formulae: ["0"], style: { font: { color: { theme: 4 } } } } as any] });
    });
    const rule = { when: { type: "compare", op: "gt", value: 10 }, style: { fill: "FFC7CE", bold: true } };
    await add(docId, [{ kind: "addConditional", sheet: "S", r0: 1, r1: 2, c0: 0, c1: 0, rule }]);
    await saved(docId);
    let p = await drafts().preview(docId, "S");
    expect(p.conditional).toEqual([{ r0: 1, r1: 2, c0: 0, c1: 0, ...rule }]);
    // A row inserted above: the rules move with their cells, in the preview and in the file (the
    // file's own rule too).
    await add(docId, [{ kind: "insertRows", sheet: "S", at: 0, count: 1 }]);
    await saved(docId);
    p = await drafts().preview(docId, "S");
    expect(p.conditional).toEqual([{ r0: 2, r1: 3, c0: 0, c1: 0, ...rule }]);
    expect((await sheet(docId)).conditionalFormattings.map((c: any) => c.ref).sort()).toEqual(["A3:A4", "A3:A4"]);
    await add(docId, [{ kind: "clearConditional", sheet: "S", r0: 0, r1: 9, c0: 0, c1: 9 }]);
    await saved(docId);
    expect((await drafts().preview(docId, "S")).conditional).toEqual([]);
    const left = (await sheet(docId)).conditionalFormattings;
    expect(left.length).toBe(1);
    expect(left[0].rules[0].operator).toBe("lessThan");
  });

  it("data validations show after saving and clearing removes them from the file", async () => {
    const docId = await importWorkbook((wb) => wb.addWorksheet("S").addRows([["n", "k"], [5, "a"]]));
    await add(docId, [
      { kind: "addValidation", sheet: "S", r0: 1, r1: 5, c0: 0, c1: 0, rule: { type: "number", min: 0, max: 100, integer: true } },
      { kind: "addValidation", sheet: "S", r0: 1, r1: 5, c0: 1, c1: 1, rule: { type: "list", values: ["a", "b"] } },
    ]);
    await saved(docId);
    const p = await drafts().preview(docId, "S");
    expect(p.validations).toEqual([
      { r0: 1, r1: 5, c0: 0, c1: 0, rule: { type: "number", min: 0, max: 100, integer: true } },
      { r0: 1, r1: 5, c0: 1, c1: 1, rule: { type: "list", values: ["a", "b"] } },
    ]);
    await add(docId, [{ kind: "clearValidation", sheet: "S", r0: 3, r1: 5, c0: 0, c1: 1 }]);
    await saved(docId);
    expect((await drafts().preview(docId, "S")).validations.map((v: any) => [v.r0, v.r1, v.c0])).toEqual([[1, 2, 0], [1, 2, 1]]);
    expect(Object.keys((await sheet(docId)).dataValidations.model).sort()).toEqual(["A2", "A3", "B2", "B3"]); // ExcelJS lists them per cell
  });

  it("rules the draft didn't change are left exactly as they are in the file", async () => {
    const docId = await importWorkbook((wb) => {
      const ws = wb.addWorksheet("S");
      ws.addRows([["n"], [5]]);
      (ws as any).dataValidations.add("A2", { type: "list", formulae: ['"x,y"'], showErrorMessage: true, error: "自定义提示" } as any);
      ws.addConditionalFormatting({ ref: "A2", rules: [{ priority: 3, type: "cellIs", operator: "greaterThan", formulae: ["1"], style: pink } as any] });
    });
    await add(docId, [{ kind: "setCells", sheet: "S", cells: [{ r: 1, c: 0, v: 6 }] }]);
    await saved(docId);
    const ws = await sheet(docId);
    expect(ws.dataValidations.model.A2.error).toBe("自定义提示");
    expect(ws.conditionalFormattings[0].rules[0].priority).toBe(3);
    expect((await drafts().preview(docId, "S")).conditional.length).toBe(1);
  });
});

describe("edits match what Excel does", () => {
  const sheet = async (docId: string) => (await openDoc(docId)).getWorksheet("S")! as any;
  const saveAll = (docId: string) => drafts().save(docId);

  it("a formula typed in lower case is stored upper-cased and follows inserted rows", async () => {
    const { normalizeFormula } = await import("../agent/lib/drafts/engine");
    expect(normalizeFormula(`sum(a1:a3)+if(b1="a1",1,0)+_xlfn.xlookup(c1,'my sheet'!a:a,d:d)`)).toBe(
      `SUM(A1:A3)+IF(B1="a1",1,0)+_xlfn.XLOOKUP(C1,'my sheet'!A:A,D:D)`,
    );
    const docId = await importWorkbook((wb) => wb.addWorksheet("S").addRows([[1], [2], [3]]));
    await add(docId, [
      { kind: "setCells", sheet: "S", cells: [{ r: 3, c: 0, v: null, f: "sum(a1:a3)" }] },
      { kind: "insertRows", sheet: "S", at: 0, count: 1 },
    ]);
    await saveAll(docId);
    expect((await sheet(docId)).getCell("A5").formula).toBe("SUM(A2:A4)");
  });

  it("formatting, rules, notes, hidden rows and merges past the data move with inserted rows", async () => {
    const docId = await importWorkbook((wb) => {
      const ws = wb.addWorksheet("S");
      ws.addRows([["h", "x"], [1, "a"], [2, "b"]]);
      ws.getCell("A10").fill = { type: "pattern", pattern: "solid", fgColor: { argb: "FFFFFF00" } };
      ws.getCell("A10").note = "备注";
      ws.getRow(8).hidden = true;
      ws.getCell("A8").numFmt = "0.00"; // ExcelJS writes no row without cells
      ws.mergeCells("A12:B12");
      ws.mergeCells("B2:B3");
      // A list from a range: not a kind the draft edits, so the file's own copy is moved.
      (ws as any).dataValidations.add("C2:C20", { type: "list", formulae: ["$H$1:$H$3"] });
    });
    await add(docId, [{ kind: "insertRows", sheet: "S", at: 2, count: 1 }]);
    await saveAll(docId);
    const ws = await sheet(docId);
    expect(ws.getCell("A11").fill.fgColor.argb).toBe("FFFFFF00");
    expect(ws.getCell("A11").note).toBe("备注");
    expect(ws.getCell("A10").fill?.type === "pattern" && ws.getCell("A10").fill.pattern === "solid").toBe(false);
    expect([ws.getRow(9).hidden, ws.getRow(8).hidden]).toEqual([true, false]);
    // B2:B3 had a row inserted inside it: it grows, as in Excel.
    expect(Object.values(ws._merges).map((m: any) => m.range).sort()).toEqual(["A13:B13", "B2:B4"]);
    const dv = Object.keys(ws.dataValidations.model);
    expect(dv).toContain("C21");
    expect(dv).toContain("C2");
    expect(dv.length).toBe(20);
  });

  it("a sort leaves the draft's validations where the preview shows them", async () => {
    const docId = await importWorkbook((wb) => wb.addWorksheet("S").addRows([["n", "k"], [3, "a"], [1, "b"], [2, "c"]]));
    await add(docId, [{ kind: "addValidation", sheet: "S", r0: 1, r1: 1, c0: 1, c1: 1, rule: { type: "list", values: ["a", "b"] } }]);
    await saveAll(docId);
    await add(docId, [{ kind: "sortRows", sheet: "S", col: 0 }]);
    const shown = (await drafts().preview(docId, "S")).validations.map((v: any) => [v.r0, v.c0]);
    await saveAll(docId);
    expect(shown).toEqual([[1, 1]]);
    expect(Object.keys((await sheet(docId)).dataValidations.model)).toEqual(["B2"]);
  });

  it("each conditional format gets its own priority, after the file's own", async () => {
    const docId = await importWorkbook((wb) => {
      const ws = wb.addWorksheet("S");
      ws.addRows([["n"], [5]]);
      ws.addConditionalFormatting({ ref: "A2", rules: [{ priority: 4, type: "cellIs", operator: "lessThan", formulae: ["0"], style: { font: { color: { theme: 4 } } } } as any] });
    });
    const rule = (v: number) => ({ when: { type: "compare", op: "gt", value: v }, style: { bold: true } });
    await add(docId, [
      { kind: "addConditional", sheet: "S", r0: 1, r1: 1, c0: 0, c1: 0, rule: rule(1) },
      { kind: "addConditional", sheet: "S", r0: 1, r1: 1, c0: 0, c1: 0, rule: rule(2) },
    ]);
    await saveAll(docId);
    const priorities = (await sheet(docId)).conditionalFormattings.flatMap((c: any) => c.rules.map((r: any) => r.priority));
    expect(priorities.sort()).toEqual([4, 5, 6]);
  });
});

describe("column widths", () => {
  const saved = async (docId: string) => {
    if ((await drafts().drafts.read(docId))?.entries.length) await drafts().save(docId);
  };
  const widths = async (docId: string) => {
    const ws = (await openDoc(docId)).getWorksheet("S")!;
    return [1, 2, 3, 4, 5].map((c) => ws.getColumn(c).width);
  };

  it("shows the file's widths, saves a width set in the draft, and widths follow inserted and deleted columns", async () => {
    const docId = await importWorkbook((wb) => {
      const ws = wb.addWorksheet("S");
      ws.addRows([["a", "b", "c"]]);
      ws.getColumn(1).width = 20;
      ws.getColumn(3).width = 30;
    });
    expect((await drafts().preview(docId, "S")).colWidths).toEqual([20, null, 30]);

    await add(docId, [{ kind: "colWidth", sheet: "S", c0: 1, c1: 1, width: 12.5 }]);
    expect((await drafts().preview(docId, "S")).colWidths).toEqual([20, 12.5, 30]);
    await saved(docId);
    expect(await widths(docId)).toEqual([20, 12.5, 30, undefined, undefined]);
    expect((await drafts().preview(docId, "S")).colWidths).toEqual([20, 12.5, 30]);

    // An inserted column takes the width on its left (as the file does); a deleted one takes its width along.
    await add(docId, [{ kind: "insertCols", sheet: "S", at: 1, count: 1 }]);
    expect((await drafts().preview(docId, "S")).colWidths).toEqual([20, 20, 12.5, 30]);
    await add(docId, [{ kind: "deleteCols", sheet: "S", at: 0, count: 1 }]);
    await add(docId, [{ kind: "colWidth", sheet: "S", c0: 2, c1: 2, width: 8 }]);
    expect((await drafts().preview(docId, "S")).colWidths).toEqual([20, 12.5, 8]);
    await saved(docId);
    expect((await widths(docId)).slice(0, 3)).toEqual([20, 12.5, 8]);
    expect((await drafts().preview(docId, "S")).colWidths).toEqual([20, 12.5, 8]);
  });
});

describe("merged cells", () => {
  const saved = async (docId: string) => {
    if ((await drafts().drafts.read(docId))?.entries.length) await drafts().save(docId);
  };
  const fileMerges = async (docId: string) =>
    Object.values(((await openDoc(docId)).getWorksheet("S") as any)._merges as Record<string, { range: string }>)
      .map((m) => m.range)
      .sort();

  it("merges keep only the top-left value, follow inserted rows, and unmerging removes the file's merge", async () => {
    const docId = await importWorkbook((wb) => {
      const ws = wb.addWorksheet("S");
      ws.addRows([["标题", "x", null], ["a", "b", "c"], ["d", "e", "f"]]);
      ws.mergeCells("A3:B3");
    });
    expect((await drafts().preview(docId, "S")).merges).toEqual(["A3:B3"]);

    await add(docId, [{ kind: "merge", sheet: "S", r0: 0, r1: 0, c0: 0, c1: 2 }]);
    const p = await drafts().preview(docId, "S");
    expect(p.merges.sort()).toEqual(["A1:C1", "A3:B3"]);
    expect(p.rows[0]).toEqual(["标题", null, null]);
    await add(docId, [{ kind: "insertRows", sheet: "S", at: 1, count: 1 }]);
    await saved(docId);
    expect(await fileMerges(docId)).toEqual(["A1:C1", "A4:B4"]);
    expect((await drafts().preview(docId, "S")).merges.sort()).toEqual(["A1:C1", "A4:B4"]);

    // Unmerging the file's own merge (any cell of it), and merging over an existing merge replaces it.
    await add(docId, [{ kind: "unmerge", sheet: "S", r0: 3, r1: 3, c0: 1, c1: 1 }]);
    await add(docId, [{ kind: "merge", sheet: "S", r0: 0, r1: 1, c0: 0, c1: 0 }]);
    await saved(docId);
    expect(await fileMerges(docId)).toEqual(["A1:A2"]);
    await expect(add(docId, [{ kind: "merge", sheet: "S", r0: 2, r1: 2, c0: 1, c1: 1 }])).rejects.toThrow(/至少需要两个单元格/);
  });
});

describe("font size, font name and underline", () => {
  const saved = async (docId: string) => {
    if ((await drafts().drafts.read(docId))?.entries.length) await drafts().save(docId);
  };
  const styleAt = async (docId: string, r: number, c: number) =>
    (await drafts().preview(docId, "S")).styles.find(([sr, sc]) => sr === r && sc === c)?.[2];

  it("shows the file's, saves the draft's, and setting them back removes them", async () => {
    const docId = await importWorkbook((wb) => {
      const ws = wb.addWorksheet("S");
      ws.addRows([["a", "b"]]);
      ws.getCell("A1").font = { size: 16, name: "宋体", underline: true };
    });
    expect(await styleAt(docId, 0, 0)).toMatchObject({ fontSize: 16, fontName: "宋体", underline: true });
    expect(await styleAt(docId, 0, 1)).toBeUndefined();

    await add(docId, [{ kind: "format", sheet: "S", r0: 0, r1: 0, c0: 1, c1: 1, style: { fontSize: 20, fontName: "黑体", underline: true } }]);
    await add(docId, [{ kind: "format", sheet: "S", r0: 0, r1: 0, c0: 0, c1: 0, style: { underline: false } }]);
    await saved(docId);
    const ws = (await openDoc(docId)).getWorksheet("S")!;
    expect(ws.getCell("B1").font).toMatchObject({ size: 20, name: "黑体", underline: true });
    expect(ws.getCell("A1").font.underline).toBeFalsy();
    expect(ws.getCell("A1").font).toMatchObject({ size: 16, name: "宋体" });
    expect(await styleAt(docId, 0, 1)).toMatchObject({ fontSize: 20, fontName: "黑体", underline: true });
    expect((await styleAt(docId, 0, 0))?.underline).toBeUndefined();
  });
});

describe("wrap, vertical alignment and row heights", () => {
  const styleAt = async (docId: string, r: number, c: number) =>
    (await drafts().preview(docId, "S")).styles.find(([sr, sc]) => sr === r && sc === c)?.[2];

  it("shows the file's, saves the draft's; row heights follow inserted rows", async () => {
    const docId = await importWorkbook((wb) => {
      const ws = wb.addWorksheet("S");
      ws.addRows([["a", "b"], ["c", "d"]]);
      ws.getCell("A1").alignment = { wrapText: true, vertical: "middle" };
      ws.getRow(2).height = 40;
    });
    expect(await styleAt(docId, 0, 0)).toMatchObject({ wrap: true, valign: "middle" });
    expect((await drafts().preview(docId, "S")).rowHeights).toEqual([[1, 40]]);

    await add(docId, [{ kind: "format", sheet: "S", r0: 0, r1: 0, c0: 1, c1: 1, style: { wrap: true, valign: "top" } }]);
    await add(docId, [{ kind: "format", sheet: "S", r0: 0, r1: 0, c0: 0, c1: 0, style: { wrap: false } }]);
    await add(docId, [{ kind: "insertRows", sheet: "S", at: 0, count: 1 }]);
    expect((await drafts().preview(docId, "S")).rowHeights).toEqual([[2, 40]]);
    await drafts().save(docId);
    const ws = (await openDoc(docId)).getWorksheet("S")!;
    expect(ws.getCell("B2").alignment).toMatchObject({ wrapText: true, vertical: "top" });
    expect(ws.getCell("A2").alignment?.wrapText).toBeFalsy();
    expect(ws.getCell("A2").alignment?.vertical).toBe("middle");
    expect(ws.getRow(3).height).toBe(40);
    expect((await drafts().preview(docId, "S")).rowHeights).toEqual([[2, 40]]);
  });
});

describe("borders", () => {
  const styleAt = async (docId: string, r: number, c: number) =>
    (await drafts().preview(docId, "S")).styles.find(([sr, sc]) => sr === r && sc === c)?.[2];

  it("shows the file's borders, adds sides, and none removes a side from the file", async () => {
    const docId = await importWorkbook((wb) => {
      const ws = wb.addWorksheet("S");
      ws.addRows([["a", "b"], ["c", "d"]]);
      ws.getCell("A1").border = { top: { style: "thin", color: { argb: "FFFF0000" } }, bottom: { style: "medium" } };
    });
    expect((await styleAt(docId, 0, 0))?.border).toEqual({ top: { style: "thin", color: "FF0000" }, bottom: { style: "medium" } });

    // Sides add up across ops; the file's sides stay unless named.
    await add(docId, [{ kind: "format", sheet: "S", r0: 0, r1: 0, c0: 0, c1: 0, style: { border: { left: { style: "thin" } } } }]);
    await add(docId, [{ kind: "format", sheet: "S", r0: 0, r1: 0, c0: 0, c1: 0, style: { border: { bottom: "none", right: { style: "dashed" } } } }]);
    expect((await styleAt(docId, 0, 0))?.border).toMatchObject({ top: { style: "thin" }, left: { style: "thin" }, right: { style: "dashed" }, bottom: "none" });
    await drafts().save(docId);
    const b = (await openDoc(docId)).getWorksheet("S")!.getCell("A1").border;
    expect(b.top).toMatchObject({ style: "thin", color: { argb: "FFFF0000" } });
    expect(b.left).toMatchObject({ style: "thin" });
    expect(b.right).toMatchObject({ style: "dashed" });
    expect(b.bottom?.style).toBeUndefined();
    expect((await styleAt(docId, 0, 0))?.border).toEqual({ top: { style: "thin", color: "FF0000" }, left: { style: "thin" }, right: { style: "dashed" } });
  });
});

describe("hidden rows and columns", () => {
  it("shows the file's, hides and shows again, follow inserts and sorting, and are saved", async () => {
    const docId = await importWorkbook((wb) => {
      const ws = wb.addWorksheet("S");
      ws.addRows([["名", "分"], ["a", 3], ["b", 1], ["c", 2]]);
      ws.getRow(3).hidden = true; // b
      ws.getColumn(3).hidden = true;
    });
    const p0 = await drafts().preview(docId, "S");
    expect([p0.hiddenRows, p0.hiddenCols]).toEqual([[2], [2]]);

    await add(docId, [{ kind: "hideRows", sheet: "S", at: 3, count: 1, hidden: true }]); // c
    await add(docId, [{ kind: "hideCols", sheet: "S", at: 2, count: 1, hidden: false }]);
    await add(docId, [{ kind: "hideCols", sheet: "S", at: 0, count: 1, hidden: true }]);
    // Sorted by 分 ascending: b(1), c(2), a(3) — the hidden ones go with their rows.
    await add(docId, [{ kind: "sortRows", sheet: "S", col: 1, desc: false }]);
    await add(docId, [{ kind: "insertRows", sheet: "S", at: 1, count: 1 }]);
    const p1 = await drafts().preview(docId, "S");
    expect([p1.hiddenRows, p1.hiddenCols]).toEqual([[2, 3], [0]]);

    await drafts().save(docId);
    const ws = (await openDoc(docId)).getWorksheet("S")!;
    expect([1, 2, 3, 4, 5].map((r) => Boolean(ws.getRow(r).hidden))).toEqual([false, false, true, true, false]);
    expect([1, 2, 3].map((c) => Boolean(ws.getColumn(c).hidden))).toEqual([true, false, false]);
    const p2 = await drafts().preview(docId, "S");
    expect([p2.hiddenRows, p2.hiddenCols]).toEqual([[2, 3], [0]]);
  });
});

describe("find and replace", () => {
  it("finds values row by row and replaces one cell or all, leaving formulas alone", async () => {
    const docId = await importWorkbook((wb) => {
      const ws = wb.addWorksheet("S");
      ws.addRows([["北京", "北京路"], ["上海", 1]]);
      ws.getCell("C1").value = { formula: 'A1&""', result: "北京" } as any;
    });
    const found = await drafts().find(docId, "S", "北京");
    expect(found.hits).toEqual([[0, 0], [0, 1], [0, 2]]);
    expect(found.total).toBe(3);

    await add(docId, [{ kind: "replace", sheet: "S", find: "北京", with: "南京", cells: [{ r: 0, c: 1 }] }]);
    expect((await drafts().rows(docId, "S", 0, 1)).rows[0]!.slice(0, 2)).toEqual(["北京", "南京路"]);
    await add(docId, [{ kind: "replace", sheet: "S", find: "北京", with: "天津" }]);
    const rows = (await drafts().rows(docId, "S", 0, 2)).rows;
    // The formula is left as it is; its result follows A1.
    expect(rows[0]).toEqual(["天津", "南京路", "天津"]);
    expect((await drafts().rows(docId, "S", 0, 1)).formulas).toEqual([[0, 2, 'A1&""']]);
    expect((await drafts().find(docId, "S", "北京")).total).toBe(0);
  });
});

describe("AutoFilter", () => {
  const p = () => drafts().preview;
  it("filters by column values, keeps criteria in the file, and clearing shows the rows again", async () => {
    const docId = await importWorkbook((wb) => {
      const ws = wb.addWorksheet("S");
      ws.addRows([["销售报表"], ["地区", "数量"], ["北京", 1], ["上海", 2], ["北京", 3], [null, 4]]);
    });
    const vals = await drafts().filterValues(docId, "S", 0);
    // Pinyin order (北京 bei, 上海 shang), blank last.
    expect(vals.values).toEqual([{ text: "北京", count: 2 }, { text: "上海", count: 1 }, { text: "", count: 1 }]);
    expect(vals.header).toBe("地区");

    await add(docId, [{ kind: "filter", sheet: "S", col: 0, values: ["北京", ""] }]);
    let pv = await p().call(drafts(), docId, "S");
    expect(pv.filter).toEqual({ r0: 1, r1: 5, c0: 0, c1: 1, criteria: { 0: ["北京", ""] } });
    expect(pv.hiddenRows).toEqual([3]);
    await add(docId, [{ kind: "filter", sheet: "S", col: 1, values: ["1", "4"] }]);
    expect((await p().call(drafts(), docId, "S")).hiddenRows).toEqual([3, 4]);

    await drafts().save(docId);
    const ws = (await openDoc(docId)).getWorksheet("S")! as any;
    expect(ws.autoFilter).toBe("A2:B6");
    expect([3, 4, 5, 6].map((r) => Boolean(ws.getRow(r).hidden))).toEqual([false, true, true, false]);
    pv = await p().call(drafts(), docId, "S");
    expect(pv.filter?.criteria).toEqual({ 0: ["北京", ""], 1: ["1", "4"] });
    expect(pv.hiddenRows).toEqual([3, 4]);

    // A row inserted above moves the filter; removing one criterion re-applies the other.
    await add(docId, [{ kind: "insertRows", sheet: "S", at: 0, count: 1 }]);
    await add(docId, [{ kind: "filter", sheet: "S", col: 1, values: null }]);
    pv = await p().call(drafts(), docId, "S");
    expect(pv.filter).toMatchObject({ r0: 2, r1: 6, criteria: { 0: ["北京", ""] } });
    expect(pv.hiddenRows).toEqual([4]);

    await add(docId, [{ kind: "clearFilter", sheet: "S" }]);
    await drafts().save(docId);
    expect(((await openDoc(docId)).getWorksheet("S") as any).autoFilter).toBeFalsy();
    pv = await p().call(drafts(), docId, "S");
    expect([pv.filter, pv.hiddenRows]).toEqual([null, []]);
  });
});

describe("CSV with formatting", () => {
  it("stays a CSV for value edits and becomes an .xlsx (keeping the formatting) once formatted", async () => {
    const csv = path.join(dir, "data.csv");
    (await import("node:fs")).writeFileSync(csv, "名称,数量\n苹果,3\n");
    const s = new DocumentStore();
    const docId = (await s.importFile(csv)).id;

    await add(docId, [{ kind: "setCells", sheet: (await drafts().preview(docId)).sheet, cells: [{ r: 1, c: 1, v: 5 }] }]);
    expect((await drafts().save(docId))?.warnings ?? []).toEqual([]);
    expect((await s.get(docId)).ext).toBe("csv");

    const sheet = (await drafts().preview(docId)).sheet;
    await add(docId, [{ kind: "format", sheet, r0: 0, r1: 0, c0: 0, c1: 1, style: { bold: true, fill: "FFFF00" } }]);
    const out = await drafts().save(docId);
    expect(out?.warnings).toContain("CSV 不能保存格式，已转为 .xlsx 工作簿");
    const meta = await s.get(docId);
    expect(meta.ext).toBe("xlsx");
    const wb = await openDoc(docId);
    const ws = wb.worksheets[0]!;
    expect(ws.getCell("B2").value).toBe(5);
    expect(ws.getCell("A1").font?.bold).toBe(true);
    expect((ws.getCell("A1").fill as any)?.fgColor?.argb).toBe("FFFFFF00");
  });
});
