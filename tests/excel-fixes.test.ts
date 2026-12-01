// Regression tests for the Excel draft pipeline fixes (shared formulas, defined names, .xls
// conversion, accept/reject safety, consistent loads, data validations after row changes).
import path from "node:path";
import { describe, expect, it } from "vitest";
import { tmpDir } from "./helpers";

const dir = await tmpDir();
process.env.DOC_STUDIO_WORKSPACE = path.join(dir, "ws");

const ExcelJS = (await import("exceljs")).default;
const { DocumentStore } = await import("../agent/lib/document-store");
const { drafts } = await import("../agent/lib/excel-context");

/** Drafts saved before agent edits applied directly can still hold changes awaiting review: mark the last `n` entries so. */
async function markPending(docId: string, n = 1) {
  await drafts().drafts.update(docId, (d) => {
    for (const e of d.entries.slice(-n)) e.status = "pending";
  });
}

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

describe("5. accept only what the user saw", () => {
  it("refuses when the pending set changed, accepts when it matches", async () => {
    const docId = await importWorkbook((wb) => wb.addWorksheet("S").addRows([["a"], [1]]));
    const e1 = await add(docId, [{ kind: "sortRows", sheet: "S", col: 0, desc: true }], "agent");
    const e2 = await add(docId, [{ kind: "setCells", sheet: "S", cells: [{ r: 0, c: 0, v: "b" }] }], "agent");
    await markPending(docId, 2);
    await expect(drafts().accept(docId, [e1.entry.id])).rejects.toThrow("AI 又提出了新的修改，请先查看后再接受");
    expect((await drafts().load(docId)).pending).toHaveLength(2);
    await drafts().accept(docId, [e2.entry.id, e1.entry.id]);
    expect((await drafts().load(docId)).pending).toHaveLength(0);
    await drafts().discard(docId);
  });

  it("still accepts everything without `expected`", async () => {
    const docId = await importWorkbook((wb) => wb.addWorksheet("S").addRows([["a"], [1]]));
    await add(docId, [{ kind: "sortRows", sheet: "S", col: 0 }], "agent");
    await markPending(docId);
    await drafts().accept(docId);
    expect((await drafts().load(docId)).pending).toHaveLength(0);
    await drafts().discard(docId);
  });
});

describe("6. rejecting a structural change drops later positional changes on that sheet", () => {
  it("drops them and reports them", async () => {
    const docId = await importWorkbook((wb) => {
      wb.addWorksheet("S").addRows([["a"], [1], [2]]);
      wb.addWorksheet("T").addRows([["t"]]);
    });
    const ins = await add(docId, [{ kind: "insertRows", sheet: "S", at: 1, count: 1 }], "agent", "插入行");
    await markPending(docId); // later agent changes queue behind it
    await add(docId, [{ kind: "setCells", sheet: "S", cells: [{ r: 1, c: 0, v: "新" }] }], "agent", "填新行");
    await add(docId, [{ kind: "setCells", sheet: "T", cells: [{ r: 0, c: 0, v: "x" }] }], "agent", "改 T");
    const { dropped } = await drafts().reject(docId, ins.entry.id);
    expect(dropped).toEqual(["填新行"]);
    const m = await drafts().load(docId);
    expect(m.pending.map((e) => e.label)).toEqual(["改 T"]);
    expect(m.current.sheets[0]!.rows.map((r) => r[0])).toEqual(["a", 1, 2]);
    await drafts().discard(docId);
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
