import { readFile, writeFile } from "node:fs/promises";
import path from "node:path";
import { beforeAll, describe, expect, it, vi } from "vitest";
import { DocumentStore, derivedName } from "../agent/lib/document-store";
import { colIndex, colLetter, parseRange } from "../agent/lib/formats/excel/a1";
import { compileExpr, toNumber } from "../agent/lib/formats/excel/expr";
import { findSheet, readWorkbook } from "../agent/lib/formats/excel/read";
import { applyTransforms, profileTable, queryTable, tableFromGrid } from "../agent/lib/formats/excel/table";
import { writeNewWorkbook, writeReplacingSheet } from "../agent/lib/formats/excel/write";
import { makeSalesXlsx, tmpDir } from "./helpers";

let dir: string;
let sales: string;

beforeAll(async () => {
  dir = await tmpDir();
  sales = path.join(dir, "sales.xlsx");
  await makeSalesXlsx(sales);
});

describe("a1", () => {
  it("converts letters", () => {
    expect(colLetter(0)).toBe("A");
    expect(colLetter(25)).toBe("Z");
    expect(colLetter(26)).toBe("AA");
    expect(colIndex("AB")).toBe(27);
    expect(parseRange("B2:C5", 100, 10)).toEqual({ r0: 1, c0: 1, r1: 4, c1: 2 });
    expect(parseRange("A:C", 50, 10)).toEqual({ r0: 0, c0: 0, r1: 49, c1: 2 });
  });
});

describe("expr", () => {
  it("evaluates and emits formulas", () => {
    const e = compileExpr("[销量] * [单价] - 10");
    expect(e.columns).toEqual(["销量", "单价"]);
    expect(e.evaluate((c) => ({ 销量: "1,000", 单价: 2 })[c])).toBe(1990);
    expect(e.evaluate(() => null)).toBe(-10); // blanks count as 0, like Excel
    expect(e.toFormula((c) => (c === "销量" ? "D" : "E"))).toBe("(D{row}*E{row})-10");
    expect(() => compileExpr("[a] + ")).toThrow();
    expect(toNumber("45%")).toBeCloseTo(0.45);
    expect(toNumber("¥1,234.5")).toBe(1234.5);
    expect(toNumber("abc")).toBeNull();
  });
});

describe("read", () => {
  it("reads sheets, dates, merges, formulas", async () => {
    const wb = await readWorkbook(sales);
    expect(wb.sheets.map((s) => s.name)).toEqual(["销售", "说明"]);
    const s = findSheet(wb, "销售");
    expect(s.merges).toEqual(["A1:F1"]);
    expect(s.formulaCount).toBe(5);
    expect(s.rows[2]![0]).toBe("2026-01-05");
    expect(() => findSheet(wb, "不存在")).toThrow(/可用的工作表/);
  });

  it("detects the header below a title row and profiles columns", async () => {
    const t = tableFromGrid(findSheet(await readWorkbook(sales)));
    expect(t.headerRow).toBe(1);
    expect(t.columns).toEqual(["日期", "区域", "产品", "销量", "单价", "金额"]);
    expect(t.rows).toHaveLength(5);
    const p = profileTable(t);
    expect(p[0]!.type).toBe("date");
    expect(p[4]!.type).toBe("number");
    expect(p[3]!.nullCount).toBe(1);
  });

  it("decodes GBK csv", async () => {
    // GBK bytes for "区域,销量\n华东,3"
    const gbk = Buffer.from([0xc7, 0xf8, 0xd3, 0xf2, 0x2c, 0xcf, 0xfa, 0xc1, 0xbf, 0x0a, 0xbb, 0xaa, 0xb6, 0xab, 0x2c, 0x33]);
    const f = path.join(dir, "gbk.csv");
    await writeFile(f, gbk);
    const t = tableFromGrid(findSheet(await readWorkbook(f)));
    expect(t.columns).toEqual(["区域", "销量"]);
    expect(t.rows[0]).toEqual(["华东", 3]);
  });

  it("keeps csv text that would not survive a round trip as a number", async () => {
    const f = path.join(dir, "ids.csv");
    await writeFile(f, "身份证,编号,占比,日期,数量,单价,标记\n110101199003077777,00123,45%,2024/3/5,12,1.50,TRUE\n");
    const row = findSheet(await readWorkbook(f)).rows[1];
    expect(row).toEqual(["110101199003077777", "00123", "45%", "2024/3/5", 12, 1.5, "TRUE"]);
  });
});

describe("query", () => {
  it("filters, groups, aggregates, sorts", async () => {
    const t = tableFromGrid(findSheet(await readWorkbook(sales)));
    const r = queryTable(t, {
      groupBy: ["区域"],
      aggregates: [{ fn: "sum", column: "销量" }, { fn: "count" }],
      sort: [{ column: "sum(销量)", dir: "desc" }],
    });
    expect(r.columns).toEqual(["区域", "sum(销量)", "count"]);
    expect(r.rows[0]).toEqual([" 华北 ", 1200, 1]);
    const f = queryTable(t, { filters: [{ column: "产品", op: "eq", value: "B 型" }], select: ["日期", "销量"] });
    expect(f.rows).toEqual([
      ["2026-01-06", 5],
      ["2026-01-06", 5],
    ]);
    expect(() => queryTable(t, { filters: [{ column: "不存在", op: "isNull" }] })).toThrow(/可用的列/);
  });
});

describe("transform + write", () => {
  it("cleans data and preserves the other sheets", async () => {
    const t = tableFromGrid(findSheet(await readWorkbook(sales)));
    const { table, log } = applyTransforms(t, [
      { op: "trim" },
      { op: "dedupe", keep: "first" },
      { op: "cast", column: "销量", to: "number" },
      { op: "fillNull", column: "销量", method: "zero" },
      { op: "addColumn", name: "核算金额", expr: "[销量] * [单价]", asFormula: true },
      { op: "rename", from: "销量", to: "数量" },
      { op: "sort", by: [{ column: "核算金额", dir: "desc" }] },
    ]);
    expect(log[1]).toMatch(/删除 1 行/);
    expect(table.rows).toHaveLength(4);
    expect(table.rows[0]).toEqual(["2026-02-01", "华北", "A 型", 1200, 20, null, 24000]);

    const out = path.join(dir, "cleaned.xlsx");
    await writeReplacingSheet(sales, out, "销售", table);
    const wb = await readWorkbook(out);
    expect(wb.sheets.map((s) => s.name)).toEqual(["销售", "说明"]);
    const back = tableFromGrid(findSheet(wb, "销售"));
    expect(back.columns).toEqual(["日期", "区域", "产品", "数量", "单价", "金额", "核算金额"]);
    expect(back.rows[0]![0]).toBe("2026-02-01"); // date survived as a real date
    expect(back.rows[0]![6]).toBe(24000); // formula cached result
    expect(findSheet(wb, "销售").formulaCount).toBe(4); // formulas for 核算金额 (金额 had no cached results → values)

    const ExcelJS = (await import("exceljs")).default;
    const x = new ExcelJS.Workbook();
    await x.xlsx.readFile(out);
    expect(x.getWorksheet("销售")!.getCell("G2").formula).toBe("D2*E2");
    expect(x.getWorksheet("说明")!.getCell("A1").font?.bold).toBe(true); // untouched sheet keeps styles
  });

  it("writes new workbooks", async () => {
    const out = path.join(dir, "new.xlsx");
    await writeNewWorkbook(out, [{ name: "a/b?", table: { columns: ["x"], rows: [[1], [2]] } }]);
    const wb = await readWorkbook(out);
    expect(wb.sheets[0]!.name).toBe("a_b_");
    expect(wb.sheets[0]!.rows).toEqual([["x"], [1], [2]]);
  });
});

describe("document store", () => {
  it("imports, derives, lists, rejects bad ids", async () => {
    const store = new DocumentStore(path.join(dir, "ws"));
    const a = await store.importFile(sales);
    expect(a.format).toBe("excel");
    const b = await store.create({
      name: derivedName(a.name, "清洗"),
      ext: "xlsx",
      parentIds: [a.id],
      tool: "test",
      summary: "copy",
      write: async (p) => writeFile(p, await readFile(store.filePath(a))),
    });
    expect(b.name).toBe("sales（清洗）.xlsx");
    expect(b.rootId).toBe(a.id);
    expect((await store.list()).map((d) => d.id)).toEqual([a.id, b.id]);
    await expect(store.get("../../etc")).rejects.toThrow(/无效/);
    await expect(store.importFile(path.join(dir, "x.pdf"))).rejects.toThrow(/不支持/);
  });
});

describe("parsed-grid cache", () => {
  it("persists slow parses next to the file and reuses them in a fresh process", async () => {
    const { mkdtemp } = await import("node:fs/promises");
    const os = await import("node:os");
    const p = await import("node:path");
    const fs = await import("node:fs");
    const d = await mkdtemp(p.join(os.tmpdir(), "grid-"));
    const f = p.join(d, "file.csv");
    const lines = ["a,b"];
    for (let i = 0; i < 300_000; i++) lines.push(`${i},x${i}`);
    fs.writeFileSync(f, lines.join("\n"));
    const first = await readWorkbook(f, { persist: true, persistMinMs: 0 });
    const cachePath = p.join(d, ".file.csv.grid");
    for (let i = 0; i < 50 && !fs.existsSync(cachePath); i++) await new Promise((r) => setTimeout(r, 50));
    expect(fs.existsSync(cachePath)).toBe(true);
    // Simulate another process: a fresh module instance has an empty memory cache.
    vi.resetModules();
    const fresh = await import("../agent/lib/formats/excel/read");
    const t0 = performance.now();
    const again = await fresh.readWorkbook(f, { persist: true });
    expect(performance.now() - t0).toBeLessThan(1000);
    expect(again.sheets[0]!.rows[123_456]).toEqual(first.sheets[0]!.rows[123_456]);
    expect(again.sheets[0]!.rowCount).toBe(300_001);
    // A changed file is parsed again, not served from the stale cache.
    fs.appendFileSync(f, "\nend,y");
    vi.resetModules();
    const changed = await (await import("../agent/lib/formats/excel/read")).readWorkbook(f, { persist: true });
    expect(changed.sheets[0]!.rowCount).toBe(300_002);
  }, 60_000);
});
