import { writeFile } from "node:fs/promises";
import path from "node:path";
import { describe, expect, it } from "vitest";
import { tmpDir } from "./helpers";

const dir = await tmpDir();
process.env.DOC_STUDIO_WORKSPACE = path.join(dir, "ws");

const { openDocx, parseDocx } = await import("../agent/lib/formats/word/read");
const { writeDocx } = await import("../agent/lib/formats/word/write");
const { emptyDocx } = await import("../agent/lib/formats/word/template");
const { paraText } = await import("../agent/lib/formats/word/model");
const { applyWordOps } = await import("../agent/lib/drafts/word-engine");
const JSZip = (await import("jszip")).default;
type TableBlock = import("../agent/lib/formats/word/model").TableBlock;
type WordOp = import("../agent/lib/drafts/word-ops").WordOp;

const tc = (t: string, tcPr = "") => `<w:tc><w:tcPr><w:tcW w:w="3000" w:type="dxa"/>${tcPr}</w:tcPr><w:p><w:r><w:rPr><w:b/></w:rPr><w:t>${t}</w:t></w:r></w:p></w:tc>`;
const tbl = (rows: string[][], cols = 3) =>
  `<w:tbl><w:tblPr><w:tblW w:w="9000" w:type="dxa"/></w:tblPr><w:tblGrid>${'<w:gridCol w:w="3000"/>'.repeat(cols)}</w:tblGrid>${rows
    .map((r) => `<w:tr>${r.join("")}</w:tr>`)
    .join("")}</w:tbl><w:p/>`;

let n = 0;
async function save(bodyXml: string, ops: WordOp[]) {
  const file = path.join(dir, `cols${n++}.docx`);
  await writeFile(file, await emptyDocx({ bodyXml }));
  const doc = await parseDocx(await openDocx(file));
  const state = [...doc.blocks];
  applyWordOps(state, ops);
  const buf = await writeDocx({ base: file, initial: doc, final: state });
  const xml = await (await JSZip.loadAsync(buf)).file("word/document.xml")!.async("string");
  const out = (await parseDocx(await openDocx(buf))).blocks[0] as TableBlock;
  return { state: state[0] as TableBlock, out, xml };
}
const texts = (t: TableBlock) => t.rows.map((r) => r.cells.map((c) => c.paras.map((p) => paraText(p)).join("¶")));
const gridCols = (xml: string) => [...xml.matchAll(/<w:gridCol w:w="(\d+)"\/>/g)].map((m) => Number(m[1]));

describe("word table columns", () => {
  const plain = tbl([
    [tc("a"), tc("b"), tc("c")],
    [tc("1"), tc("2"), tc("3")],
  ]);

  it("inserts a column, keeping the table's width", async () => {
    const { out, xml } = await save(plain, [{ kind: "addCols", id: "b0", at: 1, count: 1, prefix: "x_" }]);
    expect(texts(out)).toEqual([
      ["a", "", "b", "c"],
      ["1", "", "2", "3"],
    ]);
    expect(gridCols(xml)).toEqual([2250, 2250, 2250, 2250]);
    expect(xml.match(/<w:tcW w:w="2250" w:type="dxa"\/>/g)).toHaveLength(8);
  });

  it("appends columns at the end", async () => {
    const { out, xml } = await save(plain, [{ kind: "addCols", id: "b0", at: 3, count: 2, prefix: "x_" }]);
    expect(texts(out)[1]).toEqual(["1", "2", "3", "", ""]);
    expect(gridCols(xml)).toHaveLength(5);
  });

  it("deletes columns", async () => {
    const { out, xml } = await save(plain, [{ kind: "deleteCols", id: "b0", cols: [0, 2] }]);
    expect(texts(out)).toEqual([["b"], ["2"]]);
    expect(gridCols(xml)).toEqual([9000]);
  });

  it("a merged cell grows and shrinks with the columns it spans", async () => {
    const merged = tbl([
      [tc("合并", '<w:gridSpan w:val="2"/>'), tc("c")],
      [tc("1"), tc("2"), tc("3")],
    ]);
    const add = await save(merged, [{ kind: "addCols", id: "b0", at: 1, count: 1, prefix: "x_" }]);
    expect(add.out.rows[0]!.cells.map((c) => c.span ?? 1)).toEqual([3, 1]);
    expect(texts(add.out)[1]).toEqual(["1", "", "2", "3"]);
    const del = await save(merged, [{ kind: "deleteCols", id: "b0", cols: [1] }]);
    expect(texts(del.out)).toEqual([
      ["合并", "c"],
      ["1", "3"],
    ]);
    expect(del.out.rows[0]!.cells[0]!.span).toBeUndefined();
    expect(del.xml).not.toContain("gridSpan");
  });

  it("refuses to delete every column", () => {
    const t: TableBlock = { type: "table", id: "b0", rows: [{ cells: [{ paras: [] }, { paras: [] }] }] };
    expect(() => applyWordOps([t], [{ kind: "deleteCols", id: "b0", cols: [0, 1] }])).toThrow(/所有列/);
  });

  it("rows added after a column insert have the new number of cells", async () => {
    const { out } = await save(plain, [
      { kind: "addCols", id: "b0", at: 0, count: 1, prefix: "x_" },
      { kind: "addRows", id: "b0", at: 2, rows: [["", "", "", ""]], prefix: "r_" },
    ]);
    expect(out.rows.map((r) => r.cells.length)).toEqual([4, 4, 4]);
  });
});
