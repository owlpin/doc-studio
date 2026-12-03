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
const { formatBlock } = await import("../agent/lib/formats/word/text");
const { applyWordOps, diffBlocks } = await import("../agent/lib/drafts/word-engine");
const { DocumentStore } = await import("../agent/lib/document-store");
const { wordDrafts } = await import("../agent/lib/word-context");
const JSZip = (await import("jszip")).default;
type Block = import("../agent/lib/formats/word/model").Block;
type Para = import("../agent/lib/formats/word/model").Para;
type TableBlock = import("../agent/lib/formats/word/model").TableBlock;
type WordOp = import("../agent/lib/drafts/word-ops").WordOp;

const P = (text: string, pPr = "") => `<w:p>${pPr ? `<w:pPr>${pPr}</w:pPr>` : ""}<w:r><w:t xml:space="preserve">${text}</w:t></w:r></w:p>`;
const tc = (inner: string, tcPr = "") => `<w:tc><w:tcPr><w:tcW w:w="3000" w:type="dxa"/>${tcPr}</w:tcPr>${inner}</w:tc>`;
const tbl = (rows: string[][]) =>
  `<w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/></w:tblPr><w:tblGrid><w:gridCol w:w="3000"/><w:gridCol w:w="3000"/></w:tblGrid>${rows
    .map((r) => `<w:tr>${r.join("")}</w:tr>`)
    .join("")}</w:tbl>`;
const REV = `w:author="a" w:date="2026-01-01T00:00:00Z"`;

let n = 0;
async function docx(bodyXml: string): Promise<string> {
  const file = path.join(dir, `fix${n++}.docx`);
  await writeFile(file, await emptyDocx({ bodyXml }));
  return file;
}
const parse = async (src: string | Buffer) => parseDocx(await openDocx(src));
const documentXml = async (buf: Buffer) => (await JSZip.loadAsync(buf)).file("word/document.xml")!.async("string");
const table = (b: Block | undefined) => b as TableBlock;
const cellTexts = (t: TableBlock) => t.rows.map((r) => r.cells.map((c) => c.paras.map((p) => paraText(p)).join("¶")));

async function imported(bodyXml: string) {
  const file = await docx(bodyXml);
  const docId = (await new DocumentStore().importFile(file)).id;
  return docId;
}
const markPending = (docId: string) =>
  wordDrafts().drafts.update(docId, (d) => {
    for (const e of d.entries) e.status = "pending";
  });
const currentTexts = async (docId: string) => (await wordDrafts().load(docId)).current.map((b) => (b.type === "p" ? paraText(b) : b.type));

describe("word fixes", () => {
  it("bug 1: cells with content controls are locked; cell-level bookmarks survive an edit", async () => {
    const sdt = `<w:sdt><w:sdtPr><w:id w:val="7"/></w:sdtPr><w:sdtContent>${P("下拉选项")}</w:sdtContent></w:sdt>`;
    const file = await docx(
      tbl([
        [tc(P("产品") + sdt), tc(`<w:bookmarkStart w:id="3" w:name="bm"/>${P("旧值")}<w:bookmarkEnd w:id="3"/>`)],
        [tc(P("a")), tc(P("b"))],
      ]),
    );
    const doc = await parse(file);
    const t = table(doc.blocks[0]);
    expect(t.rows[0]!.cells[0]!.locked).toMatch(/内容控件/);
    expect(t.rows[0]!.cells[1]!.locked).toBeUndefined();
    expect(formatBlock(t)).toContain("部分单元格只读");
    const state = [...doc.blocks];
    expect(() => applyWordOps(state, [{ kind: "cell", id: "b0", r: 0, c: 0, text: "改了" }])).toThrow(/内容控件/);
    // Replace skips the locked cell and edits the other one.
    applyWordOps(state, [{ kind: "replace", ids: ["b0"], find: "旧值", replace: "新值" }]);
    const buf = await writeDocx({ base: file, initial: doc, final: state });
    const xml = await documentXml(buf);
    expect(xml).toContain("下拉选项");
    expect(xml).toMatch(/<w:bookmarkStart w:id="3" w:name="bm"\/><w:p>.*新值.*<\/w:p><w:bookmarkEnd w:id="3"\/><\/w:tc>/);
    expect(cellTexts(table((await parse(buf)).blocks[0]))[0]).toEqual(["产品", "新值"]);
  });

  it("bug 2: deleting the first row of a vertical merge hands the merge and its text to the next row", async () => {
    const restart = `<w:vMerge w:val="restart"/>`;
    const cont = `<w:vMerge/>`;
    const file = await docx(
      tbl([
        [tc(P("区域")), tc(P("收入"))],
        [tc(P("华东"), restart), tc(P("1"))],
        [tc("<w:p/>", cont), tc(P("2"))],
        [tc("<w:p/>", cont), tc(P("3"))],
      ]),
    );
    const doc = await parse(file);
    expect(table(doc.blocks[0]).rows[1]!.cells[0]!.vMerge).toBe("restart");
    expect(table(doc.blocks[0]).rows[2]!.cells[0]!.vMerge).toBe("continue");
    const state = [...doc.blocks];
    applyWordOps(state, [{ kind: "deleteRows", id: "b0", rows: [1] }]);
    const out = table((await parse(await writeDocx({ base: file, initial: doc, final: state }))).blocks[0]);
    expect(cellTexts(out)).toEqual([["区域", "收入"], ["华东", "2"], ["", "3"]]);
    expect(out.rows.map((r) => r.cells[0]!.vMerge)).toEqual([undefined, "restart", "continue"]);

    // A row inserted inside the merge extends it when its cell is empty…
    const ext = [...doc.blocks];
    applyWordOps(ext, [{ kind: "addRows", id: "b0", at: 2, rows: [["", "1.5"]], prefix: "r_" }]);
    const extOut = table((await parse(await writeDocx({ base: file, initial: doc, final: ext }))).blocks[0]);
    expect(extOut.rows.map((r) => r.cells[0]!.vMerge)).toEqual([undefined, "restart", "continue", "continue", "continue"]);
    // …and splits it when given text, the row below starting a new merge.
    const split = [...doc.blocks];
    applyWordOps(split, [{ kind: "addRows", id: "b0", at: 2, rows: [["华南", "9"]], prefix: "r_" }]);
    const splitOut = table((await parse(await writeDocx({ base: file, initial: doc, final: split }))).blocks[0]);
    expect(splitOut.rows.map((r) => r.cells[0]!.vMerge)).toEqual([undefined, "restart", undefined, "restart", "continue"]);
    expect(cellTexts(splitOut)[2]).toEqual(["华南", "9"]);
  });

  it("bug 3: rewriting a table-cell paragraph with tracked changes warns on commit and save", async () => {
    const tracked = `<w:p><w:ins w:id="5" ${REV}><w:r><w:t>新增</w:t></w:r></w:ins><w:r><w:t>内容</w:t></w:r></w:p>`;
    const body = tbl([[tc(tracked), tc(P("x"))]]) + P("尾段");
    for (const how of ["commit", "save"] as const) {
      const docId = await imported(body);
      await wordDrafts().addEntry(docId, { author: "agent", label: "改单元格", ops: [{ kind: "cell", id: "b0", r: 0, c: 0, text: "改写内容" }] });
      const { warnings } = how === "commit" ? await wordDrafts().commit(docId) : (await wordDrafts().save(docId))!;
      expect(warnings).toContain("改写过的段落中原有的修订标记已按「接受修订」处理");
    }
    // Editing another cell leaves the tracked paragraph as it was: no warning.
    const docId = await imported(body);
    await wordDrafts().addEntry(docId, { author: "agent", label: "改单元格", ops: [{ kind: "cell", id: "b0", r: 0, c: 1, text: "y" }] });
    expect((await wordDrafts().commit(docId)).warnings).toEqual([]);
  });

  it("bug 4: rejecting a block reported as moved undoes the move that jumped over it", async () => {
    const docId = await imported(["零", "一", "二", "三", "四"].map((t) => P(t)).join(""));
    await wordDrafts().addEntry(docId, {
      author: "agent",
      label: "调整",
      ops: [
        { kind: "move", ids: ["b0", "b1", "b2"], after: "b3" },
        { kind: "rewrite", id: "b4", text: "四改" },
      ],
    });
    await markPending(docId);
    const m = await wordDrafts().load(docId);
    expect(diffBlocks(m.applied, m.current).moved).toEqual(["b3"]);
    await wordDrafts().reject(docId, undefined, "b3");
    expect(await currentTexts(docId)).toEqual(["零", "一", "二", "三", "四改"]);
    expect((await wordDrafts().load(docId)).pending[0]!.ops.map((o) => o.kind)).toEqual(["rewrite"]);
  });

  it("bug 5: rejecting one paragraph of a multi-paragraph insert removes only that paragraph", async () => {
    const docId = await imported(P("开头"));
    await wordDrafts().addEntry(docId, { author: "agent", label: "插入", ops: [{ kind: "insert", after: "b0", markdown: "甲\n乙\n丙", prefix: "nq_" }] });
    await markPending(docId);
    await wordDrafts().reject(docId, undefined, "nq_1");
    expect(await currentTexts(docId)).toEqual(["开头", "甲", "丙"]);
    const ids = (await wordDrafts().load(docId)).current.map((b) => b.id);
    expect(ids).toEqual(["b0", "nq_0", "nq_2"]);
    await expect(wordDrafts().reject(docId, undefined, "nq_1")).rejects.toThrow(/没有待确认/);
    await wordDrafts().reject(docId, undefined, "nq_0");
    await wordDrafts().reject(docId, undefined, "nq_2");
    expect(await wordDrafts().drafts.read(docId).then((d) => d?.entries.length ?? 0)).toBe(0);
  });

  it("bug 6: a narrowed op left with nothing to change is dropped alone, not the whole entry", async () => {
    const docId = await imported([P("甲方 X"), P("乙方"), P("删我")].join(""));
    const ops: WordOp[] = [
      { kind: "replace", ids: ["b0", "b1"], find: "X", replace: "Y" },
      { kind: "delete", ids: ["b2"] },
    ];
    await wordDrafts().addEntry(docId, { author: "agent", label: "批量", ops });
    await markPending(docId);
    const { dropped } = await wordDrafts().reject(docId, undefined, "b0");
    expect(dropped).toEqual([]);
    const m = await wordDrafts().load(docId);
    expect(m.pending).toHaveLength(1);
    expect(m.pending[0]!.ops).toEqual([{ kind: "delete", ids: ["b2"] }]);
    expect(await currentTexts(docId)).toEqual(["甲方 X", "乙方"]);
  });

  it("bug 7: new paragraphs don't inherit paragraph-mark revisions of their neighbour", async () => {
    const markRev = `<w:rPr><w:ins w:id="9" ${REV}/><w:rPrChange w:id="10" ${REV}><w:rPr/></w:rPrChange></w:rPr>`;
    const runRev = `<w:rPr><w:b w:val="0"/><w:rPrChange w:id="11" ${REV}><w:rPr><w:b/></w:rPr></w:rPrChange></w:rPr>`;
    const body = `<w:p><w:pPr><w:spacing w:after="120"/>${markRev}</w:pPr><w:r>${runRev}<w:t>邻居段落</w:t></w:r></w:p>`;
    const file = await docx(body);
    const doc = await parse(file);
    const state = [...doc.blocks];
    applyWordOps(state, [{ kind: "insert", after: "b0", markdown: "新段", prefix: "n_" }]);
    const fresh = state[1] as Para;
    expect(fresh.pPr).toContain("w:spacing");
    expect(fresh.pPr).not.toMatch(/w:ins|w:rPrChange/);
    expect(JSON.stringify(fresh.runs)).not.toContain("rPrChange");
    const xml = await documentXml(await writeDocx({ base: file, initial: doc, final: state }));
    expect(xml.match(/w:id="9"/g)).toHaveLength(1);
    expect(xml.match(/w:id="11"/g)).toHaveLength(1);
  });

  it("bug 8: a style op keeps explicit left and distribute alignment", async () => {
    const file = await docx([P("左对齐", `<w:jc w:val="left"/>`), P("分散", `<w:jc w:val="distribute"/>`), P("改居中", `<w:jc w:val="left"/>`)].join(""));
    const doc = await parse(file);
    const state = [...doc.blocks];
    applyWordOps(state, [
      { kind: "style", ids: ["b0", "b1"], role: "h2" },
      { kind: "style", ids: ["b1"], align: "justify" },
      { kind: "style", ids: ["b2"], align: "center" },
    ]);
    const xml = await documentXml(await writeDocx({ base: file, initial: doc, final: state }));
    expect(xml).toMatch(/<w:jc w:val="left"\/><\/w:pPr><w:r><w:t xml:space="preserve">左对齐/);
    expect(xml).toMatch(/<w:jc w:val="distribute"\/><\/w:pPr><w:r><w:t xml:space="preserve">分散/);
    expect(xml).toMatch(/<w:jc w:val="center"\/><\/w:pPr><w:r><w:t xml:space="preserve">改居中/);
  });

  it("bug 9: setCell keeps unchanged paragraphs (leading spaces, literal ¶) and splits only on the separator", async () => {
    const file = await docx(tbl([[tc(P("  缩进的段落") + P("符号¶本身") + P("旧尾段")), tc(P("x"))]]));
    const doc = await parse(file);
    const shown = formatBlock(doc.blocks[0]!);
    expect(shown).toContain("  缩进的段落 ¶ 符号\\¶本身 ¶ 旧尾段");
    const cellShown = "  缩进的段落 ¶ 符号\\¶本身 ¶ 旧尾段";
    const state = [...doc.blocks];
    applyWordOps(state, [{ kind: "cell", id: "b0", r: 0, c: 0, text: cellShown.replace("旧尾段", "新尾段") }]);
    const paras = table(state[0]).rows[0]!.cells[0]!.paras;
    const before = table(doc.blocks[0]).rows[0]!.cells[0]!.paras;
    expect(paras.map((p) => paraText(p))).toEqual(["  缩进的段落", "符号¶本身", "新尾段"]);
    expect(paras[0]).toBe(before[0]);
    expect(paras[1]).toBe(before[1]);
    // Written without the spaces around the separator, or with a literal ¶ in new text.
    applyWordOps(state, [{ kind: "cell", id: "b0", r: 0, c: 1, text: "甲¶乙 \\¶ 丙" }]);
    expect(table(state[0]).rows[0]!.cells[1]!.paras.map((p) => paraText(p))).toEqual(["甲", "乙 ¶ 丙"]);
    const out = table((await parse(await writeDocx({ base: file, initial: doc, final: state }))).blocks[0]);
    expect(cellTexts(out)).toEqual([["  缩进的段落¶符号¶本身¶新尾段", "甲¶乙 ¶ 丙"]]);
  });
});
