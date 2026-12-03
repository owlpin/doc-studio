import path from "node:path";
import { describe, expect, it } from "vitest";
import { makeSampleDocx, tmpDir } from "./helpers";

const dir = await tmpDir();
process.env.DOC_STUDIO_WORKSPACE = path.join(dir, "ws");

const { readDocx, openDocx, parseDocx } = await import("../agent/lib/formats/word/read");
const { writeDocx } = await import("../agent/lib/formats/word/write");
const { emptyDocx } = await import("../agent/lib/formats/word/template");
const { paraText } = await import("../agent/lib/formats/word/model");
type Block = import("../agent/lib/formats/word/model").Block;
type Para = import("../agent/lib/formats/word/model").Para;
type TableBlock = import("../agent/lib/formats/word/model").TableBlock;
const JSZip = (await import("jszip")).default;

const sample = path.join(dir, "报告.docx");
await makeSampleDocx(sample);

const clone = <T>(v: T): T => structuredClone(v);
const p = (b: Block | undefined) => b as Para;

async function reread(buf: Buffer) {
  return parseDocx(await openDocx(buf));
}

async function entries(buf: Buffer) {
  const zip = await JSZip.loadAsync(buf);
  const out: Record<string, Buffer> = {};
  for (const name of Object.keys(zip.files)) if (!zip.files[name]!.dir) out[name] = await zip.file(name)!.async("nodebuffer");
  return out;
}

describe("readDocx", () => {
  it("reads blocks, roles, formatting and inline objects", async () => {
    const doc = await readDocx(sample);
    const [title, h1, body, image, h1b, li1, li2, table, field, tracked] = doc.blocks;
    expect(doc.blocks).toHaveLength(10);
    expect(p(title)).toMatchObject({ id: "b0", role: "title" });
    expect(p(h1).role).toBe("h1");
    expect(paraText(p(h1))).toBe("一、概述");
    expect(p(h1).runs.filter((r) => "marker" in r)).toHaveLength(2); // bookmark start/end kept

    expect(paraText(p(body))).toBe("本季度收入增长 20%，详见官网⟦脚注1⟧。");
    const bold = p(body).runs.find((r) => "t" in r && r.t === "增长 20%");
    expect(bold).toMatchObject({ m: { bold: true, color: "FF0000" } });
    const link = p(body).runs.find((r) => "t" in r && r.t === "官网");
    expect(link && "link" in link && link.link).toContain("rIdLink");

    expect(paraText(p(image))).toBe("⟦图1⟧");
    expect(p(image).align).toBe("center");
    expect(p(image).runs[0]).toMatchObject({ kind: "image", img: "word/media/image1.png" });

    expect(p(h1b).role).toBe("h1");
    expect(p(li1).list).toEqual({ ordered: true, level: 0, numId: "1" });
    expect(p(li2).list?.ordered).toBe(true);

    const t = table as TableBlock;
    expect(t.type).toBe("table");
    expect(t.rows.map((r) => r.cells.map((c) => c.paras.map((x) => paraText(x)).join("")))).toEqual([
      ["区域", "收入"],
      ["华东", "120"],
    ]);

    expect(paraText(p(field))).toBe("页码：⟦域1:PAGE⟧");
    expect(p(field).runs.at(-1)).toMatchObject({ kind: "field", text: "1" });

    expect(paraText(p(tracked))).toBe("新增的文字");
    expect(p(tracked).revisions).toBe(true);
  });

  it("rejects files that aren't Word documents", async () => {
    const bad = path.join(dir, "bad.docx");
    await (await import("node:fs/promises")).writeFile(bad, "not a zip");
    await expect(readDocx(bad)).rejects.toThrow(/不是有效的 \.docx/);
  });
});

describe("writeDocx", () => {
  it("round-trips an unchanged document without touching other parts", async () => {
    const doc = await readDocx(sample);
    const buf = await writeDocx({ base: sample, initial: doc, final: doc.blocks });
    expect((await reread(buf)).blocks).toEqual(doc.blocks);
    const before = await entries(await (await import("node:fs/promises")).readFile(sample));
    const after = await entries(buf);
    expect(Object.keys(after).sort()).toEqual(Object.keys(before).sort());
    for (const name of Object.keys(before)) if (name !== "word/document.xml") expect(after[name]!.equals(before[name]!), name).toBe(true);
    const xml = after["word/document.xml"]!.toString("utf8");
    expect(xml).toMatch(/<w:headerReference[^>]*r:id="rIdHdr"\/><w:pgSz/); // sectPr kept, last
    expect(xml.trimEnd()).toMatch(/<\/w:sectPr><\/w:body><\/w:document>$/);
  });

  it("rewrites changed paragraphs keeping run and paragraph properties", async () => {
    const doc = await readDocx(sample);
    const final = clone(doc.blocks);
    const body = p(final[2]);
    const bold = body.runs.find((r) => "t" in r && r.t === "增长 20%") as { t: string; set?: object; m: object };
    bold.t = "增长 25%";
    const first = body.runs[0] as { t: string; set?: object; m: object };
    first.t = "本季度总收入";
    first.set = { italic: true };
    const image = p(final[3]);
    image.role = "h2";
    image.propsChanged = true;
    const buf = await writeDocx({ base: sample, initial: doc, final });
    const out = await reread(buf);
    expect(paraText(p(out.blocks[2]))).toBe("本季度总收入增长 25%，详见官网⟦脚注1⟧。");
    expect(p(out.blocks[2]).runs.find((r) => "t" in r && r.t === "增长 25%")).toMatchObject({ m: { bold: true, color: "FF0000" } });
    expect(p(out.blocks[2]).runs[0]).toMatchObject({ m: { italic: true } });
    expect(p(out.blocks[2]).runs.find((r) => "t" in r && r.t === "官网")).toHaveProperty("link");
    expect(p(out.blocks[3])).toMatchObject({ role: "h2", align: "center" });
    const xml = (await entries(buf))["word/document.xml"]!.toString("utf8");
    expect(xml).toContain('w:rsidR="00AB12CD"'); // paragraph attributes kept
    expect(xml).toMatch(/<w:rPr><w:b\/><w:color w:val="FF0000"\/><\/w:rPr><w:t xml:space="preserve">增长 25%/);
    expect(xml).toMatch(/<w:pPr><w:pStyle w:val="Heading2"\/><w:jc w:val="center"\/><\/w:pPr>/); // schema order
  });

  it("inserts, deletes and moves blocks; new lists and tables get definitions", async () => {
    const doc = await readDocx(sample);
    const final = clone(doc.blocks);
    final.splice(9, 1); // drop tracked-change paragraph
    final.splice(4, 0, final.splice(8, 1)[0]!); // move the PAGE paragraph up
    const newPara = (id: string, text: string, extra: Partial<Para> = {}): Para => ({
      type: "p", id, role: "p", runs: [{ t: text, m: {} }], ...extra,
    });
    final.push(
      newPara("n1", "三、展望", { role: "h2" }),
      newPara("n2", "扩大华北", { list: { ordered: false, level: 0 } }),
      newPara("n3", "第一步", { list: { ordered: true, level: 0 } }),
      newPara("n4", "第二步", { list: { ordered: true, level: 0 } }),
      {
        type: "table",
        id: "n5",
        rows: [
          { cells: [{ paras: [newPara("n5a", "指标")] }, { paras: [newPara("n5b", "目标")] }] },
          { cells: [{ paras: [newPara("n5c", "收入")] }, { paras: [] }] },
        ],
      },
    );
    const t = final.find((b) => b.type === "table" && b.o !== undefined) as TableBlock;
    t.rows.push({ cells: [{ paras: [newPara("x1", "华南")] }, { paras: [newPara("x2", "90")] }] });
    (t.rows[1]!.cells[1]!.paras[0]!.runs[0] as { t: string }).t = "130";

    const buf = await writeDocx({ base: sample, initial: doc, final });
    const out = await reread(buf);
    const texts = out.blocks.map((b) => (b.type === "p" ? paraText(b) : b.type));
    expect(texts).toEqual([
      "季度报告", "一、概述", "本季度收入增长 20%，详见官网⟦脚注1⟧。", "⟦图1⟧", "页码：⟦域1:PAGE⟧", "二、重点",
      "华东增长最快", "华南持平", "table", "三、展望", "扩大华北", "第一步", "第二步", "table", "",
    ]);
    expect(p(out.blocks[9]).role).toBe("h2");
    expect(p(out.blocks[10]).list).toMatchObject({ ordered: false, level: 0 });
    expect(p(out.blocks[11]).list).toMatchObject({ ordered: true });
    expect(p(out.blocks[11]).list!.numId).toBe(p(out.blocks[12]).list!.numId);
    expect(p(out.blocks[11]).list!.numId).not.toBe("1");
    const cells = (b: Block | undefined) => (b as TableBlock).rows.map((r) => r.cells.map((c) => c.paras.map((x) => paraText(x)).join("")));
    expect(cells(out.blocks[8])).toEqual([["区域", "收入"], ["华东", "130"], ["华南", "90"]]);
    expect(cells(out.blocks[13])).toEqual([["指标", "目标"], ["收入", ""]]);
    // Bold header cells of the original table are untouched.
    expect((out.blocks[8] as TableBlock).rows[0]!.cells[0]!.paras[0]!.runs[0]).toMatchObject({ m: { bold: true } });
    const numbering = (await entries(buf))["word/numbering.xml"]!.toString("utf8");
    expect(numbering.indexOf("<w:abstractNum w:abstractNumId=\"1\"")).toBeLessThan(numbering.indexOf("<w:num w:numId=\"1\""));
  });

  it("adds missing heading styles and creates numbering for a bare document", async () => {
    const JSZipMod = JSZip;
    const zip = await JSZipMod.loadAsync(await emptyDocx());
    const styles = (await zip.file("word/styles.xml")!.async("string")).replace(/<w:style w:type="paragraph" w:styleId="Heading3">.*?<\/w:style>/, "");
    zip.file("word/styles.xml", styles);
    const base = await zip.generateAsync({ type: "nodebuffer" });
    const doc = await parseDocx(await openDocx(base));
    expect(Object.values(doc.styles).some((s) => s.role === "h3")).toBe(false);
    const final: Block[] = [
      { type: "p", id: "n1", role: "h3", runs: [{ t: "小节", m: {} }] },
      { type: "p", id: "n2", role: "p", list: { ordered: true, level: 0 }, runs: [{ t: "条目", m: { bold: true }, set: { bold: true } }] },
    ];
    const buf = await writeDocx({ base, initial: doc, final });
    const out = await reread(buf);
    expect(p(out.blocks[0]).role).toBe("h3");
    expect(p(out.blocks[1])).toMatchObject({ list: { ordered: true }, runs: [{ t: "条目", m: { bold: true } }] });
    const files = await entries(buf);
    expect(files["word/numbering.xml"]).toBeDefined();
    expect(files["word/_rels/document.xml.rels"]!.toString()).toContain('Target="numbering.xml"');
    expect(files["[Content_Types].xml"]!.toString()).toContain("/word/numbering.xml");
  });
});

describe("model-facing text", async () => {
  const { inlineMarkup, outline, formatBlock, listNumbers, countWords } = await import("../agent/lib/formats/word/text");
  const { previewBlocks } = await import("../agent/lib/formats/word/preview");

  it("marks bold/italic with toggling asterisks and escapes literal ones", () => {
    const para = (runs: Para["runs"]): Para => ({ type: "p", id: "x", role: "p", runs });
    expect(inlineMarkup(para([{ t: "a", m: {} }, { t: "b", m: { bold: true } }, { t: "c", m: { bold: true, italic: true } }, { t: "d", m: {} }]))).toBe(
      "a**b*c***d",
    );
    expect(inlineMarkup(para([{ t: "2*3\nx", m: {} }]))).toBe("2\\*3↵x");
  });

  it("formats blocks, numbers lists and builds the outline", async () => {
    const doc = await readDocx(sample);
    const numbers = listNumbers(doc.blocks);
    expect(formatBlock(doc.blocks[2]!)).toBe("[b2 · 正文] 本季度收入**增长 20%**，详见官网⟦脚注1⟧。");
    expect(formatBlock(doc.blocks[5]!, numbers)).toBe("[b5 · 编号列表] 1. 华东增长最快");
    expect(formatBlock(doc.blocks[6]!, numbers)).toBe("[b6 · 编号列表] 2. 华南持平");
    expect(formatBlock(doc.blocks[7]!)).toBe("[b7 · 表格 2行×2列]\n| **区域** | **收入** |\n| 华东 | 120 |");
    expect(outline(doc.blocks).map((h) => [h.id, h.level, h.end])).toEqual([
      ["b0", 0, "b9"],
      ["b1", 1, "b3"],
      ["b4", 1, "b9"],
    ]);
    expect(countWords("Hello world，你好")).toBe(4);
  });

  it("strips raw XML from preview blocks", async () => {
    const doc = await readDocx(sample);
    const json = JSON.stringify(previewBlocks(doc.blocks));
    expect(json).not.toContain("<w:");
    expect(json).toContain("word/media/image1.png");
  });
});

describe("word read tools", async () => {
  const { DocumentStore } = await import("../agent/lib/document-store");
  const inspect = (await import("../agent/tools/word_inspect")).default as any;
  const read = (await import("../agent/tools/word_read")).default as any;
  const search = (await import("../agent/tools/word_search")).default as any;
  const ctx = { abortSignal: new AbortController().signal } as any;
  const run = async (tool: any, input: unknown) => {
    const out = await tool.execute(tool.inputSchema.parse(input), ctx);
    return { out, text: (tool.toModelOutput?.(out)?.value as string) ?? "" };
  };
  const docId = (await new DocumentStore().importFile(sample)).id;

  it("word_inspect gives outline, stats and the full text of a short document", async () => {
    const { out, text } = await run(inspect, { docId });
    expect(out.stats).toMatchObject({ tables: 1, images: 1, revisions: true });
    expect(text).toContain("- [b1] 一、概述（b1–b3");
    expect(text).toContain("[b9 · 正文] 新增的文字");
    expect(text).toContain("修订记录");
  });

  it("word_read reads a section or a range", async () => {
    const { text } = await run(read, { docId, section: "b4" });
    expect(text.split("\n").filter((l) => l.startsWith("[b")).map((l) => l.slice(1, 3))).toEqual(["b4", "b5", "b6", "b7", "b8", "b9"]);
    const range = await run(read, { docId, from: "b2", to: "b3" });
    expect(range.out.text.split("\n")).toHaveLength(2);
    await expect(run(read, { docId, section: "b2" })).rejects.toThrow(/不是标题/);
  });

  it("word_search finds text in paragraphs and table cells", async () => {
    const { out, text } = await run(search, { docId, query: "华东" });
    expect(out.total).toBe(2);
    expect(text).toContain("[b5] 【华东】增长最快");
    expect(text).toContain("[b7 · 第2行第1列]");
  });

  it("rejects spreadsheet documents", async () => {
    const { makeSalesXlsx } = await import("./helpers");
    const x = path.join(dir, "s.xlsx");
    await makeSalesXlsx(x);
    const xid = (await new DocumentStore().importFile(x)).id;
    await expect(run(inspect, { docId: xid })).rejects.toThrow(/不是 Word 文档/);
  });
});

describe("word draft engine", async () => {
  const { applyWordOps, diffBlocks, rewritePara } = await import("../agent/lib/drafts/word-engine");
  const { parseInlineMarkup } = await import("../agent/lib/formats/word/text");
  const fresh = async () => structuredClone((await readDocx(sample)).blocks);
  const runsOf = (b: Block | undefined) => p(b).runs.map((r) => ("t" in r ? [r.t, r.m] : "inline" in r ? r.inline : "marker"));

  it("parses inline markup with toggles, escapes and placeholders", () => {
    const u = parseInlineMarkup("a**b*c***d \\* 5 * 3 ⟦图1⟧↵");
    expect(u.map((x) => x.s).join("")).toBe("abcd * 5 * 3 ⟦图1⟧\n");
    expect(u.filter((x) => x.bold).map((x) => x.s).join("")).toBe("bc");
    expect(u.filter((x) => x.italic).map((x) => x.s).join("")).toBe("c");
    expect(u.find((x) => x.inline)?.s).toBe("⟦图1⟧");
  });

  it("rewrite keeps formatting of surviving text, links and objects", async () => {
    const blocks = await fresh();
    const out = rewritePara(p(blocks[2]), parseInlineMarkup("本季度总收入**增长 25%**，请详见官网⟦脚注1⟧！"));
    expect(paraText(out)).toBe("本季度总收入增长 25%，请详见官网⟦脚注1⟧！");
    expect(out.runs.find((r) => "t" in r && r.t === "增长 25%")).toMatchObject({ m: { bold: true, color: "FF0000" } });
    expect(out.runs.find((r) => "t" in r && r.t === "官网")).toHaveProperty("link");
    expect(out.runs.find((r) => "t" in r && r.t.includes("请详见"))).not.toHaveProperty("link");
    // Dropping the bold markup un-bolds; the colour stays.
    const plain = rewritePara(p(blocks[2]), parseInlineMarkup("本季度收入增长 20%，详见官网⟦脚注1⟧。"));
    expect(plain.runs.find((r) => "t" in r && r.t.startsWith("增长"))).toMatchObject({ m: { bold: false, color: "FF0000" }, set: { bold: false } });
    expect(() => rewritePara(p(blocks[2]), parseInlineMarkup("没有脚注了"))).toThrow(/漏掉了 ⟦脚注1⟧/);
    expect(() => rewritePara(p(blocks[2]), parseInlineMarkup("⟦图9⟧"))).toThrow(/没有 ⟦图9⟧/);
    expect(paraText(rewritePara(p(blocks[2]), parseInlineMarkup("没有脚注了"), true))).toBe("没有脚注了");
    // Bookmarks survive a rewrite of the heading.
    expect(runsOf(rewritePara(p(blocks[1]), parseInlineMarkup("一、总体概述")))).toEqual(["marker", ["一、总体概述", {}], "marker"]);
  });

  it("applies structural ops and diffs the result", async () => {
    const before = await fresh();
    const state = [...before];
    const logs = applyWordOps(state, [
      { kind: "insert", after: "b6", markdown: "3. 华北下滑\n\n## 三、展望\n- 扩大**华北**\n| 指标 | 目标 |\n|---|---|\n| 收入 | 200 |", prefix: "nx_" },
      { kind: "delete", ids: ["b9"] },
      { kind: "move", ids: ["b8"], after: "b0" },
      { kind: "replace", ids: ["b5", "b7"], find: "华东", replace: "东部" },
      { kind: "style", ids: ["b4"], role: "h2", align: "center" },
      { kind: "format", ids: ["b2"], find: "官网", marks: { highlight: "yellow" } },
      { kind: "cell", id: "b7", r: 1, c: 1, text: "130" },
      { kind: "addRows", id: "b7", at: 2, rows: [["华南", "90"]], prefix: "r1_" },
    ]);
    expect(logs).toHaveLength(8);
    const ids = state.map((b) => b.id);
    expect(ids).toEqual(["b0", "b8", "b1", "b2", "b3", "b4", "b5", "b6", "nx_0", "nx_1", "nx_2", "nx_3", "b7"]);
    expect(p(state[8])).toMatchObject({ list: { ordered: true, level: 0, numId: "1" } }); // continues the list
    expect(p(state[9]).role).toBe("h2");
    expect(p(state[10]).runs.map((r) => ("t" in r ? [r.t, !!r.m.bold] : null))).toEqual([["扩大", false], ["华北", true]]);
    expect((state[11] as TableBlock).rows.map((r) => r.cells.map((c) => paraText(c.paras[0]!)))).toEqual([["指标", "目标"], ["收入", "200"]]);
    expect((state[11] as TableBlock).rows[0]!.cells[0]!.paras[0]!.runs[0]).toMatchObject({ m: { bold: true } });
    expect(paraText(p(state[6]))).toBe("东部增长最快");
    expect(p(state[5])).toMatchObject({ role: "h2", align: "center", propsChanged: true });
    expect(p(state[3]).runs.find((r) => "t" in r && r.t === "官网")).toMatchObject({ m: { underline: true, highlight: "yellow" } });
    const table = state[12] as TableBlock;
    expect(table.rows.map((r) => r.cells.map((c) => paraText(c.paras[0]!)))).toEqual([["区域", "收入"], ["东部", "130"], ["华南", "90"]]);
    expect(before[2]).toEqual((await readDocx(sample)).blocks[2]); // copy-on-write: input untouched

    const d = diffBlocks(before, state);
    expect(d.inserted).toEqual(["nx_0", "nx_1", "nx_2", "nx_3"]);
    expect(d.deleted.map((x) => [x.after, x.block.id])).toEqual([["b7", "b9"]]);
    expect(d.moved).toEqual(["b8"]);
    expect(d.changed.map((c) => [c.id, c.textChanged])).toEqual([["b2", false], ["b4", false], ["b5", true], ["b7", true]]);
  });

  it("refuses edits that can't apply", async () => {
    const state = await fresh();
    expect(() => applyWordOps(state, [{ kind: "rewrite", id: "b7", text: "x" }])).toThrow(/表格/);
    expect(() => applyWordOps(state, [{ kind: "rewrite", id: "zz", text: "x" }])).toThrow(/找不到块 zz/);
    expect(() => applyWordOps(state, [{ kind: "replace", ids: ["b2"], find: "不存在", replace: "x" }])).toThrow(/没有找到/);
    expect(() => applyWordOps(state, [{ kind: "insert", markdown: "看 ⟦图1⟧", prefix: "q_" }])).toThrow(/占位符/);
    expect(() => applyWordOps(state, [{ kind: "deleteRows", id: "b7", rows: [0, 1] }])).toThrow(/所有行/);
  });
});

describe("word drafts and edit tools", async () => {
  const { DocumentStore } = await import("../agent/lib/document-store");
  const { wordDrafts } = await import("../agent/lib/word-context");
  const editTool = (await import("../agent/tools/word_edit")).default as any;
  const formatTool = (await import("../agent/tools/word_format")).default as any;
  const readTool = (await import("../agent/tools/word_read")).default as any;
  const ctx = { abortSignal: new AbortController().signal } as any;
  const run = async (tool: any, input: unknown) => {
    const out = await tool.execute(tool.inputSchema.parse(input), ctx);
    return { out, text: (tool.toModelOutput?.(out)?.value as string) ?? "" };
  };
  const fs = await import("node:fs/promises");

  const edits = [
    { action: "rewrite", id: "b2", text: "本季度收入**大幅增长 20%**，详见官网⟦脚注1⟧。" },
    { action: "insert", after: "b2", markdown: "收入结构持续优化。" },
    { action: "replace", find: "华东", replace: "东部" },
  ];
  it("agent edits apply directly; undo takes them back; saving writes a new docx", async () => {
    const s = new DocumentStore();
    const docId = (await s.importFile(sample)).id;
    const original = await fs.readFile(s.filePath(await s.get(docId)));

    const { out, text } = await run(editTool, { docId, label: "润色概述", edits });
    expect(out.changes).toMatchObject({ rewritten: 3, inserted: 1 });
    expect(text).toContain("已修改");
    expect(out.newIds).toHaveLength(1);
    expect((await run(readTool, { docId, from: "b2", to: "b2" })).text).toContain("大幅增长");

    const preview = await wordDrafts().preview(docId);
    expect(preview.draft.mode).toBe("draft");
    expect(preview.draft.canUndo).toBe(true);
    expect(JSON.stringify(preview.blocks)).toContain("收入结构持续优化");
    expect(JSON.stringify(preview.blocks)).not.toContain("<w:");

    await wordDrafts().undo(docId);
    expect((await run(readTool, { docId, from: "b2", to: "b2" })).text).not.toContain("大幅增长");
    await wordDrafts().redo(docId);
    expect((await run(readTool, { docId, from: "b2", to: "b2" })).text).toContain("大幅增长");

    const fmt = await run(formatTool, { docId, role: "h1", paragraph: { role: "h2" } });
    expect(fmt.text).toContain("已修改");

    // Changes not yet written are saved to the document itself.
    await wordDrafts().persist(docId);
    expect(await wordDrafts().drafts.read(docId)).toBeNull();
    expect((await fs.readFile(s.filePath(await s.get(docId)))).equals(original)).toBe(false);
    const doc = await readDocx(s.filePath(await s.get(docId)));
    const texts = doc.blocks.filter((b) => b.type === "p").map((b) => paraText(p(b)));
    expect(texts).toContain("本季度收入大幅增长 20%，详见官网⟦脚注1⟧。");
    expect(texts).toContain("收入结构持续优化。");
    expect(texts).toContain("东部增长最快");
    expect(doc.blocks.filter((b) => b.type === "p" && b.role === "h2")).toHaveLength(2);
    const table = doc.blocks.find((b) => b.type === "table") as TableBlock;
    expect(table.rows[1]!.cells[0]!.paras.map((x) => paraText(x))).toEqual(["东部"]);
  });

});

describe("word_create", async () => {
  const create = (await import("../agent/tools/word_create")).default as any;
  const { DocumentStore } = await import("../agent/lib/document-store");
  const ctx = { abortSignal: new AbortController().signal } as any;

  it("writes a new docx from markdown with title, headings, lists and a table", async () => {
    const out = await create.execute(
      create.inputSchema.parse({
        name: "通知",
        title: "关于调整办公时间的通知",
        markdown: "# 一、调整内容\n自下周一起，工作日 **9:00-18:00**。\n- 午休 12:00-13:00\n  - 弹性 30 分钟\n1. 第一条\n2. 第二条\n## 联系方式\n| 部门 | 电话 |\n|---|---|\n| 行政部 | 8001 |",
      }),
      ctx,
    );
    expect(out.name).toBe("通知.docx");
    const s = new DocumentStore();
    const doc = await readDocx(s.filePath(await s.get(out.newDocId)));
    expect(doc.blocks.map((b) => (b.type === "p" ? [b.role, b.list?.ordered ?? null, b.list?.level ?? null] : b.type))).toEqual([
      ["title", null, null],
      ["h1", null, null],
      ["p", null, null],
      ["p", false, 0],
      ["p", false, 1],
      ["p", true, 0],
      ["p", true, 0],
      ["h2", null, null],
      "table",
      ["p", null, null], // trailing paragraph after a table
    ]);
    expect(p(doc.blocks[2]).runs.find((r) => "t" in r && r.t === "9:00-18:00")).toMatchObject({ m: { bold: true } });
    expect((doc.blocks[8] as TableBlock).rows[0]!.cells[0]!.paras[0]!.runs[0]).toMatchObject({ t: "部门", m: { bold: true } });
  });
});

describe("review fixes", async () => {
  const { applyWordOps } = await import("../agent/lib/drafts/word-engine");
  const W = `xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"`;
  /** A docx whose body is `body`, with extra paragraph styles and (optionally) numbering. */
  async function docx(body: string, opts: { dropStyle?: string; extraStyles?: string; numbering?: boolean } = {}) {
    const zip = await JSZip.loadAsync(await emptyDocx({ bodyXml: body }));
    let styles = await zip.file("word/styles.xml")!.async("string");
    if (opts.dropStyle) styles = styles.replace(new RegExp(`<w:style w:type="paragraph" w:styleId="${opts.dropStyle}">.*?</w:style>`), "");
    if (opts.extraStyles) styles = styles.replace("</w:styles>", `${opts.extraStyles}</w:styles>`);
    zip.file("word/styles.xml", styles);
    if (opts.numbering) {
      zip.file(
        "word/numbering.xml",
        `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<w:numbering ${W}><w:abstractNum w:abstractNumId="0"><w:lvl w:ilvl="0"><w:numFmt w:val="bullet"/><w:lvlText w:val="•"/></w:lvl></w:abstractNum><w:num w:numId="5"><w:abstractNumId w:val="0"/></w:num></w:numbering>`,
      );
      const rels = (await zip.file("word/_rels/document.xml.rels")!.async("string")).replace(
        "</Relationships>",
        `<Relationship Id="rIdNum" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/numbering" Target="numbering.xml"/></Relationships>`,
      );
      zip.file("word/_rels/document.xml.rels", rels);
    }
    const file = path.join(dir, `fix-${Math.random().toString(36).slice(2)}.docx`);
    await (await import("node:fs/promises")).writeFile(file, await zip.generateAsync({ type: "nodebuffer" }));
    return file;
  }
  const save = async (file: string, ops: Parameters<typeof applyWordOps>[1]) => {
    const initial = await readDocx(file);
    const final = [...initial.blocks];
    applyWordOps(final, ops);
    const buf = await writeDocx({ base: file, initial, final });
    return { initial, out: await reread(buf), xml: (await entries(buf))["word/document.xml"]!.toString("utf8") };
  };

  it("adding a missing style doesn't leak into the cached parse (second save still adds it)", async () => {
    const file = await docx(`<w:p><w:r><w:t>x</w:t></w:r></w:p>`, { dropStyle: "Heading3" });
    for (let i = 0; i < 2; i++) {
      const { initial, out } = await save(file, [{ kind: "style", ids: ["b0"], role: "h3" }]);
      expect(Object.values(initial.styles).some((s) => s.role === "h3")).toBe(false);
      expect(p(out.blocks[0]).role).toBe("h3");
    }
  });

  it("turns off lists that come from the paragraph style", async () => {
    const style = `<w:style w:type="paragraph" w:styleId="ListBullet"><w:name w:val="List Bullet"/><w:pPr><w:numPr><w:numId w:val="5"/></w:numPr></w:pPr></w:style>`;
    const file = await docx(`<w:p><w:pPr><w:pStyle w:val="ListBullet"/></w:pPr><w:r><w:t>项</w:t></w:r></w:p>`, { extraStyles: style, numbering: true });
    expect(p((await readDocx(file)).blocks[0]).list).toMatchObject({ ordered: false, numId: "5" });
    const { out } = await save(file, [{ kind: "style", ids: ["b0"], list: "none" }]);
    expect(p(out.blocks[0]).list).toBeUndefined();
  });

  it("an outline-level heading can be turned back into body text", async () => {
    const file = await docx(`<w:p><w:pPr><w:outlineLvl w:val="0"/></w:pPr><w:r><w:t>标题</w:t></w:r></w:p>`);
    expect(p((await readDocx(file)).blocks[0]).role).toBe("h1");
    const { out, xml } = await save(file, [{ kind: "style", ids: ["b0"], role: "p" }]);
    expect(p(out.blocks[0]).role).toBe("p");
    expect(xml).not.toContain("outlineLvl");
  });

  it("inserted paragraphs don't copy section breaks or a bold lead-in", async () => {
    const file = await docx(
      `<w:p><w:pPr><w:ind w:firstLine="420"/><w:sectPr><w:pgSz w:w="16838" w:h="11906" w:orient="landscape"/></w:sectPr></w:pPr><w:r><w:rPr><w:b/><w:sz w:val="24"/></w:rPr><w:t>注意：</w:t></w:r><w:r><w:rPr><w:sz w:val="24"/></w:rPr><w:t>请按时提交材料。</w:t></w:r></w:p>`,
    );
    const { out, xml } = await save(file, [{ kind: "insert", after: "b0", markdown: "新的说明文字\n再一段**重点**", prefix: "n_" }]);
    expect(xml.match(/<w:sectPr/g)).toHaveLength(2); // the original one + the body's
    expect(p(out.blocks[1])).toMatchObject({ runs: [{ t: "新的说明文字", m: { size: 12 } }] });
    expect(p(out.blocks[1]).runs[0]).not.toMatchObject({ m: { bold: true } });
    expect(p(out.blocks[2]).runs.map((r) => ("t" in r ? [r.t, !!r.m.bold] : null))).toEqual([["再一段", false], ["重点", true]]);
    expect(xml).toMatch(/<w:ind w:firstLine="420"\/><\/w:pPr><w:r><w:rPr><w:sz w:val="24"\/>/);
  });

  it("setCell keeps the cell's paragraphs and objects", async () => {
    const doc = await readDocx(sample);
    const state = structuredClone(doc.blocks);
    const t = state[7] as TableBlock;
    const cell = t.rows[1]!.cells[0]!;
    cell.paras.push({ ...structuredClone(p(doc.blocks[3])), id: "img", o: undefined });
    expect(() => applyWordOps(state, [{ kind: "cell", id: "b7", r: 1, c: 0, text: "East" }])).toThrow(/漏掉了 ⟦图1⟧/);
    applyWordOps(state, [{ kind: "cell", id: "b7", r: 1, c: 0, text: "East ¶ ⟦图1⟧ ¶ 补充" }]);
    const paras = (state[7] as TableBlock).rows[1]!.cells[0]!.paras;
    expect(paras.map((x) => paraText(x))).toEqual(["East", "⟦图1⟧", "补充"]);
  });

  it("doesn't move or insert into a field that spans paragraphs", async () => {
    const begin = `<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText> TOC \\o </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r>`;
    const file = await docx(
      `<w:p>${begin}<w:r><w:t>第一章</w:t></w:r></w:p><w:p><w:r><w:t>第二章</w:t></w:r></w:p><w:p><w:r><w:t>第三章</w:t></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r></w:p><w:p><w:r><w:t>正文</w:t></w:r></w:p>`,
    );
    const state = [...(await readDocx(file)).blocks];
    expect(state.slice(0, 3).every((b) => b.type === "p" && b.locked)).toBe(true);
    expect(() => applyWordOps([...state], [{ kind: "move", ids: ["b1"], after: "b3" }])).toThrow(/只读|目录/);
    expect(() => applyWordOps([...state], [{ kind: "insert", after: "b0", markdown: "x", prefix: "q_" }])).toThrow(/中间/);
    expect(() => applyWordOps([...state], [{ kind: "move", ids: ["b3"], after: "b1" }])).toThrow(/中间/);
  });

  it("new rows copy a full row, not a merged totals row", async () => {
    const tc = (t: string, span = "") => `<w:tc><w:tcPr><w:tcW w:w="2000" w:type="dxa"/>${span}</w:tcPr><w:p><w:r><w:t>${t}</w:t></w:r></w:p></w:tc>`;
    const file = await docx(
      `<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="2000"/><w:gridCol w:w="2000"/><w:gridCol w:w="2000"/><w:gridCol w:w="2000"/></w:tblGrid>` +
        `<w:tr>${tc("a")}${tc("b")}${tc("c")}${tc("d")}</w:tr><w:tr>${tc("合计", '<w:gridSpan w:val="3"/>')}${tc("9")}</w:tr></w:tbl><w:p/>`,
    );
    const { out, xml } = await save(file, [{ kind: "addRows", id: "b0", at: 2, rows: [["1", "2", "3", "4"]], prefix: "r_" }]);
    expect((out.blocks[0] as TableBlock).rows.map((r) => r.cells.length)).toEqual([4, 2, 4]);
    expect(xml.match(/gridSpan/g)).toHaveLength(1);
  });

  it("bold/italic can be switched off when they come from the style", async () => {
    const file = await docx(`<w:p><w:pPr><w:pStyle w:val="Heading2"/></w:pPr><w:r><w:t>小标题</w:t></w:r></w:p>`);
    const { out, xml } = await save(file, [{ kind: "format", ids: ["b0"], marks: { bold: false } }]);
    expect(p(out.blocks[0]).runs[0]).toMatchObject({ m: { bold: false } });
    expect(xml).toContain('<w:b w:val="0"/>');
  });

  it("tables with content-control rows are locked", async () => {
    const file = await docx(
      `<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="2000"/></w:tblGrid><w:tr><w:tc><w:p><w:r><w:t>a</w:t></w:r></w:p></w:tc></w:tr><w:sdt><w:sdtContent><w:tr><w:tc><w:p><w:r><w:t>b</w:t></w:r></w:p></w:tc></w:tr></w:sdtContent></w:sdt></w:tbl><w:p/>`,
    );
    const state = [...(await readDocx(file)).blocks];
    expect(state[0]).toMatchObject({ type: "table", locked: expect.stringContaining("内容控件") });
    expect(() => applyWordOps(state, [{ kind: "cell", id: "b0", r: 0, c: 0, text: "x" }])).toThrow(/内容控件/);
    expect(() => applyWordOps(state, [{ kind: "replace", ids: ["b0"], find: "a", replace: "x" }])).toThrow(/没有找到/);
    applyWordOps(state, [{ kind: "move", ids: ["b0"], after: "b1" }]);
    expect(state.map((b) => b.id)).toEqual(["b1", "b0"]);
  });
});

describe("word fixes", async () => {
  const { applyWordOps } = await import("../agent/lib/drafts/word-engine");
  const { inlineMarkup, parseInlineMarkup } = await import("../agent/lib/formats/word/text");
  const { markdownToBlocks } = await import("../agent/lib/formats/word/markdown");
  const search = (await import("../agent/tools/word_search")).default as any;
  const { DocumentStore } = await import("../agent/lib/document-store");
  const ctx = { abortSignal: new AbortController().signal } as any;
  const fresh = async () => structuredClone((await readDocx(sample)).blocks);
  const textOf = (blocks: Block[], id: string) => paraText(blocks.find((b) => b.id === id) as Para);

  it("rejects patterns that match nothing, and inserts literal replacements as written", async () => {
    const state = await fresh();
    expect(() => applyWordOps(state, [{ kind: "replace", ids: ["b5"], find: "x*", replace: "Q", regex: true }])).toThrow(/空字符串/);
    applyWordOps(state, [{ kind: "replace", ids: ["b5"], find: "华东", replace: "$$5 $&" }]);
    expect(textOf(state, "b5")).toBe("$$5 $&增长最快");
    applyWordOps(state, [{ kind: "replace", ids: ["b5"], find: "(增长)", replace: "[$1]", regex: true }]);
    expect(textOf(state, "b5")).toBe("$$5 $&[增长]最快");
  });

  it("leaves object placeholders alone when replacing", async () => {
    const state = await fresh();
    const before = textOf(state, "b2");
    const ph = /⟦[^⟧]*⟧/.exec(before)![0];
    const inner = ph.slice(1, 2);
    expect(() => applyWordOps(state, [{ kind: "replace", ids: ["b2"], find: inner, replace: "Z" }])).not.toThrow(/占位符/);
    expect(textOf(state, "b2")).toContain(ph);
  });

  it("word_search keeps scanning past empty matches", async () => {
    const docId = (await new DocumentStore().importFile(sample)).id;
    const out = await search.execute(search.inputSchema.parse({ docId, query: "\\d+|\\d*", regex: true }), ctx);
    expect(out.matches.some((m: { id: string }) => m.id === "b2")).toBe(true);
  });

  it("round-trips italic text that ends in a space", () => {
    const para: Para = { type: "p", id: "x", role: "p", runs: [{ t: "斜体 ", m: { italic: true } }, { t: " 正文", m: {} }] };
    const text = inlineMarkup(para);
    expect(text).toBe("*斜体*  正文");
    const units = parseInlineMarkup(text);
    expect(units.map((u) => u.s).join("")).toBe("斜体  正文");
    expect(units.find((u) => u.s === "正")!.italic).toBe(false);
  });

  it("reads single-dash table separators and skips separator-only tables", () => {
    const [t] = markdownToBlocks("| a | b |\n|-|:-:|\n| 1 | - |", "t") as TableBlock[];
    expect(t!.rows).toHaveLength(2);
    expect(paraText(t!.rows[1]!.cells[1]!.paras[0]!)).toBe("-");
    expect(markdownToBlocks("|---|---|", "t")).toEqual([]);
  });
});

describe("manual edits", async () => {
  const { applyWordOps } = await import("../agent/lib/drafts/word-engine");
  const { paraUnits } = await import("../agent/lib/formats/word/text");
  const doc = await readDocx(sample);
  const state = () => [...doc.blocks];
  const texts = (b: Block | undefined) => p(b).runs.filter((r): r is Extract<typeof r, { t: string }> => "t" in r);

  it("changing a few characters keeps the formatting of the rest", () => {
    const s = state();
    const units = paraUnits(p(s[2])).map((u) => ("t" in u && u.t === "本季度收入" ? { ...u, t: "本年度收入" } : u));
    applyWordOps(s, [{ kind: "edit", id: "b2", paras: [units], prefix: "nx_" }]);
    expect(paraText(p(s[2]))).toBe("本年度收入增长 20%，详见官网⟦脚注1⟧。");
    expect(texts(s[2]).find((r) => r.t === "增长 20%")).toMatchObject({ m: { bold: true, color: "FF0000" } });
    expect(texts(s[2]).find((r) => r.t === "官网")?.link).toContain("rIdLink");
  });

  it("formatting from the editor is written as direct formatting", async () => {
    const s = state();
    const units = paraUnits(p(s[2])).map((u) =>
      "t" in u ? (u.t === "本季度收入" ? { ...u, m: { bold: true, underline: true, color: "0000FF", size: 16 } } : u.t === "增长 20%" ? { ...u, m: { color: "FF0000" } } : u) : u,
    );
    applyWordOps(s, [{ kind: "edit", id: "b2", paras: [units], prefix: "nx_" }]);
    expect(texts(s[2]).find((r) => r.t === "本季度收入")?.m).toMatchObject({ bold: true, underline: true, color: "0000FF", size: 16 });
    expect(texts(s[2]).find((r) => r.t === "增长 20%")?.m).toMatchObject({ bold: false, color: "FF0000" });
    const out = await reread(await writeDocx({ base: sample, initial: doc, final: s }));
    const runs = texts(out.blocks[2]);
    expect(runs.find((r) => r.t === "本季度收入")?.m).toMatchObject({ bold: true, underline: true, color: "0000FF", size: 16 });
    expect(runs.find((r) => r.t === "增长 20%")?.m.bold).toBeFalsy();
  });

  it("Enter splits a paragraph: the second part keeps the style, text formatting, link and objects", async () => {
    const s = state();
    const [a, bold] = paraUnits(p(s[2]));
    applyWordOps(s, [
      {
        kind: "edit",
        id: "b2",
        paras: [
          [a!, bold!, { t: "，" }],
          [{ t: "详见官网" }, { inline: "⟦脚注1⟧" }, { t: "。" }],
        ],
        prefix: "nx_",
      },
    ]);
    expect(s.map((b) => b.id).slice(2, 4)).toEqual(["b2", "nx_1"]);
    expect(paraText(p(s[3]))).toBe("详见官网⟦脚注1⟧。");
    expect(p(s[3]).role).toBe("p");
    expect(p(s[3]).o).toBeUndefined();
    expect(texts(s[3]).find((r) => r.t === "官网")?.link).toContain("rIdLink");
    const out = await reread(await writeDocx({ base: sample, initial: doc, final: s }));
    expect(out.blocks.map((b) => (b.type === "p" ? paraText(b) : b.type)).slice(2, 5)).toEqual(["本季度收入增长 20%，", "详见官网⟦脚注1⟧。", "⟦图1⟧"]);
  });

  it("Backspace merges the next paragraph into this one", async () => {
    const s = state();
    applyWordOps(s, [{ kind: "edit", id: "b5", paras: [[...paraUnits(p(s[5])), ...paraUnits(p(s[6]))]], merge: ["b6"], prefix: "nx_" }]);
    expect(s.map((b) => b.id)).not.toContain("b6");
    expect(paraText(p(s[5]))).toBe(paraText(p(doc.blocks[5])) + paraText(p(doc.blocks[6])));
    expect(() => applyWordOps(state(), [{ kind: "edit", id: "b5", paras: [[{ t: "x" }]], merge: ["b8"], prefix: "nx_" }])).toThrow(/不在/);
    const out = await reread(await writeDocx({ base: sample, initial: doc, final: s }));
    expect(out.blocks).toHaveLength(doc.blocks.length - 1);
  });

  it("Enter at the end of a heading starts body text and leaves the heading untouched", async () => {
    const s = state();
    const h1 = s[1];
    applyWordOps(s, [{ kind: "edit", id: "b1", paras: [paraUnits(p(h1)), []], prefix: "nx_" }]);
    expect(s[1]).toBe(h1); // unchanged: written back byte for byte, bookmark included
    expect(p(s[2])).toMatchObject({ id: "nx_1", role: "p", runs: [] });
    const out = await reread(await writeDocx({ base: sample, initial: doc, final: s }));
    expect(p(out.blocks[1]).runs.filter((r) => "marker" in r)).toHaveLength(2);
    expect(p(out.blocks[2])).toMatchObject({ role: "p" });
    expect(paraText(p(out.blocks[2]))).toBe("");
  });

  it("deleting an object is allowed; unchanged content is a no-op", () => {
    const s = state();
    applyWordOps(s, [{ kind: "edit", id: "b2", paras: [[{ t: "本季度收入增长 20%。" }]], prefix: "nx_" }]);
    expect(paraText(p(s[2]))).toBe("本季度收入增长 20%。");
    const t = state();
    expect(applyWordOps(t, [{ kind: "edit", id: "b3", paras: [paraUnits(p(t[3]))], prefix: "nx_" }])[0]).toMatch(/没有变化/);
    expect(t[3]).toBe(doc.blocks[3]);
  });

  it("edits a table cell, adding a paragraph", () => {
    const s = state();
    applyWordOps(s, [{ kind: "edit", id: "b7", cell: { r: 1, c: 0 }, paras: [[{ t: "华东" }], [{ t: "（含上海）" }]], prefix: "nx_" }]);
    const paras = (s[7] as TableBlock).rows[1]!.cells[0]!.paras;
    expect(paras.map((x) => paraText(x))).toEqual(["华东", "（含上海）"]);
    expect(paras[0]).toBe((doc.blocks[7] as TableBlock).rows[1]!.cells[0]!.paras[0]);
    expect(paras[1]!.id).toBe("nx_1");
    expect(paras[1]!.o).toBeUndefined();
  });

  it("locked paragraphs can't be edited", () => {
    const s = state();
    s[2] = { ...p(s[2]), locked: "是目录的一部分" };
    expect(() => applyWordOps(s, [{ kind: "edit", id: "b2", paras: [[{ t: "x" }]], prefix: "nx_" }])).toThrow(/目录/);
  });

  it("text typed into a paragraph left empty keeps the formatting of the text before it, also after a save", async () => {
    const s = state();
    const [a, bold] = paraUnits(p(s[2]));
    applyWordOps(s, [{ kind: "edit", id: "b2", paras: [[a!, bold!], []], prefix: "nx_" }]);
    expect(p(s[3]).mark).toMatchObject({ t: "", m: { bold: true, color: "FF0000" } });
    // Written as the paragraph mark's formatting, read back from it.
    const out = await reread(await writeDocx({ base: sample, initial: doc, final: s }));
    expect(p(out.blocks[3]).mark?.m).toMatchObject({ bold: true, color: "FF0000" });
    // The editor starts with the mark's formatting: typed text gets the run properties.
    const t = [...out.blocks];
    applyWordOps(t, [{ kind: "edit", id: "b3", paras: [[{ t: "新", m: { bold: true, color: "FF0000" } }]], prefix: "ny_" }]);
    expect(texts(t[3])[0]).toMatchObject({ t: "新", m: { bold: true, color: "FF0000" } });
    expect(texts(t[3])[0]!.rPr).toContain("FF0000");
  });

  it("a paragraph emptied by hand keeps its text's formatting; Enter at the start too", () => {
    const s = state();
    applyWordOps(s, [{ kind: "edit", id: "b2", paras: [[{ inline: "⟦脚注1⟧" }]], prefix: "nx_" }]);
    expect(p(s[2]).mark).toBeDefined();
    const t = state();
    applyWordOps(t, [{ kind: "edit", id: "b2", paras: [[], paraUnits(p(t[2]))], prefix: "nx_" }]);
    expect(p(t[2])).toMatchObject({ runs: [], propsChanged: true, mark: { t: "" } });
  });

  it("merging into a paragraph and splitting it again keeps the merged one's section break", () => {
    const sect = "<w:sectPr><w:pgSz w:w=\"11906\"/></w:sectPr>";
    const s: Block[] = [
      { type: "p", id: "b0", o: 0, role: "p", runs: [{ t: "甲", m: {} }] },
      { type: "p", id: "b1", o: 1, role: "p", pPr: `<w:pPr>${sect}</w:pPr>`, runs: [{ t: "乙", m: {} }] },
    ];
    applyWordOps(s, [{ kind: "edit", id: "b0", paras: [[{ t: "甲" }], [{ t: "乙" }]], merge: ["b1"], prefix: "nx_" }]);
    expect(s.map((b) => b.id)).toEqual(["b0", "nx_1"]);
    expect(p(s[0]).pPr ?? "").not.toContain("sectPr");
    expect(p(s[1]).pPr).toContain("pgSz");
  });

  it("edits made on block ids from before a save are translated", async () => {
    const { renameWordOp, renameBlockId } = await import("../agent/lib/drafts/word-ops");
    const maps: import("../agent/lib/drafts/word-ops").WordRenames[] = [{ nx_1: "b10", b10: "b11" }, { b11: "b12" }];
    expect(renameBlockId("b10", maps)).toBe("b12");
    expect(renameBlockId("nx_1", maps)).toBe("b10");
    expect(renameBlockId("b3", maps)).toBe("b3");
    expect(renameWordOp({ kind: "edit", id: "b9", paras: [[]], merge: ["nx_1"], prefix: "p_" }, maps)).toMatchObject({ id: "b9", merge: ["b10"] });
    expect(renameWordOp({ kind: "insert", after: "b10", markdown: "", prefix: "p_" }, maps.slice(1))).toMatchObject({ after: "b10" });
    expect(renameWordOp({ kind: "delete", ids: ["b10"] }, [null])).toBeNull();
  });

  it("Enter at the end of a paragraph that ends a section moves the section break to the new paragraph", () => {
    const s = state();
    const sect = '<w:sectPr><w:pgSz w:w="16838" w:h="11906" w:orient="landscape"/></w:sectPr>';
    s[3] = { ...p(s[3]), pPr: `<w:pPr><w:jc w:val="left"/>${sect}</w:pPr>` };
    applyWordOps(s, [{ kind: "edit", id: "b3", paras: [paraUnits(p(s[3])), []], prefix: "nx_" }]);
    expect(p(s[3]).pPr).not.toContain("sectPr");
    expect(p(s[3]).runs).toEqual(p(doc.blocks[3]).runs);
    expect(p(s[4]).id).toBe("nx_1");
    expect(p(s[4]).pPr?.match(/<w:sectPr/g)).toHaveLength(1);
  });

  it("an empty insert adds one empty paragraph", () => {
    const s = state();
    applyWordOps(s, [{ kind: "insert", after: "b2", markdown: "", prefix: "nx_" }]);
    expect(p(s[3])).toMatchObject({ id: "nx_0", role: "p", runs: [] });
  });
});
