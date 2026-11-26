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
