import { writeFile } from "node:fs/promises";
import path from "node:path";
import { describe, expect, it } from "vitest";
import { tmpDir } from "./helpers";

const dir = await tmpDir();
process.env.DOC_STUDIO_WORKSPACE = path.join(dir, "ws");

const { openDocx, parseDocx } = await import("../agent/lib/formats/word/read");
const { writeDocx } = await import("../agent/lib/formats/word/write");
const { emptyDocx } = await import("../agent/lib/formats/word/template");
const { paraUnits, urlLinkKey, linkHref } = await import("../agent/lib/formats/word/text");
const { applyWordOps } = await import("../agent/lib/drafts/word-engine");
const JSZip = (await import("jszip")).default;
type Para = import("../agent/lib/formats/word/model").Para;
type TextRun = import("../agent/lib/formats/word/model").TextRun;

const R_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const run = (t: string, rPr = "") => `<w:r>${rPr ? `<w:rPr>${rPr}</w:rPr>` : ""}<w:t xml:space="preserve">${t}</w:t></w:r>`;

let n = 0;
/** A document whose body is `bodyXml`, with an external hyperlink relationship rIdLink -> https://a.example/. */
async function docx(bodyXml: string): Promise<string> {
  const zip = await JSZip.loadAsync(await emptyDocx({ bodyXml }));
  const relsPath = "word/_rels/document.xml.rels";
  const rels = (await zip.file(relsPath)!.async("string")).replace(
    "</Relationships>",
    `<Relationship Id="rIdLink" Type="${R_NS}/hyperlink" Target="https://a.example/" TargetMode="External"/></Relationships>`,
  );
  zip.file(relsPath, rels);
  const file = path.join(dir, `lf${n++}.docx`);
  await writeFile(file, await zip.generateAsync({ type: "nodebuffer" }));
  return file;
}
const parse = async (src: string | Buffer) => parseDocx(await openDocx(src));
const part = async (buf: Buffer, name: string) => (await JSZip.loadAsync(buf)).file(name)!.async("string");
const linked = `<w:p>${run("看")}<w:hyperlink r:id="rIdLink">${run("这里")}</w:hyperlink>${run("。")}</w:p>`;

describe("word links and fonts in manual edits", () => {
  it("reads where a hyperlink goes, and carries the link in edit units", async () => {
    const doc = await parse(await docx(linked));
    const p = doc.blocks[0] as Para;
    const link = p.runs.find((r): r is TextRun => "t" in r && r.t === "这里")!;
    expect(link.href).toBe("https://a.example/");
    expect(paraUnits(p)).toEqual([{ t: "看" }, { t: "这里", l: link.link }, { t: "。" }]);
  });

  it("an edit that links text makes a hyperlink with a relationship of its own", async () => {
    const file = await docx(`<w:p>${run("访问官网了解")}</w:p>`);
    const doc = await parse(file);
    const state = structuredClone(doc.blocks);
    const l = urlLinkKey("https://b.example/");
    applyWordOps(state, [{ kind: "edit", id: "b0", paras: [[{ t: "访问" }, { t: "官网", l, m: { underline: true, color: "0563C1" } }, { t: "了解" }]], prefix: "x", links: true }]);
    const buf = await writeDocx({ base: file, initial: doc, final: state });
    const xml = await part(buf, "word/document.xml");
    const rels = await part(buf, "word/_rels/document.xml.rels");
    const id = /<w:hyperlink [^>]*r:id="(rId\d+)"/.exec(xml)?.[1];
    expect(id).toBeTruthy();
    expect(xml).toMatch(/<w:hyperlink [^>]*>(?:(?!<\/w:hyperlink>).)*官网<\/w:t><\/w:r><\/w:hyperlink><w:r><w:t xml:space="preserve">了解/);
    expect(rels).toContain(`Id="${id}" Type="${R_NS}/hyperlink" Target="https://b.example/" TargetMode="External"`);
    // Read again: the link goes there.
    const back = (await parse(buf)).blocks[0] as Para;
    const run2 = back.runs.find((r): r is TextRun => "t" in r && r.t === "官网")!;
    expect(linkHref(run2.link!, run2.href)).toBe("https://b.example/");
  });

  it("an edit carrying links takes a link off text that has none any more", async () => {
    const file = await docx(linked);
    const doc = await parse(file);
    const state = structuredClone(doc.blocks);
    applyWordOps(state, [{ kind: "edit", id: "b0", paras: [[{ t: "看这里。" }]], prefix: "x", links: true }]);
    const xml = await part(await writeDocx({ base: file, initial: doc, final: state }), "word/document.xml");
    expect(xml).not.toContain("w:hyperlink");
    expect(xml).toContain("这里");
  });

  it("an edit saved before links could be edited keeps the links text had", async () => {
    const file = await docx(linked);
    const doc = await parse(file);
    const state = structuredClone(doc.blocks);
    applyWordOps(state, [{ kind: "edit", id: "b0", paras: [[{ t: "请看这里。" }]], prefix: "x" }]);
    const xml = await part(await writeDocx({ base: file, initial: doc, final: state }), "word/document.xml");
    expect(xml).toMatch(/<w:hyperlink r:id="rIdLink"><w:r><w:t xml:space="preserve">这里<\/w:t><\/w:r><\/w:hyperlink>/);
  });

  it("an edit sets and clears the font", async () => {
    const file = await docx(`<w:p>${run("正文", `<w:rFonts w:ascii="Arial" w:eastAsia="宋体"/>`)}${run("其他")}</w:p>`);
    const doc = await parse(file);
    expect(paraUnits(doc.blocks[0] as Para)).toEqual([{ t: "正文", m: { font: "宋体" } }, { t: "其他" }]);
    const state = structuredClone(doc.blocks);
    applyWordOps(state, [{ kind: "edit", id: "b0", paras: [[{ t: "正文" }, { t: "其他", m: { font: "黑体" } }]], prefix: "x", links: true }]);
    const xml = await part(await writeDocx({ base: file, initial: doc, final: state }), "word/document.xml");
    expect(xml).toContain(`<w:rFonts w:ascii="黑体" w:hAnsi="黑体" w:eastAsia="黑体" w:cs="黑体"/></w:rPr><w:t xml:space="preserve">其他`);
    expect(xml).not.toContain("宋体");
  });

});
