// Regression tests for the 2026-12 product inspection fixes: AutoFilter criteria of other kinds,
// Word replace formatting / matching, lone asterisks, long paragraphs.
import { writeFile } from "node:fs/promises";
import path from "node:path";
import { describe, expect, it } from "vitest";
import { tmpDir } from "./helpers";

const dir = await tmpDir();
process.env.DOC_STUDIO_WORKSPACE = path.join(dir, "ws");

const ExcelJS = (await import("exceljs")).default;
const JSZip = (await import("jszip")).default;
const { DocumentStore } = await import("../agent/lib/document-store");
const { drafts } = await import("../agent/lib/excel-context");
const { openDocx, parseDocx } = await import("../agent/lib/formats/word/read");
const { emptyDocx } = await import("../agent/lib/formats/word/template");
const { paraText } = await import("../agent/lib/formats/word/model");
const { formatBlock, parseInlineMarkup } = await import("../agent/lib/formats/word/text");
const { applyWordOps } = await import("../agent/lib/drafts/word-engine");
type Para = import("../agent/lib/formats/word/model").Para;

let n = 0;

describe("AutoFilter criteria the app doesn't evaluate", () => {
  const AF =
    `<autoFilter ref="A1:C4"><filterColumn colId="1"><customFilters><customFilter operator="greaterThan" val="100"/></customFilters></filterColumn>` +
    `<filterColumn colId="2"><filters><dateGroupItem year="2024" month="1" dateTimeGrouping="month"/></filters></filterColumn></autoFilter>`;

  async function importFiltered(): Promise<string> {
    const wb = new ExcelJS.Workbook();
    const ws = wb.addWorksheet("S");
    ws.addRows([
      ["名称", "金额", "日期"],
      ["a", 50, new Date(Date.UTC(2024, 0, 3))],
      ["b", 150, new Date(Date.UTC(2024, 1, 3))],
      ["c", 250, new Date(Date.UTC(2024, 0, 9))],
    ]);
    ws.autoFilter = "A1:C4";
    // Hidden by the filter: a (50 ≤ 100), b (February).
    ws.getRow(2).hidden = true;
    ws.getRow(3).hidden = true;
    const z = await JSZip.loadAsync(await wb.xlsx.writeBuffer());
    const sheet = await z.file("xl/worksheets/sheet1.xml")!.async("string");
    z.file("xl/worksheets/sheet1.xml", sheet.replace(/<autoFilter ref="A1:C4"\/>/, AF));
    const f = path.join(dir, `filter-${n++}.xlsx`);
    await writeFile(f, await z.generateAsync({ type: "nodebuffer" }));
    return (await new DocumentStore().importFile(f)).id;
  }
  async function autoFilterXml(docId: string) {
    const s = new DocumentStore();
    const { readFile } = await import("node:fs/promises");
    const z = await JSZip.loadAsync(await readFile(s.filePath(await s.get(docId))));
    return /<autoFilter\b[^>]*?(?:\/>|>[\s\S]*?<\/autoFilter>)/.exec(await z.file("xl/worksheets/sheet1.xml")!.async("string"))?.[0];
  }

  it("keeps number and date criteria through an edit", async () => {
    const docId = await importFiltered();
    await drafts().addEntry(docId, { author: "user", label: "x", ops: [{ kind: "setCells", sheet: "S", cells: [{ r: 3, c: 0, v: "C" }] }] });
    await drafts().save(docId);
    const xml = await autoFilterXml(docId);
    expect(xml).toContain('<customFilter operator="greaterThan" val="100"/>');
    expect(xml).toContain('<dateGroupItem year="2024" month="1" dateTimeGrouping="month"/>');
  });

  it("filtering another column keeps the rows those criteria hide hidden, and shows the ones passing", async () => {
    const docId = await importFiltered();
    await drafts().addEntry(docId, { author: "user", label: "x", ops: [{ kind: "filter", sheet: "S", col: 0, values: ["b", "c"] }] });
    const pv = await drafts().preview(docId, "S");
    // c passes everything; a and b stay hidden (by the kept criteria / ours).
    expect(pv.hiddenRows).toEqual([1, 2]);
    expect(pv.filter?.kept && Object.keys(pv.filter.kept)).toEqual(["1", "2"]);
    await drafts().save(docId);
    const xml = await autoFilterXml(docId);
    expect(xml).toMatch(/<filterColumn colId="0"><filters><filter val="b"\/><filter val="c"\/><\/filters><\/filterColumn>/);
    expect(xml).toContain("customFilter");
  });
});

// ---- Word

const P = (inner: string) => `<w:p>${inner}</w:p>`;
const R = (text: string, rPr = "") => `<w:r>${rPr ? `<w:rPr>${rPr}</w:rPr>` : ""}<w:t xml:space="preserve">${text}</w:t></w:r>`;
async function blocks(bodyXml: string, rels = "") {
  const file = path.join(dir, `w${n++}.docx`);
  await writeFile(file, await emptyDocx({ bodyXml }));
  if (rels) {
    const z = await JSZip.loadAsync(await import("node:fs/promises").then((fs) => fs.readFile(file)));
    const p = "word/_rels/document.xml.rels";
    z.file(p, (await z.file(p)!.async("string")).replace("</Relationships>", `${rels}</Relationships>`));
    await writeFile(file, await z.generateAsync({ type: "nodebuffer" }));
  }
  return (await parseDocx(await openDocx(file))).blocks;
}
const runs = (b: unknown) => (b as Para).runs.map((r) => ({ t: (r as { t: string }).t, m: (r as { m: object }).m, link: Boolean((r as { link?: string }).link) }));

describe("Word: replaced text", () => {
  it("takes the formatting of the text it replaces, and stays in the link it replaces", async () => {
    const rel = `<Relationship Id="rIdL" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink" Target="https://a.com" TargetMode="External"/>`;
    const state = await blocks(
      P(R("价格：") + R("100元", `<w:color w:val="FF0000"/>`)) + P(R("详见") + `<w:hyperlink r:id="rIdL">${R("官网", `<w:rStyle w:val="Hyperlink"/>`)}</w:hyperlink>` + R("。")),
      rel,
    );
    applyWordOps(state, [
      { kind: "replace", ids: ["b0"], find: "100", replace: "200" },
      { kind: "replace", ids: ["b1"], find: "官网", replace: "网站" },
    ]);
    expect(runs(state[0])).toEqual([
      { t: "价格：", m: {}, link: false },
      { t: "200元", m: { color: "FF0000" }, link: false },
    ]);
    expect(runs(state[1]).map((r) => [r.t, r.link])).toEqual([
      ["详见", false],
      ["网站", true],
      ["。", false],
    ]);
  });

  it("text added after a link is not part of it", async () => {
    const rel = `<Relationship Id="rIdL" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink" Target="https://a.com" TargetMode="External"/>`;
    const state = await blocks(P(`<w:hyperlink r:id="rIdL">${R("官网")}</w:hyperlink>` + R("。")), rel);
    applyWordOps(state, [{ kind: "rewrite", id: "b0", text: "官网首页。" }]);
    expect(runs(state[0]).map((r) => [r.t, r.link])).toEqual([
      ["官网", true],
      ["首页。", false],
    ]);
  });

  it("whole-word, case-sensitive matching leaves longer words alone", async () => {
    const state = await blocks(P(R("AI 助手会发送 email 到 Shanghai。Word 文档的 password 字段，word 小写。")));
    applyWordOps(state, [
      { kind: "format", ids: ["b0"], find: "AI", caseSensitive: true, wholeWord: true, marks: { bold: true } },
      { kind: "replace", ids: ["b0"], find: "Word", replace: "文档", caseSensitive: true, wholeWord: true },
    ]);
    expect(paraText(state[0] as Para)).toBe("AI 助手会发送 email 到 Shanghai。文档 文档的 password 字段，word 小写。");
    expect(runs(state[0]).filter((r) => (r.m as { bold?: boolean }).bold).map((r) => r.t)).toEqual(["AI"]);
  });

  it("ops made before (without the flags) still match as they did", async () => {
    const state = await blocks(P(R("Word word")));
    applyWordOps(state, [{ kind: "replace", ids: ["b0"], find: "word", replace: "W" }]);
    expect(paraText(state[0] as Para)).toBe("W W");
  });
});

describe("Word: asterisks", () => {
  const text = (s: string) => parseInlineMarkup(s).map((u) => (u.italic ? `<${u.s}>` : u.s)).join("");
  it("a lone asterisk is literal; pairs are still italics", () => {
    expect(text("总价=单价*数量")).toBe("总价=单价*数量");
    expect(text("*注：以上数据未经审计")).toBe("*注：以上数据未经审计");
    expect(text("面积 = 长*宽")).toBe("面积 = 长*宽");
    expect(text("这是*斜体*文字")).toBe("这是<斜><体>文字");
    expect(parseInlineMarkup("**粗**和*斜").map((u) => (u.bold ? `[${u.s}]` : u.s)).join("")).toBe("[粗]和*斜");
  });
});

describe("Word: long paragraphs", () => {
  it("say how to read the whole paragraph, and show it whole when asked", async () => {
    const long = "甲".repeat(4100) + "结尾条款";
    const [b] = await blocks(P(R(long)));
    const clipped = formatBlock(b!);
    expect(clipped).toContain("已截断");
    expect(clipped).toContain("只读 b0");
    expect(formatBlock(b!, undefined, Infinity)).toContain("结尾条款");
  });
});
