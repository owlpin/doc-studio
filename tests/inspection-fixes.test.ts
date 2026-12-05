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

// ---- second batch: what ExcelJS's rewrite lost or left behind

async function importPatched(build: (wb: import("exceljs").Workbook) => void, patch: (files: Map<string, string>) => void = () => {}): Promise<string> {
  const wb = new ExcelJS.Workbook();
  build(wb);
  const z = await JSZip.loadAsync(await wb.xlsx.writeBuffer());
  const files = new Map<string, string>();
  for (const name of Object.keys(z.files)) if (name.endsWith(".xml") || name.endsWith(".rels")) files.set(name, await z.file(name)!.async("string"));
  patch(files);
  for (const [name, text] of files) z.file(name, text);
  const f = path.join(dir, `patched-${n++}.xlsx`);
  await writeFile(f, await z.generateAsync({ type: "nodebuffer" }));
  return (await new DocumentStore().importFile(f)).id;
}
async function savedFiles(docId: string) {
  const s = new DocumentStore();
  const { readFile } = await import("node:fs/promises");
  return JSZip.loadAsync(await readFile(s.filePath(await s.get(docId))));
}
const sheetXml = async (docId: string, n = 1) => (await savedFiles(docId)).file(`xl/worksheets/sheet${n}.xml`)!.async("string");
const edit = (docId: string, ops: any[]) => drafts().addEntry(docId, { author: "user", label: "x", ops });

describe("array formulas", () => {
  const build = (wb: import("exceljs").Workbook) => {
    const ws = wb.addWorksheet("S");
    ws.addRows([["a", "b"], [1, 2], [3, 4], [5, 6]]);
  };
  const patch = (files: Map<string, string>) => {
    const p = "xl/worksheets/sheet1.xml";
    files.set(
      p,
      files.get(p)!.replace(
        "</sheetData>",
        `<row r="6"><c r="D6"><f t="array" ref="D6">SUM(A2:A4*B2:B4)</f><v>44</v></c></row>` +
          `<row r="7"><c r="D7"><f t="array" ref="D7:D9">A2:A4*2</f><v>2</v></c></row><row r="8"><c r="D8"><v>6</v></c></row><row r="9"><c r="D9"><v>10</v></c></row></sheetData>`,
      ),
    );
  };

  it("stay array formulas (with their value) when an input changes", async () => {
    const docId = await importPatched(build, patch);
    await edit(docId, [{ kind: "setCells", sheet: "S", cells: [{ r: 1, c: 0, v: 10 }] }]);
    const pv = await drafts().preview(docId, "S");
    expect(pv.rows[5]![3]).toBe(44); // kept: the draft doesn't compute arrays
    await drafts().save(docId);
    const xml = await sheetXml(docId);
    expect(xml).toMatch(/<c r="D6"[^>]*><f t="array" ref="D6">SUM\(A2:A4\*B2:B4\)<\/f>/);
    expect(xml).toMatch(/<c r="D7"[^>]*><f t="array" ref="D7:D9">A2:A4\*2<\/f>/);
  });

  it("move with inserted rows, references and range too", async () => {
    const docId = await importPatched(build, patch);
    await edit(docId, [{ kind: "insertRows", sheet: "S", at: 0, count: 1 }]);
    await drafts().save(docId);
    const xml = await sheetXml(docId);
    expect(xml).toMatch(/<c r="D7"[^>]*><f t="array" ref="D7">SUM\(A3:A5\*B3:B5\)<\/f>/);
    expect(xml).toMatch(/<c r="D8"[^>]*><f t="array" ref="D8:D10">A3:A5\*2<\/f>/);
  });
});

describe("rules kept from the file follow rows and sheets", () => {
  it("a dropdown's source and a formula rule move with inserted rows", async () => {
    const docId = await importPatched((wb) => {
      const ws = wb.addWorksheet("S");
      ws.addRows([["状态", null, null, null, "选项"], ["完成", null, null, null, "完成"], ["待办", null, null, null, "取消"], [null, null, null, null, "待办"]]);
      (ws as any).dataValidations.add("A2:A4", { type: "list", allowBlank: true, formulae: ["$E$2:$E$4"] });
      ws.addConditionalFormatting({ ref: "A2:A4", rules: [{ priority: 1, type: "expression", formulae: ['$A2="完成"'], style: { font: { color: { theme: 4 } } } } as any] });
    });
    await edit(docId, [{ kind: "insertRows", sheet: "S", at: 0, count: 2 }]);
    await drafts().save(docId);
    const xml = await sheetXml(docId);
    expect(xml).toMatch(/sqref="A4:A6"><formula1>\$E\$4:\$E\$6<\/formula1>/);
    expect(xml).toMatch(/<conditionalFormatting sqref="A4:A6">[\s\S]*?<formula>\$A4=&quot;完成&quot;<\/formula>/);
  });

  it("a renamed sheet is renamed in their formulas", async () => {
    const docId = await importPatched((wb) => {
      wb.addWorksheet("S").addRows([["x"], ["a"]]);
      wb.addWorksheet("参数").addRows([["甲"], ["乙"]]);
      (wb.getWorksheet("S") as any).dataValidations.add("A2:A3", { type: "list", allowBlank: true, formulae: ["参数!$A$1:$A$2"] });
    });
    await edit(docId, [{ kind: "renameSheet", sheet: "参数", name: "设置" }]);
    await drafts().save(docId);
    expect(await sheetXml(docId)).toContain("<formula1>设置!$A$1:$A$2</formula1>");
  });
});

describe("Excel tables follow inserted and deleted rows / columns", () => {
  const build = (wb: import("exceljs").Workbook) =>
    wb.addWorksheet("S").addTable({ name: "T1", ref: "A1", headerRow: true, columns: [{ name: "名称" }, { name: "金额" }], rows: [["a", 1], ["b", 2], ["c", 3]] });
  const tableXml = async (docId: string) => (await savedFiles(docId)).file("xl/tables/table1.xml")!.async("string");

  it("rows", async () => {
    const docId = await importPatched(build);
    await edit(docId, [{ kind: "insertRows", sheet: "S", at: 0, count: 2 }]);
    await drafts().save(docId);
    expect(await tableXml(docId)).toMatch(/ ref="A3:B6"[\s\S]*<autoFilter ref="A3:B6"/);
    const d2 = await importPatched(build);
    await edit(d2, [{ kind: "deleteRows", sheet: "S", at: 1, count: 2 }]);
    await drafts().save(d2);
    expect(await tableXml(d2)).toContain(' ref="A1:B2"');
  });

  it("columns: an inserted one gets a name, in its header cell too", async () => {
    const docId = await importPatched(build);
    await edit(docId, [{ kind: "insertCols", sheet: "S", at: 1, count: 1 }]);
    await drafts().save(docId);
    const xml = await tableXml(docId);
    expect(xml).toContain(' ref="A1:C4"');
    expect([...xml.matchAll(/<tableColumn [^>]*name="([^"]+)"/g)].map((m) => m[1])).toEqual(["名称", "列2", "金额"]);
    expect((await drafts().preview(docId, "S")).rows[0]).toEqual(["名称", "列2", "金额"]);
  });
});

describe("text boxes, newer data validations and sparklines survive a save", () => {
  it("are carried over from the file", async () => {
    const X14 =
      `<extLst><ext uri="{CCE6A557-97BC-4b89-ADB6-D9C93CAAB3DF}" xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main">` +
      `<x14:dataValidations count="1" xmlns:xm="http://schemas.microsoft.com/office/excel/2006/main"><x14:dataValidation type="list" allowBlank="1">` +
      `<x14:formula1><xm:f>列表!$A$1:$A$3</xm:f></x14:formula1><xm:sqref>A2:A9</xm:sqref></x14:dataValidation></x14:dataValidations></ext></extLst>`;
    const DRAWING =
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">` +
      `<xdr:twoCellAnchor><xdr:from><xdr:col>3</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>1</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from><xdr:to><xdr:col>6</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>4</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to>` +
      `<xdr:sp macro="" textlink=""><xdr:nvSpPr><xdr:cNvPr id="2" name="文本框 1"/><xdr:cNvSpPr txBox="1"/></xdr:nvSpPr><xdr:spPr><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></xdr:spPr>` +
      `<xdr:txBody><a:bodyPr/><a:p><a:r><a:t>审批意见：同意</a:t></a:r></a:p></xdr:txBody></xdr:sp><xdr:clientData/></xdr:twoCellAnchor></xdr:wsDr>`;
    const docId = await importPatched(
      (wb) => {
        wb.addWorksheet("S").addRows([["x"], ["a"]]);
        wb.addWorksheet("列表").addRows([["甲"], ["乙"], ["丙"]]);
      },
      (files) => {
        const p = "xl/worksheets/sheet1.xml";
        files.set(p, files.get(p)!.replace("</worksheet>", `<drawing r:id="rIdD"/>${X14}</worksheet>`));
        files.set(
          "xl/worksheets/_rels/sheet1.xml.rels",
          `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rIdD" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing" Target="../drawings/drawing1.xml"/></Relationships>`,
        );
        files.set("xl/drawings/drawing1.xml", DRAWING);
        files.set(
          "[Content_Types].xml",
          files.get("[Content_Types].xml")!.replace("</Types>", `<Override PartName="/xl/drawings/drawing1.xml" ContentType="application/vnd.openxmlformats-officedocument.drawing+xml"/></Types>`),
        );
      },
    );
    await edit(docId, [{ kind: "setCells", sheet: "S", cells: [{ r: 1, c: 0, v: "b" }] }]);
    await drafts().save(docId);
    const z = await savedFiles(docId);
    const drawings = Object.keys(z.files).filter((f) => /xl\/drawings\/drawing\d+\.xml$/.test(f));
    expect(drawings).toHaveLength(1);
    expect(await z.file(drawings[0]!)!.async("string")).toContain("审批意见：同意");
    expect(await sheetXml(docId)).toContain("<xm:f>列表!$A$1:$A$3</xm:f>");
  });
});

// ---- third batch

describe("Word: cells, .doc tabs, tables of contents, numbered headings", () => {
  it("a cell whose own text has ⟦…⟧ or ↵ can be rewritten", async () => {
    const tc = (t: string) => `<w:tc><w:p>${R(t)}</w:p></w:tc>`;
    const state = await blocks(`<w:tbl><w:tblGrid><w:gridCol/><w:gridCol/></w:tblGrid><w:tr>${tc("尊敬的⟦姓名⟧")}${tc("A↵B")}</w:tr></w:tbl>`);
    applyWordOps(state, [
      { kind: "cell", id: "b0", r: 0, c: 0, text: "尊敬的⟦姓名⟧先生" },
      { kind: "cell", id: "b0", r: 0, c: 1, text: "A↵B 改了" },
    ]);
    const cells = (state[0] as any).rows[0].cells.map((c: any) => c.paras.map((p: Para) => paraText(p)).join("¶"));
    expect(cells).toEqual(["尊敬的⟦姓名⟧先生", "A↵B 改了"]);
  });

  it("tabs textutil writes in a .doc survive", async () => {
    const { htmlToBlocks } = await import("../agent/lib/formats/word/html");
    const out = await htmlToBlocks(`<html><body><p class="p1">姓名:<span class="Apple-tab-span" style="white-space:pre">\t</span>张三</p></body></html>`);
    expect((out[0] as Para).runs.map((r: any) => r.t).join("")).toBe("姓名:\t张三");
  });

  it("each paragraph of a table of contents shows its own line", async () => {
    const fld = (t: string) => `<w:r><w:fldChar w:fldCharType="${t}"/></w:r>`;
    const body =
      P(fld("begin") + `<w:r><w:instrText>TOC \\o "1-3"</w:instrText></w:r>` + fld("separate") + R("第一章 概述 1")) +
      P(R("第二章 方法 3")) +
      P(R("第三章 结论 5") + fld("end")) +
      P(R("正文"));
    const b = await blocks(body);
    expect(b.slice(0, 2).map((x) => paraText(x as Para))).toEqual(["第一章 概述 1", "第二章 方法 3"]);
    expect(b.slice(0, 3).every((x) => (x as Para).locked)).toBe(true);
  });
});

describe("Word: headings numbered by their style", () => {
  async function numberedHeadings() {
    const { writeDocx } = await import("../agent/lib/formats/word/write");
    const W = `xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"`;
    const zip = await JSZip.loadAsync(
      await emptyDocx({ bodyXml: `<w:p><w:pPr><w:pStyle w:val="Heading1"/></w:pPr>${R("概述")}</w:p><w:p><w:pPr><w:pStyle w:val="Heading1"/></w:pPr>${R("方法")}</w:p>` }),
    );
    const st = await zip.file("word/styles.xml")!.async("string");
    zip.file("word/styles.xml", st.replace(/(<w:style [^>]*w:styleId="Heading1"[^>]*>[\s\S]*?<w:pPr>)/, `$1<w:numPr><w:numId w:val="1"/></w:numPr>`));
    zip.file(
      "word/numbering.xml",
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:numbering ${W}><w:abstractNum w:abstractNumId="0"><w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:pStyle w:val="Heading1"/><w:lvlText w:val="%1"/></w:lvl></w:abstractNum><w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num></w:numbering>`,
    );
    const rels = "word/_rels/document.xml.rels";
    zip.file(rels, (await zip.file(rels)!.async("string")).replace("</Relationships>", `<Relationship Id="rIdN" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/numbering" Target="numbering.xml"/></Relationships>`));
    const buf = await zip.generateAsync({ type: "nodebuffer" });
    return { buf, initial: await parseDocx(await openDocx(buf)), writeDocx };
  }
  const bodyOf = async (buf: Buffer) => (await (await JSZip.loadAsync(buf)).file("word/document.xml")!.async("string")).match(/<w:body>[\s\S]*<\/w:body>/)![0];

  it("a new heading is numbered by the style; a heading made body text loses the number", async () => {
    const { buf, initial, writeDocx } = await numberedHeadings();
    const state = structuredClone(initial.blocks);
    applyWordOps(state, [
      { kind: "style", ids: ["b1"], role: "p" },
      { kind: "insert", after: "b1", markdown: "# 新增章节", prefix: "n_" },
    ]);
    const body = await bodyOf(await writeDocx({ base: buf, initial, final: state }));
    expect(body).not.toContain('<w:numId w:val="0"/>');
    // 方法: body text with no numbering of its own.
    expect(body).toMatch(/<w:p><w:r><w:t xml:space="preserve">方法<\/w:t>/);
    expect(body).toMatch(/<w:pStyle w:val="Heading1"\/><\/w:pPr><w:r><w:t xml:space="preserve">新增章节/);
  });

  it("taking the number off a heading still switches the style's numbering off", async () => {
    const { buf, initial, writeDocx } = await numberedHeadings();
    const state = structuredClone(initial.blocks);
    applyWordOps(state, [{ kind: "style", ids: ["b0"], list: "none" }]);
    expect(await bodyOf(await writeDocx({ base: buf, initial, final: state }))).toContain('<w:numId w:val="0"/>');
  });
});

const { applyOps, initialState, cloneState } = await import("../agent/lib/drafts/engine");
describe("Excel: sorting and transforms stop at a blank row; CSV keeps its format", () => {
  const grid = (rows: any[][]) =>
    cloneState(initialState({ sheets: [{ name: "S", hidden: false, rows, rowCount: rows.length, colCount: 2, merges: [], formulaCount: 0, referencedSheets: [], formulas: [] }], definedNames: [] } as any));

  it("a sort leaves the block below a blank row alone", () => {
    const st = grid([["姓名", "金额"], ["张三", 30], ["李四", 10], [null, null], ["制表人：赵六", null], ["姓名", "金额"], ["甲", 5]]);
    applyOps(st, [{ kind: "sortRows", sheet: "S", col: 1, desc: false } as any]);
    expect(st.sheets[0]!.rows.map((r) => r[0])).toEqual(["姓名", "李四", "张三", null, "制表人：赵六", "姓名", "甲"]);
  });

  it("trimming keeps blank separator rows", () => {
    const st = grid([["姓名", "金额"], ["张三 ", 30], [null, null], ["二组", null]]);
    applyOps(st, [{ kind: "transform", sheet: "S", headerRow: 0, ops: [{ op: "trim" }] } as any]);
    expect(st.sheets[0]!.rows.map((r) => r[0])).toEqual(["姓名", "张三", null, "二组"]);
  });

  it("csvFormatOf reads the separator, line break and BOM", async () => {
    const { csvFormatOf, gridToCsv } = await import("../agent/lib/formats/excel/write");
    const enc = (s: string) => new TextEncoder().encode(s);
    expect(csvFormatOf(enc("name;amount\nA;\"1;5\"\n"))).toEqual({ sep: ";", eol: "\n", bom: false, trailing: true });
    expect(csvFormatOf(enc("﻿a\tb\r\n1\t2"))).toEqual({ sep: "\t", eol: "\r\n", bom: true, trailing: false });
    expect(gridToCsv([["a", "1;5"]], { sep: ";", eol: "\n", bom: false, trailing: true })).toBe('a;"1;5"\n');
  });
});

describe("Excel: row / column groups and column formats follow inserted rows and columns", () => {
  it("moves them", async () => {
    const docId = await importPatched((wb) => {
      const ws = wb.addWorksheet("S");
      ws.addRows([["分类", "金额", "日期"], ["小计", 3, null], ["a", 1, null], ["b", 2, null]]);
      for (const r of [3, 4]) ws.getRow(r).outlineLevel = 1;
      ws.getColumn(3).numFmt = "yyyy-mm-dd";
      ws.getColumn(2).outlineLevel = 1;
    });
    await edit(docId, [
      { kind: "insertRows", sheet: "S", at: 1, count: 1 },
      { kind: "insertCols", sheet: "S", at: 0, count: 1 },
    ]);
    await drafts().save(docId);
    const s = new DocumentStore();
    const wb = new ExcelJS.Workbook();
    await wb.xlsx.readFile(s.filePath(await s.get(docId)));
    const ws = wb.getWorksheet("S")!;
    expect([3, 4, 5].map((r) => ws.getRow(r).outlineLevel ?? 0)).toEqual([0, 1, 1]);
    expect(ws.getColumn(3).outlineLevel).toBe(1);
    expect(ws.getColumn(4).numFmt).toBe("yyyy-mm-dd");
  });
});
