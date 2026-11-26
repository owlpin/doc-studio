import { mkdtemp } from "node:fs/promises";
import os from "node:os";
import path from "node:path";

export async function tmpDir(prefix = "doc-studio-test-") {
  return mkdtemp(path.join(os.tmpdir(), prefix));
}

/** Build a sample sales workbook: title row, header on row 2, dupes, blanks, a formula, a date column, merged title. */
export async function makeSalesXlsx(file: string) {
  const ExcelJS = (await import("exceljs")).default;
  const wb = new ExcelJS.Workbook();
  const ws = wb.addWorksheet("销售");
  ws.addRow(["2026 年销售明细"]);
  ws.mergeCells("A1:F1");
  ws.addRow(["日期", "区域", " 产品 ", "销量", "单价", "金额"]);
  const data: [string, string, string, number | string | null, number][] = [
    ["2026-01-05", "华东", "A 型", 10, 20],
    ["2026-01-06", "华南", "B 型", 5, 30],
    ["2026-01-06", "华南", "B 型", 5, 30], // duplicate
    ["2026-02-01", " 华北 ", "A 型", "1,200", 20], // text number + padded region
    ["2026-02-03", "华东", "C 型", null, 50], // blank qty
  ];
  data.forEach(([d, region, product, qty, price], i) => {
    const r = i + 3;
    const [y, m, dd] = d.split("-").map(Number) as [number, number, number];
    ws.addRow([new Date(Date.UTC(y, m - 1, dd)), region, product, qty, price, { formula: `D${r}*E${r}` }]);
  });
  ws.getColumn(1).numFmt = "yyyy-mm-dd";
  ws.getColumn(1).width = 14;
  const other = wb.addWorksheet("说明");
  other.addRow(["这是说明页"]);
  other.getCell("A1").font = { bold: true, color: { argb: "FFFF0000" } };
  await wb.xlsx.writeFile(file);
}

/** 1×1 transparent PNG. */
export const TINY_PNG = Buffer.from(
  "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNkYPhfDwAChwGA60e6kgAAAABJRU5ErkJggg==",
  "base64",
);

const DRAWING = `<w:drawing><wp:inline xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" distT="0" distB="0" distL="0" distR="0"><wp:extent cx="952500" cy="952500"/><wp:docPr id="1" name="图片 1"/><a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:nvPicPr><pic:cNvPr id="1" name="a.png"/><pic:cNvPicPr/></pic:nvPicPr><pic:blipFill><a:blip r:embed="rIdImg"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill><pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="952500" cy="952500"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing>`;

/**
 * A report-like .docx exercising what the Word model must keep: title/headings, direct run
 * formatting, a hyperlink, a footnote, an image, a numbered list, a table, a PAGE field,
 * tracked changes, a bookmark, a header part.
 */
export async function makeSampleDocx(file: string) {
  const { writeFile } = await import("node:fs/promises");
  const { emptyDocx } = await import("../agent/lib/formats/word/template");
  const JSZip = (await import("jszip")).default;
  const body = [
    `<w:p><w:pPr><w:pStyle w:val="Title"/></w:pPr><w:r><w:t>季度报告</w:t></w:r></w:p>`,
    `<w:p><w:pPr><w:pStyle w:val="Heading1"/></w:pPr><w:bookmarkStart w:id="0" w:name="_Toc1"/><w:r><w:t>一、概述</w:t></w:r><w:bookmarkEnd w:id="0"/></w:p>`,
    `<w:p w:rsidR="00AB12CD"><w:r><w:t xml:space="preserve">本季度收入</w:t></w:r><w:r><w:rPr><w:b/><w:color w:val="FF0000"/></w:rPr><w:t>增长 20%</w:t></w:r><w:r><w:t>，详见</w:t></w:r><w:hyperlink r:id="rIdLink" w:history="1"><w:r><w:rPr><w:u w:val="single"/></w:rPr><w:t>官网</w:t></w:r></w:hyperlink><w:r><w:footnoteReference w:id="1"/></w:r><w:r><w:t>。</w:t></w:r></w:p>`,
    `<w:p><w:pPr><w:jc w:val="center"/></w:pPr><w:r>${DRAWING}</w:r></w:p>`,
    `<w:p><w:pPr><w:pStyle w:val="Heading1"/></w:pPr><w:r><w:t>二、重点</w:t></w:r></w:p>`,
    `<w:p><w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr></w:pPr><w:r><w:t>华东增长最快</w:t></w:r></w:p>`,
    `<w:p><w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr></w:pPr><w:r><w:t>华南持平</w:t></w:r></w:p>`,
    `<w:tbl><w:tblPr><w:tblStyle w:val="TableGrid"/><w:tblW w:w="0" w:type="auto"/></w:tblPr><w:tblGrid><w:gridCol w:w="4000"/><w:gridCol w:w="4000"/></w:tblGrid><w:tr><w:tc><w:tcPr><w:tcW w:w="4000" w:type="dxa"/></w:tcPr><w:p><w:r><w:rPr><w:b/></w:rPr><w:t>区域</w:t></w:r></w:p></w:tc><w:tc><w:tcPr><w:tcW w:w="4000" w:type="dxa"/></w:tcPr><w:p><w:r><w:rPr><w:b/></w:rPr><w:t>收入</w:t></w:r></w:p></w:tc></w:tr><w:tr><w:tc><w:tcPr><w:tcW w:w="4000" w:type="dxa"/></w:tcPr><w:p><w:r><w:t>华东</w:t></w:r></w:p></w:tc><w:tc><w:tcPr><w:tcW w:w="4000" w:type="dxa"/></w:tcPr><w:p><w:r><w:t>120</w:t></w:r></w:p></w:tc></w:tr></w:tbl>`,
    `<w:p><w:r><w:t xml:space="preserve">页码：</w:t></w:r><w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve"> PAGE </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>1</w:t></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r></w:p>`,
    `<w:p><w:ins w:id="5" w:author="a" w:date="2026-01-01T00:00:00Z"><w:r><w:t>新增的</w:t></w:r></w:ins><w:del w:id="6" w:author="a" w:date="2026-01-01T00:00:00Z"><w:r><w:delText>删掉的</w:delText></w:r></w:del><w:r><w:t>文字</w:t></w:r></w:p>`,
  ].join("");
  const zip = await JSZip.loadAsync(await emptyDocx({ title: "季度报告", bodyXml: body }));
  const W = `xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"`;
  zip.file("word/media/image1.png", TINY_PNG);
  zip.file("word/header1.xml", `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<w:hdr ${W}><w:p><w:r><w:t>机密</w:t></w:r></w:p></w:hdr>`);
  zip.file(
    "word/footnotes.xml",
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<w:footnotes ${W}><w:footnote w:type="separator" w:id="-1"><w:p><w:r><w:separator/></w:r></w:p></w:footnote><w:footnote w:type="continuationSeparator" w:id="0"><w:p><w:r><w:continuationSeparator/></w:r></w:p></w:footnote><w:footnote w:id="1"><w:p><w:r><w:footnoteRef/></w:r><w:r><w:t>数据来源：财务部</w:t></w:r></w:p></w:footnote></w:footnotes>`,
  );
  zip.file(
    "word/numbering.xml",
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<w:numbering ${W}><w:abstractNum w:abstractNumId="0"><w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText w:val="%1."/><w:lvlJc w:val="left"/></w:lvl></w:abstractNum><w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num></w:numbering>`,
  );
  const rels = (await zip.file("word/_rels/document.xml.rels")!.async("string")).replace(
    "</Relationships>",
    `<Relationship Id="rIdImg" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/image1.png"/>` +
      `<Relationship Id="rIdLink" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink" Target="https://example.com" TargetMode="External"/>` +
      `<Relationship Id="rIdHdr" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/header" Target="header1.xml"/>` +
      `<Relationship Id="rIdFn" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/footnotes" Target="footnotes.xml"/>` +
      `<Relationship Id="rIdNum" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/numbering" Target="numbering.xml"/></Relationships>`,
  );
  zip.file("word/_rels/document.xml.rels", rels);
  const ct = (await zip.file("[Content_Types].xml")!.async("string")).replace(
    "</Types>",
    `<Override PartName="/word/header1.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml"/>` +
      `<Override PartName="/word/footnotes.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.footnotes+xml"/>` +
      `<Override PartName="/word/numbering.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.numbering+xml"/></Types>`,
  );
  zip.file("[Content_Types].xml", ct);
  const doc = (await zip.file("word/document.xml")!.async("string")).replace(
    "<w:sectPr>",
    `<w:sectPr><w:headerReference w:type="default" r:id="rIdHdr"/>`,
  );
  zip.file("word/document.xml", doc);
  await writeFile(file, await zip.generateAsync({ type: "nodebuffer", compression: "DEFLATE" }));
}
