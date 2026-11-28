import { elements, isW, parseXml, PKG_REL_NS, R_NS, serialize, W_NS, xmldom } from "./xml";

/**
 * Pictures in a document written from scratch: the Markdown carries a marker paragraph (see
 * `imageMarker`), and `embedImages` replaces each marker paragraph with a centered inline picture,
 * adding the PNG under word/media/ and its relationship.
 */

export type DocImage = { key: string; png: Buffer; width: number; height: number; name: string };

/** A paragraph of exactly this text becomes the image `key`. Plain text, so it survives the Markdown pipeline. */
export const imageMarker = (key: string) => `DOCSTUDIO-IMAGE-${key}`;

const WP_NS = "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing";
const A_NS = "http://schemas.openxmlformats.org/drawingml/2006/main";
const PIC_NS = "http://schemas.openxmlformats.org/drawingml/2006/picture";
const IMAGE_REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/image";

/** Text width of the template's A4 page (11906 − 2 × 1800 twips), in EMU. */
const TEXT_WIDTH_EMU = (11906 - 3600) * 635;

const esc = (s: string) => s.replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;").replace(/"/g, "&quot;");

function pictureXml(rid: string, id: number, img: DocImage): string {
  const cx = TEXT_WIDTH_EMU;
  const cy = Math.round((cx * img.height) / img.width);
  const name = esc(img.name);
  return (
    `<w:p xmlns:w="${W_NS}"><w:pPr><w:jc w:val="center"/></w:pPr><w:r><w:drawing>` +
    `<wp:inline xmlns:wp="${WP_NS}" distT="0" distB="0" distL="0" distR="0">` +
    `<wp:extent cx="${cx}" cy="${cy}"/><wp:docPr id="${id}" name="${name}" descr="${name}"/>` +
    `<wp:cNvGraphicFramePr><a:graphicFrameLocks xmlns:a="${A_NS}" noChangeAspect="1"/></wp:cNvGraphicFramePr>` +
    `<a:graphic xmlns:a="${A_NS}"><a:graphicData uri="${PIC_NS}"><pic:pic xmlns:pic="${PIC_NS}">` +
    `<pic:nvPicPr><pic:cNvPr id="${id}" name="${name}"/><pic:cNvPicPr/></pic:nvPicPr>` +
    `<pic:blipFill><a:blip xmlns:r="${R_NS}" r:embed="${rid}"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill>` +
    `<pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="${cx}" cy="${cy}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr>` +
    `</pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r></w:p>`
  );
}

/** Replace marker paragraphs in a .docx with the images; markers without an image are removed. */
export async function embedImages(docx: Buffer, images: DocImage[]): Promise<Buffer> {
  const JSZip = (await import("jszip")).default;
  const x = await xmldom();
  const zip = await JSZip.loadAsync(docx);
  const dom = parseXml(x, await zip.file("word/document.xml")!.async("string"));
  const relsPath = "word/_rels/document.xml.rels";
  const rels = parseXml(x, (await zip.file(relsPath)?.async("string")) ?? `<Relationships xmlns="${PKG_REL_NS}"/>`);
  const relIds = new Set(Array.from(rels.getElementsByTagName("Relationship") as unknown as ArrayLike<Element>).map((r) => r.getAttribute("Id")));
  const byKey = new Map(images.map((i) => [imageMarker(i.key), i]));

  const body = dom.getElementsByTagNameNS(W_NS, "body")[0]!;
  let n = 0;
  for (const p of elements(body)) {
    if (!isW(p, "p")) continue;
    const text = Array.from(p.getElementsByTagNameNS(W_NS, "t") as unknown as ArrayLike<Element>)
      .map((t) => t.textContent ?? "")
      .join("")
      .trim();
    if (!text.startsWith(imageMarker(""))) continue;
    const img = byKey.get(text);
    if (!img) {
      body.removeChild(p);
      continue;
    }
    n++;
    let r = relIds.size + 1;
    while (relIds.has(`rId${r}`)) r++;
    const rid = `rId${r}`;
    relIds.add(rid);
    const target = `media/docstudio-image${n}.png`;
    zip.file(`word/${target}`, img.png);
    const rel = rels.createElementNS(PKG_REL_NS, "Relationship");
    rel.setAttribute("Id", rid);
    rel.setAttribute("Type", IMAGE_REL);
    rel.setAttribute("Target", target);
    rels.documentElement.appendChild(rel);
    const pic = dom.importNode(parseXml(x, pictureXml(rid, 1000 + n, img)).documentElement, true);
    body.replaceChild(pic, p);
  }

  zip.file("word/document.xml", serialize(x, dom));
  zip.file(relsPath, serialize(x, rels));
  if (n) {
    const ctPath = "[Content_Types].xml";
    const ct = parseXml(x, await zip.file(ctPath)!.async("string"));
    const defaults = Array.from(ct.getElementsByTagName("Default") as unknown as ArrayLike<Element>);
    if (!defaults.some((d) => d.getAttribute("Extension")?.toLowerCase() === "png")) {
      const d = ct.createElementNS(ct.documentElement.namespaceURI, "Default");
      d.setAttribute("Extension", "png");
      d.setAttribute("ContentType", "image/png");
      ct.documentElement.insertBefore(d, ct.documentElement.firstChild);
      zip.file(ctPath, serialize(x, ct));
    }
  }
  return zip.generateAsync({ type: "nodebuffer", compression: "DEFLATE" });
}
