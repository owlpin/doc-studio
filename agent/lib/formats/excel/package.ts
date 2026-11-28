import path from "node:path";
import { parseXml, serialize, xmldom } from "../word/xml";

/**
 * Low-level access to an .xlsx package (OPC zip): sheet parts by name, relationships, content
 * types, and attaching a drawing to a sheet. Used for what ExcelJS doesn't handle (charts).
 */

export const NS = {
  main: "http://schemas.openxmlformats.org/spreadsheetml/2006/main",
  r: "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
  pkg: "http://schemas.openxmlformats.org/package/2006/relationships",
  ct: "http://schemas.openxmlformats.org/package/2006/content-types",
};
export const REL = {
  drawing: "http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing",
  chart: "http://schemas.openxmlformats.org/officeDocument/2006/relationships/chart",
  chartsheet: "http://schemas.openxmlformats.org/officeDocument/2006/relationships/chartsheet",
};

/** Worksheet children that must come after <drawing> (ECMA-376 CT_Worksheet order). */
const AFTER_DRAWING = new Set([
  "legacyDrawing", "legacyDrawingHF", "drawingHF", "picture", "oleObjects", "controls", "webPublishItems", "tableParts", "extLst",
]);

export type Rel = { id: string; type: string; /** Resolved zip path (or the raw target when external). */ target: string; external: boolean };

export type XlsxPackage = Awaited<ReturnType<typeof openXlsx>>;

const all = (d: Document | Element, tag: string) => Array.from(d.getElementsByTagName(tag) as unknown as ArrayLike<Element>);

export const relsPathOf = (part: string) => `${path.posix.dirname(part)}/_rels/${path.posix.basename(part)}.rels`;

export async function openXlsx(buf: Buffer | Uint8Array) {
  const JSZip = (await import("jszip")).default;
  const x = await xmldom();
  const zip = await JSZip.loadAsync(buf);
  const parse = (s: string) => parseXml(x, s);
  const ser = (d: Node) => serialize(x, d);
  const text = async (p: string) => zip.file(p)?.async("string");
  const read = async (p: string) => {
    const s = await text(p);
    if (s === undefined) throw new Error(`工作簿缺少 ${p}`);
    return s;
  };

  /** Relationships of a part, targets resolved to zip paths. */
  async function rels(part: string): Promise<Rel[]> {
    const s = await text(relsPathOf(part));
    if (!s) return [];
    return all(parse(s), "Relationship").map((r) => {
      const t = r.getAttribute("Target") ?? "";
      const external = r.getAttribute("TargetMode") === "External";
      const target = external ? t : t.startsWith("/") ? t.slice(1) : path.posix.normalize(path.posix.join(path.posix.dirname(part), t));
      return { id: r.getAttribute("Id") ?? "", type: r.getAttribute("Type") ?? "", target, external };
    });
  }

  /** Add a relationship from `part` to `target` (a zip path); returns its id. */
  async function addRel(part: string, type: string, target: string): Promise<string> {
    const p = relsPathOf(part);
    const doc = parse((await text(p)) ?? `<Relationships xmlns="${NS.pkg}"/>`);
    const ids = new Set(all(doc, "Relationship").map((r) => r.getAttribute("Id")));
    let k = ids.size + 1;
    while (ids.has(`rId${k}`)) k++;
    const rel = doc.createElementNS(NS.pkg, "Relationship");
    rel.setAttribute("Id", `rId${k}`);
    rel.setAttribute("Type", type);
    rel.setAttribute("Target", path.posix.relative(path.posix.dirname(part), target));
    doc.documentElement.appendChild(rel);
    zip.file(p, ser(doc));
    return `rId${k}`;
  }

  /** Sheet name -> part, for worksheets and chart sheets. */
  async function sheets(): Promise<Map<string, { part: string; chartsheet: boolean }>> {
    const byId = new Map((await rels("xl/workbook.xml")).map((r) => [r.id, r]));
    const out = new Map<string, { part: string; chartsheet: boolean }>();
    for (const s of Array.from(parse(await read("xl/workbook.xml")).getElementsByTagNameNS(NS.main, "sheet") as unknown as ArrayLike<Element>)) {
      const rel = byId.get(s.getAttributeNS(NS.r, "id") ?? "");
      if (rel) out.set(s.getAttribute("name") ?? "", { part: rel.target, chartsheet: rel.type === REL.chartsheet });
    }
    return out;
  }

  /** The drawing part a worksheet uses, if any. */
  async function drawingOf(sheetPart: string): Promise<string | undefined> {
    return (await rels(sheetPart)).find((r) => r.type === REL.drawing)?.target;
  }

  /** Point a worksheet that has no drawing at `drawingPart` (relationship + <drawing> in schema order). */
  async function attachDrawing(sheetPart: string, drawingPart: string): Promise<void> {
    const ws = parse(await read(sheetPart));
    const root = ws.documentElement;
    if (root.getElementsByTagNameNS(NS.main, "drawing").length) throw new Error("工作表已有绘图对象");
    const rid = await addRel(sheetPart, REL.drawing, drawingPart);
    if (!root.getAttribute("xmlns:r")) root.setAttribute("xmlns:r", NS.r);
    const drawing = ws.createElementNS(NS.main, "drawing");
    drawing.setAttributeNS(NS.r, "r:id", rid);
    let before: Node | null = null;
    for (let n = root.firstChild; n; n = n.nextSibling)
      if (n.nodeType === 1 && AFTER_DRAWING.has((n as Element).localName)) {
        before = n;
        break;
      }
    root.insertBefore(drawing, before);
    zip.file(sheetPart, ser(ws));
  }

  /** Content type of a part: its Override, else the Default for its extension. */
  async function contentType(part: string): Promise<string | undefined> {
    const ct = parse(await read("[Content_Types].xml"));
    const o = all(ct, "Override").find((e) => e.getAttribute("PartName") === `/${part}`);
    if (o) return o.getAttribute("ContentType") ?? undefined;
    const ext = path.posix.extname(part).slice(1).toLowerCase();
    return all(ct, "Default").find((e) => e.getAttribute("Extension")?.toLowerCase() === ext)?.getAttribute("ContentType") ?? undefined;
  }

  /** Register content types for new parts (an Override unless the extension's Default already matches). */
  async function addContentTypes(parts: { part: string; type: string }[]): Promise<void> {
    if (!parts.length) return;
    const ct = parse(await read("[Content_Types].xml"));
    const defaults = new Map(all(ct, "Default").map((e) => [e.getAttribute("Extension")?.toLowerCase(), e.getAttribute("ContentType")]));
    const overrides = new Set(all(ct, "Override").map((e) => e.getAttribute("PartName")));
    for (const { part, type } of parts) {
      if (overrides.has(`/${part}`) || defaults.get(path.posix.extname(part).slice(1).toLowerCase()) === type) continue;
      const el = ct.createElementNS(NS.ct, "Override");
      el.setAttribute("PartName", `/${part}`);
      el.setAttribute("ContentType", type);
      ct.documentElement.appendChild(el);
    }
    zip.file("[Content_Types].xml", ser(ct));
  }

  /** The first free `${prefix}${n}${suffix}` (e.g. xl/charts/chart3.xml), skipping `taken` too. */
  function freeName(prefix: string, suffix: string, taken: Set<string> = new Set()): string {
    for (let n = 1; ; n++) {
      const p = `${prefix}${n}${suffix}`;
      if (!zip.file(p) && !taken.has(p)) return p;
    }
  }

  return {
    zip,
    parse,
    ser,
    text,
    read,
    rels,
    addRel,
    sheets,
    drawingOf,
    attachDrawing,
    contentType,
    addContentTypes,
    freeName,
    save: () => zip.generateAsync({ type: "nodebuffer", compression: "DEFLATE" }),
  };
}
